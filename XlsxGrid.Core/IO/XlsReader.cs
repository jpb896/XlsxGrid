using System.Text;

namespace XlsxGrid.IO;

/// <summary>
/// Reads Excel 97-2003 (BIFF8) workbooks. Supports numbers, strings (incl. shared string table with
/// CONTINUE records), booleans, errors, RK/MULRK, cached formula results and column widths.
/// Formula expressions (ptg tokens) are not decoded yet: formula cells load as their cached values.
/// </summary>
internal static class XlsReader
{
    private readonly record struct Rec(int Id, int Off, int Len);

    private const int Bof = 0x0809, Eof = 0x000A, Continue = 0x003C, Date1904 = 0x0022, BoundSheet = 0x0085,
        Sst = 0x00FC, LabelSst = 0x00FD, Number = 0x0203, Rk = 0x027E, MulRk = 0x00BD, BoolErr = 0x0205,
        Formula = 0x0006, StringRec = 0x0207, Label = 0x0204, ColInfo = 0x007D;

    public static Workbook Read(byte[] file)
    {
        var cf = CompoundFile.Open(file);
        var book = cf.ReadStream("Workbook");
        if (book == null)
        {
            if (cf.HasStream("EncryptedPackage"))
                throw new NotSupportedException("Password-protected workbooks are not supported.");
            if (cf.HasStream("Book"))
                throw new NotSupportedException("Excel 5.0/95 (BIFF5) workbooks are not supported; only Excel 97-2003 (BIFF8).");
            throw new InvalidDataException("No workbook stream found in the file.");
        }

        var wb = new Workbook();
        var sst = new List<string>();
        var sheetInfos = new List<(string Name, int Offset, int Kind)>();

        // ---- Workbook globals ----
        int p = 0;
        bool first = true;
        while (NextRecord(book, ref p, out var rec))
        {
            if (rec.Id == Bof)
            {
                if (first)
                {
                    first = false;
                    if (rec.Len >= 2 && U16(book, rec.Off) != 0x0600)
                        throw new NotSupportedException("Only BIFF8 (Excel 97-2003) workbooks are supported.");
                }
            }
            else if (rec.Id == Date1904) wb.Date1904 = rec.Len >= 2 && U16(book, rec.Off) == 1;
            else if (rec.Id == BoundSheet && rec.Len >= 8)
            {
                int offset = (int)U32(book, rec.Off);
                int kind = book[rec.Off + 5];
                int cch = book[rec.Off + 6];
                bool wide = (book[rec.Off + 7] & 1) != 0;
                int byteLen = Math.Min(cch * (wide ? 2 : 1), Math.Max(0, rec.Len - 8));
                string name = (wide ? Encoding.Unicode : Encoding.Latin1).GetString(book, rec.Off + 8, byteLen);
                sheetInfos.Add((name, offset, kind));
            }
            else if (rec.Id == Sst)
            {
                var chunks = new List<ArraySegment<byte>> { new(book, rec.Off, rec.Len) };
                while (p + 4 <= book.Length && U16(book, p) == Continue && NextRecord(book, ref p, out var cont))
                    chunks.Add(new ArraySegment<byte>(book, cont.Off, cont.Len));
                ParseSst(chunks, sst);
            }
            else if (rec.Id == Eof) break;
        }

        // ---- Worksheets ----
        foreach (var (name, offset, kind) in sheetInfos)
        {
            if (kind != 0) continue; // 0 = worksheet; skip chart / macro / VB sheets
            var ws = new Worksheet(name);
            if (offset >= 0 && offset < book.Length) ReadSheet(book, offset, ws, sst);
            wb.Sheets.Add(ws);
        }

        if (wb.Sheets.Count == 0) wb.Sheets.Add(new Worksheet("Sheet1"));
        return wb;
    }

    private static void ReadSheet(byte[] d, int start, Worksheet ws, List<string> sst)
    {
        int p = start;
        int depth = 0;
        bool first = true;
        (int Row, int Col)? pendingString = null;

        while (NextRecord(d, ref p, out var r))
        {
            if (r.Id == Bof)
            {
                if (first) first = false;
                else depth++; // nested substream (e.g. embedded chart)
                continue;
            }
            if (r.Id == Eof)
            {
                if (depth == 0) break;
                depth--;
                continue;
            }
            if (depth > 0) continue;

            switch (r.Id)
            {
                case LabelSst when r.Len >= 10:
                {
                    int idx = (int)U32(d, r.Off + 6);
                    if ((uint)idx < (uint)sst.Count) Set(ws, d, r, CellValue.FromText(sst[idx]));
                    break;
                }
                case Number when r.Len >= 14:
                    Set(ws, d, r, CellValue.FromNumber(BitConverter.ToDouble(d, r.Off + 6)));
                    break;

                case Rk when r.Len >= 10:
                    Set(ws, d, r, CellValue.FromNumber(DecodeRk(U32(d, r.Off + 6))));
                    break;

                case MulRk when r.Len >= 12:
                {
                    int row = U16(d, r.Off);
                    int firstCol = U16(d, r.Off + 2);
                    int count = (r.Len - 6) / 6;
                    for (int i = 0; i < count; i++)
                    {
                        int pos = r.Off + 4 + i * 6;
                        SetAt(ws, row, firstCol + i, CellValue.FromNumber(DecodeRk(U32(d, pos + 2))));
                    }
                    break;
                }
                case BoolErr when r.Len >= 8:
                {
                    byte val = d[r.Off + 6];
                    bool isError = d[r.Off + 7] != 0;
                    Set(ws, d, r, isError ? CellValue.FromError(ErrorName(val)) : CellValue.FromBoolean(val != 0));
                    break;
                }
                case Label when r.Len >= 9:
                {
                    int cch = U16(d, r.Off + 6);
                    bool wide = (d[r.Off + 8] & 1) != 0;
                    Set(ws, d, r, CellValue.FromText(ReadInlineChars(d, r.Off + 9, r.Off + r.Len, cch, wide)));
                    break;
                }
                case Formula when r.Len >= 20:
                {
                    int row = U16(d, r.Off), col = U16(d, r.Off + 2);
                    int res = r.Off + 6;
                    if (d[res + 6] == 0xFF && d[res + 7] == 0xFF)
                    {
                        switch (d[res])
                        {
                            case 0: pendingString = (row, col); break; // text result follows in a STRING record
                            case 1: SetAt(ws, row, col, CellValue.FromBoolean(d[res + 2] != 0)); break;
                            case 2: SetAt(ws, row, col, CellValue.FromError(ErrorName(d[res + 2]))); break;
                            case 3: SetAt(ws, row, col, CellValue.FromText("")); break;
                        }
                    }
                    else SetAt(ws, row, col, CellValue.FromNumber(BitConverter.ToDouble(d, res)));
                    break;
                }
                case StringRec when pendingString is { } cell && r.Len >= 3:
                {
                    int cch = U16(d, r.Off);
                    bool wide = (d[r.Off + 2] & 1) != 0;
                    SetAt(ws, cell.Row, cell.Col, CellValue.FromText(ReadInlineChars(d, r.Off + 3, r.Off + r.Len, cch, wide)));
                    pendingString = null;
                    break;
                }
                case ColInfo when r.Len >= 12:
                {
                    int c1 = U16(d, r.Off), c2 = U16(d, r.Off + 2);
                    double width = U16(d, r.Off + 4) / 256.0;
                    bool hidden = (U16(d, r.Off + 8) & 1) != 0;
                    for (int c = c1; c <= Math.Min(c2, Worksheet.MaxColumns - 1); c++)
                        ws.ColumnWidths[c] = hidden ? 0 : width;
                    break;
                }
            }
        }
    }

    private static void Set(Worksheet ws, byte[] d, Rec r, CellValue value) =>
        SetAt(ws, U16(d, r.Off), U16(d, r.Off + 2), value);

    private static void SetAt(Worksheet ws, int row, int col, CellValue value)
    {
        if ((uint)row < Worksheet.MaxRows && (uint)col < Worksheet.MaxColumns)
            ws.SetCell(row, col, new Cell(value));
    }

    private static double DecodeRk(uint rk)
    {
        double v = (rk & 2) != 0
            ? unchecked((int)rk) >> 2
            : BitConverter.Int64BitsToDouble((long)(rk & 0xFFFFFFFC) << 32);
        return (rk & 1) != 0 ? v / 100 : v;
    }

    private static string ErrorName(byte code) => code switch
    {
        0x00 => "#NULL!",
        0x07 => "#DIV/0!",
        0x0F => "#VALUE!",
        0x17 => "#REF!",
        0x1D => "#NAME?",
        0x24 => "#NUM!",
        0x2A => "#N/A",
        _ => "#VALUE!",
    };

    private static string ReadInlineChars(byte[] d, int pos, int end, int cch, bool wide)
    {
        int bytes = Math.Min(cch * (wide ? 2 : 1), Math.Max(0, end - pos));
        return (wide ? Encoding.Unicode : Encoding.Latin1).GetString(d, pos, bytes);
    }

    // ---------- Shared string table ----------

    private static void ParseSst(List<ArraySegment<byte>> chunks, List<string> output)
    {
        if (chunks[0].Count < 8) return;
        int unique = (int)BitConverter.ToUInt32(chunks[0].Array!, chunks[0].Offset + 4);
        var reader = new ChunkReader(chunks, 8);

        for (int i = 0; i < unique && !reader.AtEnd; i++)
        {
            int cch = reader.ReadU16();
            int flags = reader.ReadByte();
            int runs = 0, ext = 0;
            if ((flags & 0x08) != 0) runs = reader.ReadU16();
            if ((flags & 0x04) != 0) ext = (int)reader.ReadU32();

            output.Add(reader.ReadChars(cch, (flags & 0x01) != 0));
            reader.Skip(runs * 4 + ext);
        }
    }

    /// <summary>
    /// Reads across the SST record and its CONTINUE records. When a string's characters run across a
    /// record boundary, the new record begins with a one-byte flag that re-states the 8/16-bit encoding.
    /// </summary>
    private sealed class ChunkReader
    {
        private readonly List<ArraySegment<byte>> _c;
        private int _i, _p;

        public ChunkReader(List<ArraySegment<byte>> chunks, int startPos) { _c = chunks; _p = startPos; }

        public bool AtEnd { get { Normalize(); return _i >= _c.Count; } }

        private void Normalize()
        {
            while (_i < _c.Count && _p >= _c[_i].Count) { _i++; _p = 0; }
        }

        public int ReadByte()
        {
            Normalize();
            if (_i >= _c.Count) throw new EndOfStreamException("Unexpected end of shared string table.");
            return _c[_i][_p++];
        }

        public int ReadU16() { int lo = ReadByte(); return lo | ReadByte() << 8; }

        public uint ReadU32()
        {
            uint v = 0;
            for (int s = 0; s < 32; s += 8) v |= (uint)ReadByte() << s;
            return v;
        }

        public void Skip(int count)
        {
            while (count > 0)
            {
                Normalize();
                if (_i >= _c.Count) return;
                int take = Math.Min(count, _c[_i].Count - _p);
                _p += take;
                count -= take;
            }
        }

        public string ReadChars(int cch, bool wide)
        {
            var sb = new StringBuilder(cch);
            int remaining = cch;
            while (remaining > 0 && _i < _c.Count)
            {
                if (_p >= _c[_i].Count)
                {
                    // Crossed into a CONTINUE record: it starts with a fresh encoding flag.
                    _i++;
                    _p = 0;
                    if (_i >= _c.Count) break;
                    wide = (_c[_i][_p++] & 1) != 0;
                    continue;
                }

                var seg = _c[_i];
                int per = wide ? 2 : 1;
                int n = Math.Min(remaining, (seg.Count - _p) / per);
                if (n == 0) { _p = seg.Count; continue; } // stray odd byte

                for (int k = 0; k < n; k++)
                {
                    if (wide) { sb.Append((char)(seg[_p] | seg[_p + 1] << 8)); _p += 2; }
                    else sb.Append((char)seg[_p++]);
                }
                remaining -= n;
            }
            return sb.ToString();
        }
    }

    // ---------- Record helpers ----------

    private static bool NextRecord(byte[] d, ref int p, out Rec rec)
    {
        rec = default;
        if (p + 4 > d.Length) return false;
        int id = U16(d, p);
        int len = U16(d, p + 2);
        int off = p + 4;
        if (off + len > d.Length) len = d.Length - off;
        rec = new Rec(id, off, len);
        p = off + len;
        return true;
    }

    private static int U16(byte[] d, int o) => d[o] | d[o + 1] << 8;
    private static uint U32(byte[] d, int o) => BitConverter.ToUInt32(d, o);
}
