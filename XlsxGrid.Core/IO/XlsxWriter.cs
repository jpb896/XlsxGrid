using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml;

namespace XlsxGrid.IO;

/// <summary>
/// Writes a minimal, Excel-compatible XLSX: values, formulas (with cached values), column widths.
/// Formatting, charts, images and other parts of an original file are NOT preserved (v1).
/// </summary>
internal static class XlsxWriter
{
    private const string Ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string RNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string PkgRelNs = "http://schemas.openxmlformats.org/package/2006/relationships";
    private const string RelType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    public static void Write(Workbook wb, Stream output)
    {
        if (wb.Sheets.Count == 0) throw new InvalidOperationException("The workbook has no sheets.");

        using var zip = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true);

        var sstIndex = new Dictionary<string, int>(StringComparer.Ordinal);
        var sstList = new List<string>();
        int sstRefs = 0;

        int Intern(string s)
        {
            sstRefs++;
            if (!sstIndex.TryGetValue(s, out int i))
            {
                i = sstList.Count;
                sstIndex[s] = i;
                sstList.Add(s);
            }
            return i;
        }

        var names = UniqueSheetNames(wb);
        int n = wb.Sheets.Count;

        // [Content_Types].xml
        Entry(zip, "[Content_Types].xml", w =>
        {
            w.WriteStartElement("Types", "http://schemas.openxmlformats.org/package/2006/content-types");
            Empty(w, "Default", ("Extension", "rels"), ("ContentType", "application/vnd.openxmlformats-package.relationships+xml"));
            Empty(w, "Default", ("Extension", "xml"), ("ContentType", "application/xml"));
            Empty(w, "Override", ("PartName", "/xl/workbook.xml"),
                ("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"));
            for (int i = 1; i <= n; i++)
                Empty(w, "Override", ("PartName", $"/xl/worksheets/sheet{i}.xml"),
                    ("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"));
            Empty(w, "Override", ("PartName", "/xl/styles.xml"),
                ("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"));
            Empty(w, "Override", ("PartName", "/xl/sharedStrings.xml"),
                ("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"));
            w.WriteEndElement();
        });

        // _rels/.rels
        Entry(zip, "_rels/.rels", w =>
        {
            w.WriteStartElement("Relationships", PkgRelNs);
            Empty(w, "Relationship", ("Id", "rId1"), ("Type", RelType + "/officeDocument"), ("Target", "xl/workbook.xml"));
            w.WriteEndElement();
        });

        // xl/workbook.xml
        Entry(zip, "xl/workbook.xml", w =>
        {
            w.WriteStartElement("workbook", Ns);
            w.WriteAttributeString("xmlns", "r", null, RNs);
            w.WriteStartElement("workbookPr");
            if (wb.Date1904) w.WriteAttributeString("date1904", "1");
            w.WriteEndElement();
            w.WriteStartElement("bookViews");
            Empty(w, "workbookView");
            w.WriteEndElement();
            w.WriteStartElement("sheets");
            for (int i = 0; i < n; i++)
            {
                w.WriteStartElement("sheet");
                w.WriteAttributeString("name", names[i]);
                w.WriteAttributeString("sheetId", (i + 1).ToString(CultureInfo.InvariantCulture));
                w.WriteAttributeString("r", "id", RNs, $"rId{i + 1}");
                w.WriteEndElement();
            }
            w.WriteEndElement();
            // Formulas without cached values are calculated by Excel on open.
            Empty(w, "calcPr", ("calcId", "191029"), ("fullCalcOnLoad", "1"));
            w.WriteEndElement();
        });

        // xl/_rels/workbook.xml.rels
        Entry(zip, "xl/_rels/workbook.xml.rels", w =>
        {
            w.WriteStartElement("Relationships", PkgRelNs);
            for (int i = 1; i <= n; i++)
                Empty(w, "Relationship", ("Id", $"rId{i}"), ("Type", RelType + "/worksheet"), ("Target", $"worksheets/sheet{i}.xml"));
            Empty(w, "Relationship", ("Id", $"rId{n + 1}"), ("Type", RelType + "/styles"), ("Target", "styles.xml"));
            Empty(w, "Relationship", ("Id", $"rId{n + 2}"), ("Type", RelType + "/sharedStrings"), ("Target", "sharedStrings.xml"));
            w.WriteEndElement();
        });

        // xl/styles.xml (minimal)
        Entry(zip, "xl/styles.xml", w =>
        {
            w.WriteStartElement("styleSheet", Ns);
            w.WriteRaw("<fonts count=\"1\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts>" +
                       "<fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills>" +
                       "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>" +
                       "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>" +
                       "<cellXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/></cellXfs>");
            w.WriteEndElement();
        });

        // Worksheets (these populate the shared string table)
        for (int i = 0; i < n; i++)
        {
            var ws = wb.Sheets[i];
            bool selected = i == 0;
            Entry(zip, $"xl/worksheets/sheet{i + 1}.xml", w => WriteSheet(w, ws, selected, Intern));
        }

        // xl/sharedStrings.xml
        Entry(zip, "xl/sharedStrings.xml", w =>
        {
            w.WriteStartElement("sst", Ns);
            w.WriteAttributeString("count", sstRefs.ToString(CultureInfo.InvariantCulture));
            w.WriteAttributeString("uniqueCount", sstList.Count.ToString(CultureInfo.InvariantCulture));
            foreach (var s in sstList)
            {
                w.WriteStartElement("si");
                w.WriteStartElement("t");
                w.WriteAttributeString("xml", "space", null, "preserve");
                w.WriteString(Clean(s));
                w.WriteEndElement();
                w.WriteEndElement();
            }
            w.WriteEndElement();
        });
    }

    private static void WriteSheet(XmlWriter w, Worksheet ws, bool selected, Func<string, int> intern)
    {
        w.WriteStartElement("worksheet", Ns);

        w.WriteStartElement("sheetViews");
        w.WriteStartElement("sheetView");
        if (selected) w.WriteAttributeString("tabSelected", "1");
        w.WriteAttributeString("workbookViewId", "0");
        w.WriteEndElement();
        w.WriteEndElement();

        Empty(w, "sheetFormatPr", ("defaultRowHeight", "15"));

        if (ws.ColumnWidths.Count > 0)
        {
            w.WriteStartElement("cols");
            foreach (var kv in ws.ColumnWidths.OrderBy(k => k.Key))
            {
                string idx = (kv.Key + 1).ToString(CultureInfo.InvariantCulture);
                w.WriteStartElement("col");
                w.WriteAttributeString("min", idx);
                w.WriteAttributeString("max", idx);
                w.WriteAttributeString("width", kv.Value.ToString("R", CultureInfo.InvariantCulture));
                if (kv.Value <= 0) w.WriteAttributeString("hidden", "1");
                w.WriteAttributeString("customWidth", "1");
                w.WriteEndElement();
            }
            w.WriteEndElement();
        }

        w.WriteStartElement("sheetData");
        int currentRow = -1;
        foreach (var (row, col, cell) in ws.OrderedCells())
        {
            if (row != currentRow)
            {
                if (currentRow >= 0) w.WriteEndElement();
                w.WriteStartElement("row");
                w.WriteAttributeString("r", (row + 1).ToString(CultureInfo.InvariantCulture));
                currentRow = row;
            }
            WriteCell(w, row, col, cell, intern);
        }
        if (currentRow >= 0) w.WriteEndElement();
        w.WriteEndElement(); // sheetData

        w.WriteEndElement(); // worksheet
    }

    private static void WriteCell(XmlWriter w, int row, int col, Cell cell, Func<string, int> intern)
    {
        var v = cell.Value;
        w.WriteStartElement("c");
        w.WriteAttributeString("r", CellAddress.ToA1(row, col));

        if (cell.Formula != null)
        {
            switch (v.Type)
            {
                case CellType.Text: w.WriteAttributeString("t", "str"); break;
                case CellType.Boolean: w.WriteAttributeString("t", "b"); break;
                case CellType.Error: w.WriteAttributeString("t", "e"); break;
                case CellType.Number when !double.IsFinite(v.Number): w.WriteAttributeString("t", "e"); break;
            }
            w.WriteElementString("f", Clean(cell.Formula));
            if (!v.IsEmpty) w.WriteElementString("v", ValueString(v));
        }
        else
        {
            switch (v.Type)
            {
                case CellType.Text:
                    w.WriteAttributeString("t", "s");
                    w.WriteElementString("v", intern(v.Text ?? "").ToString(CultureInfo.InvariantCulture));
                    break;
                case CellType.Boolean:
                    w.WriteAttributeString("t", "b");
                    w.WriteElementString("v", ValueString(v));
                    break;
                case CellType.Error:
                    w.WriteAttributeString("t", "e");
                    w.WriteElementString("v", ValueString(v));
                    break;
                case CellType.Number:
                    if (!double.IsFinite(v.Number)) w.WriteAttributeString("t", "e");
                    w.WriteElementString("v", ValueString(v));
                    break;
            }
        }

        w.WriteEndElement();
    }

    private static string ValueString(CellValue v) => v.Type switch
    {
        CellType.Number => double.IsFinite(v.Number) ? v.Number.ToString("R", CultureInfo.InvariantCulture) : "#NUM!",
        CellType.Boolean => v.Boolean ? "1" : "0",
        CellType.Error => Clean(v.Text ?? "#VALUE!"),
        _ => Clean(v.Text ?? ""),
    };

    private static List<string> UniqueSheetNames(Workbook wb)
    {
        var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var result = new List<string>();
        foreach (var ws in wb.Sheets)
        {
            var sb = new StringBuilder();
            foreach (char ch in ws.Name)
                sb.Append("[]:*?/\\".Contains(ch) ? '_' : ch);
            string baseName = sb.Length == 0 ? "Sheet" : sb.ToString();
            if (baseName.Length > 31) baseName = baseName[..31];

            string name = baseName;
            for (int i = 2; !used.Add(name); i++)
            {
                string suffix = $" ({i})";
                name = (baseName.Length + suffix.Length > 31 ? baseName[..(31 - suffix.Length)] : baseName) + suffix;
            }
            result.Add(name);
        }
        return result;
    }

    /// <summary>Removes characters that are illegal in XML 1.0.</summary>
    private static string Clean(string s)
    {
        StringBuilder? sb = null;
        for (int i = 0; i < s.Length; i++)
        {
            char ch = s[i];
            bool ok = ch == '\t' || ch == '\n' || ch == '\r' || (ch >= 0x20 && ch <= 0xD7FF) || (ch >= 0xE000 && ch <= 0xFFFD);
            if (!ok && char.IsHighSurrogate(ch) && i + 1 < s.Length && char.IsLowSurrogate(s[i + 1]))
            {
                sb?.Append(ch).Append(s[i + 1]);
                i++;
                continue;
            }
            if (!ok)
            {
                sb ??= new StringBuilder(s, 0, i, s.Length);
                continue;
            }
            sb?.Append(ch);
        }
        return sb?.ToString() ?? s;
    }

    private static void Empty(XmlWriter w, string name, params (string Name, string Value)[] attrs)
    {
        w.WriteStartElement(name);
        foreach (var (k, v) in attrs) w.WriteAttributeString(k, v);
        w.WriteEndElement();
    }

    private static void Entry(ZipArchive zip, string path, Action<XmlWriter> body)
    {
        var entry = zip.CreateEntry(path, CompressionLevel.Optimal);
        using var stream = entry.Open();
        using var w = XmlWriter.Create(stream, new XmlWriterSettings { Encoding = new UTF8Encoding(false), CloseOutput = false });
        w.WriteStartDocument(true);
        body(w);
        w.WriteEndDocument();
    }
}
