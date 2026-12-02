using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml;
using System.Xml.Linq;

namespace XlsxGrid.IO;

internal static class XlsxReader
{
    private static readonly XNamespace S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly XNamespace PR = "http://schemas.openxmlformats.org/package/2006/relationships";

    public static Workbook Read(Stream stream)
    {
        using var zip = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);

        var wbDoc = LoadXml(zip, "xl/workbook.xml")
            ?? throw new InvalidDataException("Not a valid XLSX file: xl/workbook.xml is missing.");

        var wb = new Workbook();
        var datePr = wbDoc.Root?.Element(S + "workbookPr")?.Attribute("date1904")?.Value;
        wb.Date1904 = datePr is "1" or "true";

        var rels = ReadRelationships(zip, "xl/_rels/workbook.xml.rels");

        string sstPath = rels.Values.FirstOrDefault(r => r.Type.EndsWith("/sharedStrings", StringComparison.Ordinal)).Target
            ?? "xl/sharedStrings.xml";
        var sst = ReadSharedStrings(zip, sstPath);

        var sheets = wbDoc.Root?.Element(S + "sheets")?.Elements(S + "sheet") ?? Enumerable.Empty<XElement>();
        foreach (var sheetEl in sheets)
        {
            string name = (string?)sheetEl.Attribute("name") ?? $"Sheet{wb.Sheets.Count + 1}";
            var ws = new Worksheet(name);
            wb.Sheets.Add(ws);

            string? rid = (string?)sheetEl.Attribute(R + "id");
            if (rid == null || !rels.TryGetValue(rid, out var rel)) continue;

            var doc = LoadXml(zip, rel.Target);
            if (doc?.Root == null) continue;
            if (doc.Root.Name != S + "worksheet") continue; // chart sheets etc.

            ReadSheet(doc.Root, ws, sst);
        }

        if (wb.Sheets.Count == 0) wb.Sheets.Add(new Worksheet("Sheet1"));
        return wb;
    }

    private static void ReadSheet(XElement root, Worksheet ws, List<string> sst)
    {
        foreach (var col in root.Element(S + "cols")?.Elements(S + "col") ?? Enumerable.Empty<XElement>())
        {
            if (!int.TryParse((string?)col.Attribute("min"), NumberStyles.None, CultureInfo.InvariantCulture, out int min) ||
                !int.TryParse((string?)col.Attribute("max"), NumberStyles.None, CultureInfo.InvariantCulture, out int max))
                continue;
            if (!double.TryParse((string?)col.Attribute("width"), NumberStyles.Float, CultureInfo.InvariantCulture, out double width))
                continue;

            bool hidden = (string?)col.Attribute("hidden") is "1" or "true";
            if (hidden) width = 0;

            for (int c = Math.Max(min, 1) - 1; c < Math.Min(max, Worksheet.MaxColumns); c++)
                ws.ColumnWidths[c] = width;
        }

        int rowIdx = -1;
        foreach (var row in root.Element(S + "sheetData")?.Elements(S + "row") ?? Enumerable.Empty<XElement>())
        {
            var rAttr = (string?)row.Attribute("r");
            rowIdx = rAttr != null && int.TryParse(rAttr, NumberStyles.None, CultureInfo.InvariantCulture, out int rn)
                ? rn - 1
                : rowIdx + 1;
            if ((uint)rowIdx >= Worksheet.MaxRows) continue;

            int colIdx = -1;
            foreach (var c in row.Elements(S + "c"))
            {
                int col = colIdx + 1;
                var a1 = (string?)c.Attribute("r");
                if (a1 != null && CellAddress.TryParse(a1, out _, out int parsedCol)) col = parsedCol;
                colIdx = col;
                if ((uint)col >= Worksheet.MaxColumns) continue;

                var cell = ReadCell(c, sst);
                if (cell != null) ws.SetCell(rowIdx, col, cell);
            }
        }
    }

    private static Cell? ReadCell(XElement c, List<string> sst)
    {
        string? t = (string?)c.Attribute("t");
        string? v = (string?)c.Element(S + "v");

        // Shared-formula children have an empty <f si="..."/>; only the master carries text.
        var fEl = c.Element(S + "f");
        string? formula = string.IsNullOrEmpty(fEl?.Value) ? null : fEl!.Value;

        CellValue value;
        switch (t)
        {
            case "s":
                value = int.TryParse(v, NumberStyles.None, CultureInfo.InvariantCulture, out int idx) && idx < sst.Count
                    ? CellValue.FromText(sst[idx])
                    : default;
                break;
            case "str":
            case "d":
                value = v != null ? CellValue.FromText(v) : default;
                break;
            case "inlineStr":
                value = c.Element(S + "is") is { } isEl ? CellValue.FromText(SiText(isEl)) : default;
                break;
            case "b":
                value = CellValue.FromBoolean(v is "1" or "true");
                break;
            case "e":
                value = CellValue.FromError(v ?? "#VALUE!");
                break;
            default:
                value = double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out double d)
                    ? CellValue.FromNumber(d)
                    : default;
                break;
        }

        if (value.IsEmpty && formula == null) return null; // style-only cell
        return new Cell(value, formula);
    }

    private static List<string> ReadSharedStrings(ZipArchive zip, string path)
    {
        var list = new List<string>();
        var doc = LoadXml(zip, path);
        if (doc?.Root == null) return list;
        foreach (var si in doc.Root.Elements(S + "si")) list.Add(SiText(si));
        return list;
    }

    /// <summary>Concatenates plain and rich-text runs, skipping phonetic hints.</summary>
    private static string SiText(XElement si)
    {
        var sb = new StringBuilder();
        foreach (var el in si.Elements())
        {
            if (el.Name == S + "t") sb.Append(el.Value);
            else if (el.Name == S + "r")
                foreach (var t in el.Elements(S + "t")) sb.Append(t.Value);
        }
        return sb.ToString();
    }

    private static Dictionary<string, (string Type, string Target)> ReadRelationships(ZipArchive zip, string path)
    {
        var map = new Dictionary<string, (string, string)>(StringComparer.Ordinal);
        var doc = LoadXml(zip, path);
        if (doc?.Root == null) return map;

        foreach (var rel in doc.Root.Elements(PR + "Relationship"))
        {
            string? id = (string?)rel.Attribute("Id");
            string? target = (string?)rel.Attribute("Target");
            if (id == null || target == null) continue;
            if ((string?)rel.Attribute("TargetMode") == "External") continue;
            map[id] = (((string?)rel.Attribute("Type")) ?? "", ResolveTarget(target));
        }
        return map;
    }

    /// <summary>Resolves a workbook-relative relationship target to a package path.</summary>
    private static string ResolveTarget(string target)
    {
        if (target.StartsWith('/')) return target[1..];

        var parts = new List<string> { "xl" };
        foreach (var seg in target.Split('/'))
        {
            if (seg == "..") { if (parts.Count > 0) parts.RemoveAt(parts.Count - 1); }
            else if (seg != "." && seg.Length > 0) parts.Add(seg);
        }
        return string.Join('/', parts);
    }

    private static XDocument? LoadXml(ZipArchive zip, string path)
    {
        var entry = zip.GetEntry(path)
            ?? zip.Entries.FirstOrDefault(e => string.Equals(e.FullName, path, StringComparison.OrdinalIgnoreCase));
        if (entry == null) return null;

        using var s = entry.Open();
        var settings = new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null };
        using var reader = XmlReader.Create(s, settings);
        return XDocument.Load(reader, LoadOptions.PreserveWhitespace);
    }
}
