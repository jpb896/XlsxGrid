using XlsxGrid.IO;

namespace XlsxGrid;

public sealed class Workbook
{
    public List<Worksheet> Sheets { get; } = new();

    /// <summary>True if serial dates are based on 1904 (old Mac Excel).</summary>
    public bool Date1904 { get; set; }

    public EditHistory History { get; } = new();

    public static Workbook CreateEmpty()
    {
        var wb = new Workbook();
        wb.Sheets.Add(new Worksheet("Sheet1"));
        return wb;
    }

    /// <summary>Loads an .xlsx (ZIP) or .xls (BIFF8 in an OLE2 container), detected by content.</summary>
    public static Workbook Load(Stream stream)
    {
        var buffer = new MemoryStream();
        stream.CopyTo(buffer);
        var bytes = buffer.ToArray();

        if (bytes.Length >= 4 && bytes[0] == 0x50 && bytes[1] == 0x4B)
            return XlsxReader.Read(new MemoryStream(bytes, writable: false));

        if (bytes.Length >= 8 && bytes[0] == 0xD0 && bytes[1] == 0xCF && bytes[2] == 0x11 && bytes[3] == 0xE0)
            return XlsReader.Read(bytes);

        throw new InvalidDataException("The file is not an XLSX or XLS workbook.");
    }

    public static Workbook Load(string path)
    {
        using var fs = File.OpenRead(path);
        return Load(fs);
    }

    /// <summary>Writes the workbook as .xlsx (also used when the source was .xls).</summary>
    public void SaveXlsx(Stream stream) => XlsxWriter.Write(this, stream);

    public void SaveXlsx(string path)
    {
        using var fs = File.Create(path);
        SaveXlsx(fs);
    }
}
