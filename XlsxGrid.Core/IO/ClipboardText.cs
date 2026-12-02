using System.Text;

namespace XlsxGrid.IO;

/// <summary>Tab-separated text as used by Excel's clipboard (with quoted fields).</summary>
public static class ClipboardText
{
    public static string Format(IReadOnlyList<IReadOnlyList<string>> rows)
    {
        var sb = new StringBuilder();
        for (int r = 0; r < rows.Count; r++)
        {
            if (r > 0) sb.Append("\r\n");
            for (int c = 0; c < rows[r].Count; c++)
            {
                if (c > 0) sb.Append('\t');
                sb.Append(Escape(rows[r][c]));
            }
        }
        return sb.ToString();
    }

    private static string Escape(string s)
    {
        if (s.IndexOfAny(['\t', '\r', '\n', '"']) < 0) return s;
        return "\"" + s.Replace("\"", "\"\"") + "\"";
    }

    public static List<List<string>> Parse(string text)
    {
        var rows = new List<List<string>>();
        var row = new List<string>();
        var field = new StringBuilder();
        bool inQuotes = false, fieldQuoted = false;

        void EndField()
        {
            row.Add(field.ToString());
            field.Clear();
            fieldQuoted = false;
        }

        void EndRow()
        {
            EndField();
            rows.Add(row);
            row = new List<string>();
        }

        for (int i = 0; i < text.Length; i++)
        {
            char ch = text[i];
            if (inQuotes)
            {
                if (ch == '"')
                {
                    if (i + 1 < text.Length && text[i + 1] == '"') { field.Append('"'); i++; }
                    else inQuotes = false;
                }
                else field.Append(ch);
            }
            else if (ch == '"' && field.Length == 0 && !fieldQuoted)
            {
                inQuotes = true;
                fieldQuoted = true;
            }
            else if (ch == '\t') EndField();
            else if (ch == '\r')
            {
                if (i + 1 < text.Length && text[i + 1] == '\n') i++;
                EndRow();
            }
            else if (ch == '\n') EndRow();
            else field.Append(ch);
        }

        // Excel ends clipboard text with a newline; don't add a phantom empty row for it.
        if (field.Length > 0 || fieldQuoted || row.Count > 0) EndRow();
        return rows;
    }
}
