using System.Globalization;
using System.Text;

namespace XlsxGrid;

public static class CellAddress
{
    /// <summary>0-based column index to letters: 0 = A, 25 = Z, 26 = AA.</summary>
    public static string ColumnName(int column)
    {
        var sb = new StringBuilder();
        column++;
        while (column > 0)
        {
            column--;
            sb.Insert(0, (char)('A' + column % 26));
            column /= 26;
        }
        return sb.ToString();
    }

    /// <summary>0-based (row, column) to A1 notation.</summary>
    public static string ToA1(int row, int column) =>
        ColumnName(column) + (row + 1).ToString(CultureInfo.InvariantCulture);

    /// <summary>Parses "B7" into 0-based row/column. Ignores $ markers.</summary>
    public static bool TryParse(string? a1, out int row, out int column)
    {
        row = column = 0;
        if (string.IsNullOrEmpty(a1)) return false;

        int i = 0;
        long col = 0;
        int letters = 0;
        while (i < a1.Length && (a1[i] == '$' || char.IsAsciiLetter(a1[i])))
        {
            if (a1[i] != '$')
            {
                col = col * 26 + (char.ToUpperInvariant(a1[i]) - 'A' + 1);
                letters++;
                if (col > Worksheet.MaxColumns) return false;
            }
            i++;
        }
        if (letters == 0) return false;

        if (i < a1.Length && a1[i] == '$') i++;
        if (i >= a1.Length) return false;
        if (!int.TryParse(a1.AsSpan(i), NumberStyles.None, CultureInfo.InvariantCulture, out var r) || r < 1 || r > Worksheet.MaxRows)
            return false;

        row = r - 1;
        column = (int)col - 1;
        return true;
    }
}

/// <summary>An inclusive, normalized rectangle of cells (0-based).</summary>
public readonly record struct CellRange(int Row1, int Col1, int Row2, int Col2)
{
    public static CellRange Between(int rowA, int colA, int rowB, int colB) =>
        new(Math.Min(rowA, rowB), Math.Min(colA, colB), Math.Max(rowA, rowB), Math.Max(colA, colB));

    public int RowCount => Row2 - Row1 + 1;
    public int ColumnCount => Col2 - Col1 + 1;
    public bool Contains(int row, int col) => row >= Row1 && row <= Row2 && col >= Col1 && col <= Col2;
}
