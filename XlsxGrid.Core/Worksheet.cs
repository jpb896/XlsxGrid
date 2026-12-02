namespace XlsxGrid;

public sealed class CellChangedEventArgs : EventArgs
{
    public CellChangedEventArgs(int row, int column) { Row = row; Column = column; }
    public int Row { get; }
    public int Column { get; }
}

/// <summary>A sparse worksheet. Rows and columns are 0-based.</summary>
public sealed class Worksheet
{
    public const int MaxRows = 1_048_576;
    public const int MaxColumns = 16_384;

    private readonly Dictionary<long, Cell> _cells = new();
    private int _usedRows, _usedCols;
    private bool _usedDirty;

    public Worksheet(string name) { Name = name; }

    public string Name { get; set; }

    /// <summary>Column widths in Excel character units, keyed by 0-based column. 0 means hidden.</summary>
    public Dictionary<int, double> ColumnWidths { get; } = new();

    public event EventHandler<CellChangedEventArgs>? CellChanged;

    /// <summary>Number of rows up to and including the last non-empty cell.</summary>
    public int UsedRowCount { get { EnsureUsed(); return _usedRows; } }

    /// <summary>Number of columns up to and including the last non-empty cell.</summary>
    public int UsedColumnCount { get { EnsureUsed(); return _usedCols; } }

    public int CellCount => _cells.Count;

    private static long Key(int row, int col) => (long)row * MaxColumns + col;

    public Cell? GetCell(int row, int col) =>
        _cells.TryGetValue(Key(row, col), out var cell) ? cell : null;

    public CellValue GetValue(int row, int col) =>
        _cells.TryGetValue(Key(row, col), out var cell) ? cell.Value : default;

    /// <summary>Sets or clears (null / empty cell) a cell. Returns the previous cell.</summary>
    public Cell? SetCell(int row, int col, Cell? cell)
    {
        if ((uint)row >= MaxRows) throw new ArgumentOutOfRangeException(nameof(row));
        if ((uint)col >= MaxColumns) throw new ArgumentOutOfRangeException(nameof(col));

        if (cell != null && cell.Value.IsEmpty && cell.Formula == null) cell = null;

        long key = Key(row, col);
        _cells.TryGetValue(key, out var old);

        if (cell == null)
        {
            if (old == null) return null;
            _cells.Remove(key);
            if (row + 1 == _usedRows || col + 1 == _usedCols) _usedDirty = true;
        }
        else
        {
            if (cell.Equals(old)) return old;
            _cells[key] = cell;
            if (row + 1 > _usedRows) _usedRows = row + 1;
            if (col + 1 > _usedCols) _usedCols = col + 1;
        }

        CellChanged?.Invoke(this, new CellChangedEventArgs(row, col));
        return old;
    }

    public void SetValue(int row, int col, CellValue value) => SetCell(row, col, new Cell(value));

    /// <summary>All cells in row-major order.</summary>
    public IEnumerable<(int Row, int Col, Cell Content)> OrderedCells()
    {
        foreach (var kv in _cells.OrderBy(k => k.Key))
            yield return ((int)(kv.Key / MaxColumns), (int)(kv.Key % MaxColumns), kv.Value);
    }

    /// <summary>Existing cells inside a range (unordered).</summary>
    public IEnumerable<(int Row, int Col, Cell Content)> CellsInRange(CellRange range)
    {
        foreach (var kv in _cells)
        {
            int r = (int)(kv.Key / MaxColumns), c = (int)(kv.Key % MaxColumns);
            if (range.Contains(r, c)) yield return (r, c, kv.Value);
        }
    }

    private void EnsureUsed()
    {
        if (!_usedDirty) return;
        _usedRows = _usedCols = 0;
        foreach (var key in _cells.Keys)
        {
            int r = (int)(key / MaxColumns) + 1, c = (int)(key % MaxColumns) + 1;
            if (r > _usedRows) _usedRows = r;
            if (c > _usedCols) _usedCols = c;
        }
        _usedDirty = false;
    }
}
