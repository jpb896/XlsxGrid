namespace XlsxGrid;

public readonly record struct CellChange(int Row, int Col, Cell? Before, Cell? After);

/// <summary>Undo/redo stack. Each Apply call is one undoable step.</summary>
public sealed class EditHistory
{
    private sealed record Entry(Worksheet Sheet, CellChange[] Changes);

    private readonly Stack<Entry> _undo = new();
    private readonly Stack<Entry> _redo = new();

    public bool CanUndo => _undo.Count > 0;
    public bool CanRedo => _redo.Count > 0;

    /// <summary>Applies the edits as one step. Returns false if nothing changed.</summary>
    public bool Apply(Worksheet sheet, IEnumerable<(int Row, int Col, Cell? After)> edits)
    {
        var changes = new List<CellChange>();
        foreach (var (row, col, after) in edits)
        {
            var before = sheet.GetCell(row, col);
            if (Equals(before, after)) continue;
            changes.Add(new CellChange(row, col, before, after));
        }
        if (changes.Count == 0) return false;

        foreach (var ch in changes) sheet.SetCell(ch.Row, ch.Col, ch.After);
        _undo.Push(new Entry(sheet, changes.ToArray()));
        _redo.Clear();
        return true;
    }

    /// <summary>Undoes the last step and returns the affected sheet, or null if none.</summary>
    public Worksheet? Undo()
    {
        if (!_undo.TryPop(out var entry)) return null;
        for (int i = entry.Changes.Length - 1; i >= 0; i--)
        {
            var ch = entry.Changes[i];
            entry.Sheet.SetCell(ch.Row, ch.Col, ch.Before);
        }
        _redo.Push(entry);
        return entry.Sheet;
    }

    /// <summary>Redoes the last undone step and returns the affected sheet, or null if none.</summary>
    public Worksheet? Redo()
    {
        if (!_redo.TryPop(out var entry)) return null;
        foreach (var ch in entry.Changes)
            entry.Sheet.SetCell(ch.Row, ch.Col, ch.After);
        _undo.Push(entry);
        return entry.Sheet;
    }

    public void Clear()
    {
        _undo.Clear();
        _redo.Clear();
    }
}
