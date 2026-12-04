using Microsoft.Graphics.Canvas.Text;
using Microsoft.Graphics.Canvas.UI.Xaml;
using Microsoft.UI.Input;
using Microsoft.UI.Xaml;
using Microsoft.UI.Xaml.Controls;
using Microsoft.UI.Xaml.Controls.Primitives;
using Microsoft.UI.Xaml.Input;
using Microsoft.UI.Xaml.Markup;
using Microsoft.UI.Xaml.Media;
using Microsoft.UI.Dispatching;
using Windows.ApplicationModel.DataTransfer;
using Windows.Foundation;
using Windows.Storage;
using Windows.System;
using Windows.UI;
using XlsxGrid.IO;

namespace XlsxGrid.WinUI;

/// <summary>
/// A spreadsheet viewer/editor for XLS and XLSX files. Fully custom-drawn (Win2D), virtualized to
/// Excel's 1,048,576 x 16,384 grid, with multiple sheets, selection, in-cell editing, clipboard and undo.
/// </summary>
public sealed class SpreadsheetView : UserControl
{
    // ---- Metrics (DIPs) ----
    private const double RowHeaderWidth = 56;
    private const double ColumnHeaderHeight = 28;
    private const double RowHeight = 24;
    private const double CharWidth = 8;            // Excel width units -> DIPs (14px body text)
    private const double DefaultColumnWidth = 72;  // ~8.43 characters

    // ---- Palette: resolved from the Fluent theme (see the Theme region) ----
    private SpreadsheetPalette _palette = SpreadsheetPalette.Light;
    private SpreadsheetPalette? _customPalette;
    private Color PaperColor => _palette.Paper;
    private Color GridColor => _palette.Grid;
    private Color HeaderColor => _palette.Header;
    private Color HeaderSelectedColor => _palette.HeaderSelected;
    private Color HeaderTextColor => _palette.HeaderText;
    private Color TextColor => _palette.Text;
    private Color AccentColor => _palette.Accent;
    private Color SelectionFill => _palette.SelectionFill;

    private enum Zone { Corner, ColumnHeader, RowHeader, Cell }
    private readonly record struct Hit(Zone Zone, int Row, int Col);

    // ---- Child elements ----
    private readonly CanvasControl _canvas = new();
    private readonly ScrollBar _vBar = new() { Orientation = Orientation.Vertical, SmallChange = RowHeight, IsTabStop = false };
    private readonly ScrollBar _hBar = new() { Orientation = Orientation.Horizontal, SmallChange = DefaultColumnWidth, IsTabStop = false };
    private readonly TextBox _editor;
    private readonly SelectorBar _tabs = new();
    private readonly Border _tabBar = new() { Padding = new Thickness(4, 2, 4, 2) };
    private bool _updatingTabs;

    // Invisible elements whose Background is a {ThemeResource ...}; reading their brushes gives us the
    // current Fluent colors for this control's theme (including RequestedTheme and the system accent).
    private readonly Grid _probes = new() { Width = 0, Height = 0, Opacity = 0, IsHitTestVisible = false };
    private readonly Dictionary<string, Border> _probeMap = new();
    private bool _probesBuilt;

    private readonly CanvasTextFormat _fmtLeft = MakeFormat(CanvasHorizontalAlignment.Left);
    private readonly CanvasTextFormat _fmtRight = MakeFormat(CanvasHorizontalAlignment.Right);
    private readonly CanvasTextFormat _fmtCenter = MakeFormat(CanvasHorizontalAlignment.Center);

    // ---- State ----
    private Workbook? _workbook;
    private int _sheetIndex;
    private readonly double[] _colX = new double[Worksheet.MaxColumns + 1]; // prefix sums of column widths

    // Selection: _active is the anchor/edit cell, _cursor is the moving corner, _sel the normalized rectangle.
    private int _activeRow, _activeCol, _cursorRow, _cursorCol;
    private CellRange _sel = new(0, 0, 0, 0);
    private bool _dragging;

    private bool _editing;
    private int _editRow, _editCol;

    public SpreadsheetView()
    {
        IsTabStop = true;
        UseSystemFocusVisuals = false;
        AllowFocusOnInteraction = true;
        XYFocusKeyboardNavigation = XYFocusKeyboardNavigationMode.Disabled;

        _editor = new TextBox
        {
            Visibility = Visibility.Collapsed,
            HorizontalAlignment = HorizontalAlignment.Left,
            VerticalAlignment = VerticalAlignment.Top,
            MinHeight = 0,
            Padding = new Thickness(3, 0, 3, 0),
            FontSize = 14,
            BorderThickness = new Thickness(2),
            BorderBrush = new SolidColorBrush(AccentColor),
            AcceptsReturn = false,
        };

        var root = new Grid();
        root.RowDefinitions.Add(new RowDefinition { Height = new GridLength(1, GridUnitType.Star) });
        root.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        root.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        root.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
        root.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });

        Grid.SetRow(_canvas, 0); Grid.SetColumn(_canvas, 0);
        Grid.SetRow(_editor, 0); Grid.SetColumn(_editor, 0);
        Grid.SetRow(_vBar, 0); Grid.SetColumn(_vBar, 1);
        Grid.SetRow(_hBar, 1); Grid.SetColumn(_hBar, 0);

        // Sheet tabs: a Fluent SelectorBar on a themed strip.
        _tabBar.Child = new ScrollViewer
        {
            HorizontalScrollBarVisibility = ScrollBarVisibility.Auto,
            VerticalScrollBarVisibility = ScrollBarVisibility.Disabled,
            HorizontalScrollMode = ScrollMode.Enabled,
            VerticalScrollMode = ScrollMode.Disabled,
            Content = _tabs,
        };
        Grid.SetRow(_tabBar, 2);
        Grid.SetColumn(_tabBar, 0);
        Grid.SetColumnSpan(_tabBar, 2);

        root.Children.Add(_canvas);
        root.Children.Add(_editor);
        root.Children.Add(_vBar);
        root.Children.Add(_hBar);
        root.Children.Add(_tabBar);
        root.Children.Add(_probes);
        Content = root;

        _canvas.Draw += OnDraw;
        _canvas.SizeChanged += (_, _) => UpdateScrollBars();
        _canvas.PointerPressed += OnPointerPressed;
        _canvas.PointerMoved += OnPointerMoved;
        _canvas.PointerReleased += OnPointerReleased;
        _canvas.PointerCanceled += (_, _) => _dragging = false;
        _canvas.PointerWheelChanged += OnPointerWheel;
        _canvas.DoubleTapped += (_, e) =>
        {
            var hit = HitTest(e.GetPosition(_canvas));
            if (hit.Zone == Zone.Cell) BeginEdit(null);
        };

        _vBar.ValueChanged += OnScroll;
        _hBar.ValueChanged += OnScroll;

        KeyDown += OnKeyDown;
        CharacterReceived += OnCharacterReceived;
        _editor.KeyDown += OnEditorKeyDown;
        _editor.LostFocus += (_, _) => CommitEdit(false);
        _tabs.SelectionChanged += OnTabSelectionChanged;

        // Theme: build probes once we're in the visual tree, then re-resolve whenever the theme flips
        // (system setting, app RequestedTheme, or this control's RequestedTheme).
        Loaded += OnLoaded;
        ActualThemeChanged += (_, _) =>
            DispatcherQueue.TryEnqueue(Microsoft.UI.Dispatching.DispatcherQueuePriority.Low, RefreshTheme);

        RebuildColumns();
        RebuildTabs();
    }

    // =====================================================================
    //  Public API
    // =====================================================================

    /// <summary>Raised when the selection or the active sheet changes.</summary>
    public event EventHandler? SelectionChanged;

    /// <summary>Raised when the active sheet changes.</summary>
    public event EventHandler? ActiveSheetChanged;

    /// <summary>Raised when any cell value changes (typing, paste, delete, undo/redo).</summary>
    public event EventHandler? ContentChanged;

    public bool IsReadOnly { get; set; }

    /// <summary>True after any edit since the workbook was loaded or last saved.</summary>
    public bool IsModified { get; private set; }

    public Workbook? Workbook
    {
        get => _workbook;
        set
        {
            CancelEdit();
            if (_workbook != null)
                foreach (var s in _workbook.Sheets) s.CellChanged -= OnCellChanged;

            _workbook = value;

            if (_workbook != null)
                foreach (var s in _workbook.Sheets) s.CellChanged += OnCellChanged;

            IsModified = false;
            RebuildTabs();
            SetActiveSheet(0);
        }
    }

    public Worksheet? ActiveSheet =>
        _workbook != null && (uint)_sheetIndex < (uint)_workbook.Sheets.Count ? _workbook.Sheets[_sheetIndex] : null;

    public int ActiveSheetIndex
    {
        get => _sheetIndex;
        set => SetActiveSheet(value);
    }

    public CellRange Selection => _sel;
    public (int Row, int Column) ActiveCell => (_activeRow, _activeCol);

    public string ActiveCellAddress => CellAddress.ToA1(_activeRow, _activeCol);

    public void NewWorkbook() => Workbook = XlsxGrid.Workbook.CreateEmpty();

    public void Load(Stream stream) => Workbook = XlsxGrid.Workbook.Load(stream);

    public void Save(Stream stream)
    {
        CommitEdit(false);
        _workbook?.SaveXlsx(stream);
        IsModified = false;
    }

    /// <summary>Opens an .xls or .xlsx file.</summary>
    public async Task OpenAsync(StorageFile file)
    {
        using var input = await file.OpenStreamForReadAsync();
        var buffer = new MemoryStream();
        await input.CopyToAsync(buffer);
        buffer.Position = 0;
        Workbook = await Task.Run(() => XlsxGrid.Workbook.Load(buffer));
    }

    /// <summary>Saves as .xlsx (even if the source was .xls).</summary>
    public async Task SaveAsync(StorageFile file)
    {
        if (_workbook == null) return;
        CommitEdit(false);

        var wb = _workbook;
        var buffer = new MemoryStream();
        await Task.Run(() => wb.SaveXlsx(buffer)); // serialize first so a failure can't truncate the file
        buffer.Position = 0;

        using var output = await file.OpenStreamForWriteAsync();
        output.SetLength(0);
        await buffer.CopyToAsync(output);
        IsModified = false;
    }

    public void Undo() => ApplyHistory(_workbook?.History.Undo());
    public void Redo() => ApplyHistory(_workbook?.History.Redo());

    public void Copy()
    {
        var text = BuildSelectionText();
        var package = new DataPackage { RequestedOperation = DataPackageOperation.Copy };
        package.SetText(text);
        try
        {
            Clipboard.SetContent(package);
            Clipboard.Flush();
        }
        catch { /* clipboard can be locked by another process */ }
    }

    public void Cut()
    {
        if (IsReadOnly) return;
        Copy();
        ClearSelection();
    }

    public async Task PasteAsync()
    {
        var ws = ActiveSheet;
        if (ws == null || IsReadOnly) return;

        string text;
        try
        {
            var view = Clipboard.GetContent();
            if (!view.Contains(StandardDataFormats.Text)) return;
            text = await view.GetTextAsync();
        }
        catch { return; }

        var rows = ClipboardText.Parse(text);
        if (rows.Count == 0) return;

        int r0 = _activeRow, c0 = _activeCol, maxCols = 0;
        var edits = new List<(int Row, int Col, Cell? After)>();
        for (int i = 0; i < rows.Count; i++)
        {
            maxCols = Math.Max(maxCols, rows[i].Count);
            for (int j = 0; j < rows[i].Count; j++)
            {
                int r = r0 + i, c = c0 + j;
                if (r >= Worksheet.MaxRows || c >= Worksheet.MaxColumns) continue;
                edits.Add((r, c, ParseInput(rows[i][j])));
            }
        }

        _workbook!.History.Apply(ws, edits);

        _cursorRow = Math.Min(r0 + rows.Count - 1, Worksheet.MaxRows - 1);
        _cursorCol = Math.Min(c0 + Math.Max(maxCols, 1) - 1, Worksheet.MaxColumns - 1);
        _sel = CellRange.Between(_activeRow, _activeCol, _cursorRow, _cursorCol);
        RaiseSelectionChanged();
        _canvas.Invalidate();
    }

    public void ClearSelection()
    {
        var ws = ActiveSheet;
        if (ws == null || IsReadOnly) return;
        var edits = ws.CellsInRange(_sel).Select(t => (t.Row, t.Col, (Cell?)null)).ToList();
        _workbook!.History.Apply(ws, edits);
    }

    public void SelectAll()
    {
        var ws = ActiveSheet;
        if (ws == null) return;
        _activeRow = _activeCol = 0;
        _cursorRow = Math.Max(0, ws.UsedRowCount - 1);
        _cursorCol = Math.Max(0, ws.UsedColumnCount - 1);
        _sel = CellRange.Between(0, 0, _cursorRow, _cursorCol);
        RaiseSelectionChanged();
        _canvas.Invalidate();
    }

    public void ScrollIntoView(int row, int col)
    {
        double viewW = ViewWidth, viewH = ViewHeight;

        double top = row * RowHeight, bottom = top + RowHeight;
        if (top < _vBar.Value) _vBar.Value = top;
        else if (bottom > _vBar.Value + viewH) _vBar.Value = bottom - viewH;

        double left = _colX[col], right = _colX[col + 1];
        if (left < _hBar.Value) _hBar.Value = left;
        else if (right > _hBar.Value + viewW) _hBar.Value = right - viewW;
    }

    // =====================================================================
    //  Sheets & layout
    // =====================================================================

    private void SetActiveSheet(int index)
    {
        CancelEdit();
        int count = _workbook?.Sheets.Count ?? 0;
        _sheetIndex = count == 0 ? 0 : Math.Clamp(index, 0, count - 1);

        RebuildColumns();
        _activeRow = _activeCol = _cursorRow = _cursorCol = 0;
        _sel = new CellRange(0, 0, 0, 0);
        _hBar.Value = 0;
        _vBar.Value = 0;
        UpdateScrollBars();
        UpdateTabHighlight();
        _canvas.Invalidate();

        ActiveSheetChanged?.Invoke(this, EventArgs.Empty);
        RaiseSelectionChanged();
    }

    private void RebuildColumns()
    {
        var ws = ActiveSheet;
        double x = 0;
        for (int c = 0; c < Worksheet.MaxColumns; c++)
        {
            _colX[c] = x;
            x += ColumnWidth(ws, c);
        }
        _colX[Worksheet.MaxColumns] = x;
    }

    private static double ColumnWidth(Worksheet? ws, int col)
    {
        if (ws != null && ws.ColumnWidths.TryGetValue(col, out var chars))
            return chars <= 0 ? 0 : Math.Round(chars * CharWidth + 5);
        return DefaultColumnWidth;
    }

    private double ViewWidth => Math.Max(0, _canvas.ActualWidth - RowHeaderWidth);
    private double ViewHeight => Math.Max(0, _canvas.ActualHeight - ColumnHeaderHeight);

    private void UpdateScrollBars()
    {
        double viewW = ViewWidth, viewH = ViewHeight;

        _vBar.Maximum = Math.Max(0, Worksheet.MaxRows * RowHeight - viewH);
        _vBar.ViewportSize = viewH;
        _vBar.LargeChange = Math.Max(RowHeight, viewH - RowHeight);

        _hBar.Maximum = Math.Max(0, _colX[Worksheet.MaxColumns] - viewW);
        _hBar.ViewportSize = viewW;
        _hBar.LargeChange = Math.Max(DefaultColumnWidth, viewW - DefaultColumnWidth);

        _canvas.Invalidate();
    }

    private int ColumnAt(double x)
    {
        if (x <= 0) return 0;
        int lo = 0, hi = Worksheet.MaxColumns - 1;
        while (lo < hi)
        {
            int mid = (lo + hi + 1) >> 1;
            if (_colX[mid] <= x) lo = mid; else hi = mid - 1;
        }
        return lo;
    }

    private void RebuildTabs()
    {
        _updatingTabs = true;
        _tabs.Items.Clear();
        if (_workbook != null)
            foreach (var sheet in _workbook.Sheets)
                _tabs.Items.Add(new SelectorBarItem { Text = sheet.Name });
        _updatingTabs = false;
        UpdateTabHighlight();
    }

    private void UpdateTabHighlight()
    {
        _updatingTabs = true;
        _tabs.SelectedItem = (uint)_sheetIndex < (uint)_tabs.Items.Count ? _tabs.Items[_sheetIndex] : null;
        _updatingTabs = false;
    }

    private void OnTabSelectionChanged(SelectorBar sender, SelectorBarSelectionChangedEventArgs e)
    {
        if (_updatingTabs) return;
        int index = sender.Items.IndexOf(sender.SelectedItem);
        if (index < 0 || index == _sheetIndex) return;
        SetActiveSheet(index);
        Focus(FocusState.Programmatic);
    }

    private void OnCellChanged(object? sender, CellChangedEventArgs e)
    {
        IsModified = true;
        _canvas.Invalidate();
        ContentChanged?.Invoke(this, EventArgs.Empty);
    }

    private void ApplyHistory(Worksheet? affected)
    {
        if (affected == null || _workbook == null) return;
        int index = _workbook.Sheets.IndexOf(affected);
        if (index >= 0 && index != _sheetIndex) SetActiveSheet(index);
        _canvas.Invalidate();
    }

    // =====================================================================
    //  Drawing
    // =====================================================================

    // =====================================================================
    //  Theme
    // =====================================================================

    // Fluent (WinUI 3) theme tokens we read. Anything that fails to resolve falls back to SpreadsheetPalette.Light/Dark.
    private static readonly string[] ProbeKeys =
    {
        "TextFillColorPrimaryBrush",
        "TextFillColorSecondaryBrush",
        "AccentFillColorDefaultBrush",
        "SolidBackgroundFillColorTertiaryBrush",
        "SolidBackgroundFillColorSecondaryBrush",
    };

    /// <summary>
    /// Overrides the theme-derived colors. Set to null to follow the Fluent theme again.
    /// To switch between light and dark, set <c>RequestedTheme</c> on the control (or an ancestor):
    /// <c>ElementTheme.Default</c> follows the app/system, <c>Light</c> and <c>Dark</c> force a theme.
    /// </summary>
    public SpreadsheetPalette? CustomPalette
    {
        get => _customPalette;
        set
        {
            _customPalette = value;
            RefreshTheme();
        }
    }

    /// <summary>The palette currently used for drawing.</summary>
    public SpreadsheetPalette Palette => _palette;

    private void OnLoaded(object sender, RoutedEventArgs e)
    {
        if (!_probesBuilt)
        {
            _probesBuilt = true;
            foreach (var key in ProbeKeys)
            {
                try
                {
                    var probe = (Border)XamlReader.Load(
                        $"<Border xmlns=\"http://schemas.microsoft.com/winfx/2006/xaml/presentation\" Background=\"{{ThemeResource {key}}}\"/>");
                    _probes.Children.Add(probe);
                    _probeMap[key] = probe;
                }
                catch
                {
                    // Unknown token on this Windows App SDK version: that color uses the built-in fallback.
                }
            }
        }
        RefreshTheme();
    }

    private void RefreshTheme()
    {
        _palette = ResolvePalette();
        _editor.BorderBrush = new SolidColorBrush(_palette.Accent);
        _tabBar.Background = new SolidColorBrush(_palette.Header);
        _canvas.Invalidate();
    }

    private SpreadsheetPalette ResolvePalette()
    {
        if (_customPalette != null) return _customPalette;

        var fallback = ActualTheme == ElementTheme.Dark ? SpreadsheetPalette.Dark : SpreadsheetPalette.Light;
        var text = ReadToken("TextFillColorPrimaryBrush", fallback.Text);
        var accent = ReadToken("AccentFillColorDefaultBrush", fallback.Accent);

        return new SpreadsheetPalette(
            Paper: ReadToken("SolidBackgroundFillColorTertiaryBrush", fallback.Paper),
            Grid: WithAlpha(text, 36),
            Header: ReadToken("SolidBackgroundFillColorSecondaryBrush", fallback.Header),
            HeaderText: ReadToken("TextFillColorSecondaryBrush", fallback.HeaderText),
            HeaderSelected: WithAlpha(accent, 70),
            Text: text,
            Accent: accent,
            SelectionFill: WithAlpha(accent, 40));
    }

    private Color ReadToken(string key, Color fallback) =>
        _probeMap.TryGetValue(key, out var probe) && probe.Background is SolidColorBrush brush ? brush.Color : fallback;

    private static Color WithAlpha(Color c, byte alpha) => Color.FromArgb(alpha, c.R, c.G, c.B);

    // =====================================================================
    //  Drawing helpers
    // =====================================================================

    private static CanvasTextFormat MakeFormat(CanvasHorizontalAlignment h) => new()
    {
        FontFamily = "Segoe UI Variable Text", // Windows 11 system font; falls back to Segoe UI on Windows 10
        FontSize = 14,
        HorizontalAlignment = h,
        VerticalAlignment = CanvasVerticalAlignment.Center,
        WordWrapping = CanvasWordWrapping.NoWrap,
    };

    private void OnDraw(CanvasControl sender, CanvasDrawEventArgs args)
    {
        var ds = args.DrawingSession;
        double w = sender.ActualWidth, h = sender.ActualHeight;
        ds.Clear(PaperColor);

        var ws = ActiveSheet;
        if (ws == null || w <= RowHeaderWidth || h <= ColumnHeaderHeight) return;

        double vx = _hBar.Value, vy = _vBar.Value;
        double gx0 = RowHeaderWidth, gy0 = ColumnHeaderHeight;

        int r0 = (int)Math.Floor(vy / RowHeight);
        int r1 = Math.Min(Worksheet.MaxRows - 1, (int)Math.Floor((vy + h - gy0) / RowHeight));
        int c0 = ColumnAt(vx);
        int c1 = ColumnAt(vx + w - gx0);

        double X(int c) => gx0 + _colX[c] - vx;
        double Y(int r) => gy0 + r * RowHeight - vy;

        // ---- Cell area ----
        using (ds.CreateLayer(1f, new Rect(gx0, gy0, w - gx0, h - gy0)))
        {
            for (int c = c0; c <= c1 + 1 && c <= Worksheet.MaxColumns; c++)
            {
                float x = (float)Math.Round(X(c)) + 0.5f;
                ds.DrawLine(x, (float)gy0, x, (float)h, GridColor, 1f);
            }
            for (int r = r0; r <= r1 + 1; r++)
            {
                float y = (float)Math.Round(Y(r)) + 0.5f;
                ds.DrawLine((float)gx0, y, (float)w, y, GridColor, 1f);
            }

            for (int r = r0; r <= r1; r++)
            {
                double y = Y(r);
                for (int c = c0; c <= c1; c++)
                {
                    var cell = ws.GetCell(r, c);
                    if (cell == null) continue;

                    string text = CellText(cell, edit: false);
                    if (text.Length == 0) continue;

                    double cw = _colX[c + 1] - _colX[c];
                    if (cw <= 0) continue;
                    double x = X(c);

                    var fmt = cell.Value.Type switch
                    {
                        CellType.Number => _fmtRight,
                        CellType.Boolean or CellType.Error => _fmtCenter,
                        _ => _fmtLeft,
                    };

                    // One clip layer per non-empty cell keeps long text inside its cell.
                    using (ds.CreateLayer(1f, new Rect(x, y, cw, RowHeight)))
                        ds.DrawText(text, new Rect(x + 3, y, Math.Max(0, cw - 6), RowHeight), TextColor, fmt);
                }
            }

            // ---- Selection ----
            int sr1 = Math.Max(_sel.Row1, r0), sr2 = Math.Min(_sel.Row2, r1 + 1);
            int sc1 = Math.Max(_sel.Col1, c0), sc2 = Math.Min(_sel.Col2, c1 + 1);
            if (sr1 <= sr2 && sc1 <= sc2)
            {
                // Clamp just outside the viewport so whole-row/column selections stay cheap to draw;
                // the clip layer hides the overshoot.
                double left = Math.Max(X(_sel.Col1), gx0 - 4), top = Math.Max(Y(_sel.Row1), gy0 - 4);
                double right = Math.Min(X(_sel.Col2 + 1), w + 4), bottom = Math.Min(Y(_sel.Row2 + 1), h + 4);
                var rect = new Rect(left, top, right - left, bottom - top);

                ds.FillRectangle(rect, SelectionFill);
                ds.DrawRectangle(rect, AccentColor, 2f);

                // Active cell stays "white" so it reads as the edit target.
                var active = new Rect(X(_activeCol), Y(_activeRow), _colX[_activeCol + 1] - _colX[_activeCol], RowHeight);
                if (_sel.RowCount * _sel.ColumnCount > 1)
                {
                    ds.FillRectangle(active, PaperColor);
                    var ac = ws.GetCell(_activeRow, _activeCol);
                    if (ac != null)
                    {
                        string t = CellText(ac, edit: false);
                        var fmt = ac.Value.Type == CellType.Number ? _fmtRight
                            : ac.Value.Type is CellType.Boolean or CellType.Error ? _fmtCenter : _fmtLeft;
                        using (ds.CreateLayer(1f, active))
                            ds.DrawText(t, new Rect(active.X + 3, active.Y, Math.Max(0, active.Width - 6), RowHeight), TextColor, fmt);
                    }
                    ds.DrawRectangle(active, AccentColor, 2f);
                }
            }
        }

        // ---- Column headers ----
        using (ds.CreateLayer(1f, new Rect(gx0, 0, w - gx0, gy0)))
        {
            ds.FillRectangle(new Rect(gx0, 0, w - gx0, gy0), HeaderColor);
            for (int c = c0; c <= c1; c++)
            {
                double cw = _colX[c + 1] - _colX[c];
                if (cw <= 0) continue;
                double x = X(c);
                var rect = new Rect(x, 0, cw, gy0);
                if (c >= _sel.Col1 && c <= _sel.Col2) ds.FillRectangle(rect, HeaderSelectedColor);
                float line = (float)Math.Round(x + cw) - 0.5f;
                ds.DrawLine(line, 0, line, (float)gy0, GridColor, 1f);
                ds.DrawText(CellAddress.ColumnName(c), rect, HeaderTextColor, _fmtCenter);
            }
            ds.DrawLine((float)gx0, (float)gy0 - 0.5f, (float)w, (float)gy0 - 0.5f, GridColor, 1f);
        }

        // ---- Row headers ----
        using (ds.CreateLayer(1f, new Rect(0, gy0, gx0, h - gy0)))
        {
            ds.FillRectangle(new Rect(0, gy0, gx0, h - gy0), HeaderColor);
            for (int r = r0; r <= r1; r++)
            {
                double y = Y(r);
                var rect = new Rect(0, y, gx0, RowHeight);
                if (r >= _sel.Row1 && r <= _sel.Row2) ds.FillRectangle(rect, HeaderSelectedColor);
                float line = (float)Math.Round(y + RowHeight) - 0.5f;
                ds.DrawLine(0, line, (float)gx0, line, GridColor, 1f);
                ds.DrawText((r + 1).ToString(), rect, HeaderTextColor, _fmtCenter);
            }
            ds.DrawLine((float)gx0 - 0.5f, (float)gy0, (float)gx0 - 0.5f, (float)h, GridColor, 1f);
        }

        // ---- Corner ----
        ds.FillRectangle(new Rect(0, 0, gx0, gy0), HeaderColor);
        ds.DrawLine((float)gx0 - 0.5f, 0, (float)gx0 - 0.5f, (float)gy0, GridColor, 1f);
        ds.DrawLine(0, (float)gy0 - 0.5f, (float)gx0, (float)gy0 - 0.5f, GridColor, 1f);
    }

    // =====================================================================
    //  Pointer input
    // =====================================================================

    private Hit HitTest(Point p)
    {
        double vx = _hBar.Value, vy = _vBar.Value;
        int row = Math.Clamp((int)Math.Floor((p.Y - ColumnHeaderHeight + vy) / RowHeight), 0, Worksheet.MaxRows - 1);
        int col = ColumnAt(p.X - RowHeaderWidth + vx);

        Zone zone =
            p.X < RowHeaderWidth && p.Y < ColumnHeaderHeight ? Zone.Corner :
            p.Y < ColumnHeaderHeight ? Zone.ColumnHeader :
            p.X < RowHeaderWidth ? Zone.RowHeader : Zone.Cell;
        return new Hit(zone, row, col);
    }

    private void OnPointerPressed(object sender, PointerRoutedEventArgs e)
    {
        if (ActiveSheet == null) return;
        CommitEdit(false);
        Focus(FocusState.Pointer);

        var point = e.GetCurrentPoint(_canvas);
        if (!point.Properties.IsLeftButtonPressed) return;

        bool shift = e.KeyModifiers.HasFlag(VirtualKeyModifiers.Shift);
        var hit = HitTest(point.Position);

        switch (hit.Zone)
        {
            case Zone.Cell:
                Move(hit.Row, hit.Col, shift);
                _dragging = true;
                _canvas.CapturePointer(e.Pointer);
                break;

            case Zone.ColumnHeader:
                if (!shift) { _activeRow = 0; _activeCol = hit.Col; }
                _cursorRow = Worksheet.MaxRows - 1;
                _cursorCol = hit.Col;
                _sel = CellRange.Between(0, _activeCol, Worksheet.MaxRows - 1, hit.Col);
                RaiseSelectionChanged();
                _canvas.Invalidate();
                break;

            case Zone.RowHeader:
                _activeRow = hit.Row; _activeCol = 0;
                _cursorRow = hit.Row; _cursorCol = Worksheet.MaxColumns - 1;
                _sel = new CellRange(hit.Row, 0, hit.Row, Worksheet.MaxColumns - 1);
                RaiseSelectionChanged();
                _canvas.Invalidate();
                break;

            case Zone.Corner:
                SelectAll();
                break;
        }
        e.Handled = true;
    }

    private void OnPointerMoved(object sender, PointerRoutedEventArgs e)
    {
        if (!_dragging) return;
        var point = e.GetCurrentPoint(_canvas);
        if (!point.Properties.IsLeftButtonPressed) { _dragging = false; return; }
        var hit = HitTest(point.Position);
        Move(hit.Row, hit.Col, true);
    }

    private void OnPointerReleased(object sender, PointerRoutedEventArgs e)
    {
        _dragging = false;
        _canvas.ReleasePointerCapture(e.Pointer);
    }

    private void OnPointerWheel(object sender, PointerRoutedEventArgs e)
    {
        var props = e.GetCurrentPoint(_canvas).Properties;
        double notches = props.MouseWheelDelta / 120.0;
        bool horizontal = props.IsHorizontalMouseWheel || e.KeyModifiers.HasFlag(VirtualKeyModifiers.Shift);

        if (horizontal) _hBar.Value = Math.Clamp(_hBar.Value - notches * DefaultColumnWidth, 0, _hBar.Maximum);
        else _vBar.Value = Math.Clamp(_vBar.Value - notches * RowHeight * 3, 0, _vBar.Maximum);
        e.Handled = true;
    }

    private void OnScroll(object sender, RangeBaseValueChangedEventArgs e)
    {
        if (_editing) PositionEditor();
        _canvas.Invalidate();
    }

    // =====================================================================
    //  Keyboard & selection
    // =====================================================================

    private static bool IsDown(VirtualKey key) =>
        InputKeyboardSource.GetKeyStateForCurrentThread(key).HasFlag(Windows.UI.Core.CoreVirtualKeyStates.Down);

    private void OnKeyDown(object sender, KeyRoutedEventArgs e)
    {
        var ws = ActiveSheet;
        if (_editing || ws == null) return;

        bool ctrl = IsDown(VirtualKey.Control), shift = IsDown(VirtualKey.Shift);
        int pr = shift ? _cursorRow : _activeRow;
        int pc = shift ? _cursorCol : _activeCol;
        int page = Math.Max(1, (int)(ViewHeight / RowHeight) - 1);
        bool handled = true;

        switch (e.Key)
        {
            case VirtualKey.Up: Move(pr - 1, pc, shift); break;
            case VirtualKey.Down: Move(pr + 1, pc, shift); break;
            case VirtualKey.Left: Move(pr, pc - 1, shift); break;
            case VirtualKey.Right: Move(pr, pc + 1, shift); break;
            case VirtualKey.PageUp: Move(pr - page, pc, shift); break;
            case VirtualKey.PageDown: Move(pr + page, pc, shift); break;
            case VirtualKey.Tab: Move(_activeRow, _activeCol + (shift ? -1 : 1), false); break;
            case VirtualKey.Enter: Move(_activeRow + (shift ? -1 : 1), _activeCol, false); break;
            case VirtualKey.Home:
                if (ctrl) Move(0, 0, shift); else Move(pr, 0, shift);
                break;
            case VirtualKey.End:
                if (ctrl) Move(Math.Max(0, ws.UsedRowCount - 1), Math.Max(0, ws.UsedColumnCount - 1), shift);
                else Move(pr, Math.Max(0, ws.UsedColumnCount - 1), shift);
                break;
            case VirtualKey.F2: BeginEdit(null); break;
            case VirtualKey.Delete: ClearSelection(); break;
            case VirtualKey.A when ctrl: SelectAll(); break;
            case VirtualKey.C when ctrl: Copy(); break;
            case VirtualKey.X when ctrl: Cut(); break;
            case VirtualKey.V when ctrl: _ = PasteAsync(); break;
            case VirtualKey.Z when ctrl: Undo(); break;
            case VirtualKey.Y when ctrl: Redo(); break;
            default: handled = false; break;
        }
        e.Handled = handled;
    }

    private void OnCharacterReceived(UIElement sender, CharacterReceivedRoutedEventArgs e)
    {
        if (_editing || ActiveSheet == null || IsReadOnly) return;
        char ch = e.Character;
        if (char.IsControl(ch)) return; // Ctrl+key, Enter, Tab, Backspace...
        BeginEdit(ch.ToString());
        e.Handled = true;
    }

    /// <summary>Moves the active cell (or, when extending, the selection corner).</summary>
    private void Move(int row, int col, bool extend)
    {
        row = Math.Clamp(row, 0, Worksheet.MaxRows - 1);
        col = Math.Clamp(col, 0, Worksheet.MaxColumns - 1);

        if (extend)
        {
            _cursorRow = row;
            _cursorCol = col;
        }
        else
        {
            _activeRow = _cursorRow = row;
            _activeCol = _cursorCol = col;
        }
        _sel = CellRange.Between(_activeRow, _activeCol, _cursorRow, _cursorCol);

        ScrollIntoView(row, col);
        _canvas.Invalidate();
        RaiseSelectionChanged();
    }

    private void RaiseSelectionChanged() => SelectionChanged?.Invoke(this, EventArgs.Empty);

    // =====================================================================
    //  Editing
    // =====================================================================

    private void BeginEdit(string? initialText)
    {
        var ws = ActiveSheet;
        if (ws == null || IsReadOnly || _editing) return;

        _editRow = _activeRow;
        _editCol = _activeCol;
        ScrollIntoView(_editRow, _editCol);

        var cell = ws.GetCell(_editRow, _editCol);
        _editing = true;
        _editor.Text = initialText ?? (cell == null ? "" : CellText(cell, edit: true));
        PositionEditor();
        _editor.Visibility = Visibility.Visible;
        _editor.UpdateLayout();
        _editor.Focus(FocusState.Programmatic);
        _editor.Select(_editor.Text.Length, 0);
    }

    private void PositionEditor()
    {
        double x = RowHeaderWidth + _colX[_editCol] - _hBar.Value;
        double y = ColumnHeaderHeight + _editRow * RowHeight - _vBar.Value;
        double cellWidth = _colX[_editCol + 1] - _colX[_editCol];

        _editor.Margin = new Thickness(x - 1, y - 2, 0, 0);
        _editor.Width = Math.Max(cellWidth, 80) + 2;
        _editor.Height = RowHeight + 4;
    }

    private void CommitEdit(bool refocus)
    {
        if (!_editing) return;
        _editing = false; // set first: collapsing the editor raises LostFocus
        string text = _editor.Text;
        _editor.Visibility = Visibility.Collapsed;

        var ws = ActiveSheet;
        if (ws != null && _workbook != null)
            _workbook.History.Apply(ws, new[] { (_editRow, _editCol, ParseInput(text)) });

        if (refocus) Focus(FocusState.Programmatic);
    }

    private void CancelEdit()
    {
        if (!_editing) return;
        _editing = false;
        _editor.Visibility = Visibility.Collapsed;
        Focus(FocusState.Programmatic);
    }

    private void OnEditorKeyDown(object sender, KeyRoutedEventArgs e)
    {
        bool shift = IsDown(VirtualKey.Shift);
        switch (e.Key)
        {
            case VirtualKey.Enter:
                CommitEdit(true);
                Move(_activeRow + (shift ? -1 : 1), _activeCol, false);
                e.Handled = true;
                break;
            case VirtualKey.Tab:
                CommitEdit(true);
                Move(_activeRow, _activeCol + (shift ? -1 : 1), false);
                e.Handled = true;
                break;
            case VirtualKey.Escape:
                CancelEdit();
                e.Handled = true;
                break;
        }
    }

    // =====================================================================
    //  Text conversion & clipboard helpers
    // =====================================================================

    /// <summary>Typed text to a cell: "=..." is a formula (not calculated in v1), otherwise value parsing.</summary>
    private static Cell? ParseInput(string text)
    {
        if (text.Length == 0) return null;
        if (text[0] == '=' && text.Length > 1) return new Cell(CellValue.Empty, text[1..]);
        var value = CellValue.Parse(text);
        return value.IsEmpty ? null : new Cell(value);
    }

    private static string CellText(Cell cell, bool edit)
    {
        if (cell.Formula != null && (edit || cell.Value.IsEmpty)) return "=" + cell.Formula;
        return edit ? cell.Value.ToEditString() : cell.Value.ToDisplayString();
    }

    private string BuildSelectionText()
    {
        var ws = ActiveSheet;
        if (ws == null) return "";

        // Never walk a whole-column/row selection: clamp to the used range.
        int ur = ws.UsedRowCount, uc = ws.UsedColumnCount;
        int r2 = Math.Min(_sel.Row2, ur - 1), c2 = Math.Min(_sel.Col2, uc - 1);
        if (_sel.Row1 > r2 || _sel.Col1 > c2) return "";

        var rows = new List<IReadOnlyList<string>>();
        for (int r = _sel.Row1; r <= r2; r++)
        {
            var row = new List<string>();
            for (int c = _sel.Col1; c <= c2; c++)
            {
                var cell = ws.GetCell(r, c);
                row.Add(cell == null ? "" : CellText(cell, edit: true));
            }
            rows.Add(row);
        }
        return ClipboardText.Format(rows);
    }
}
