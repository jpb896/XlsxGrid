using Microsoft.UI.Xaml;
using Microsoft.UI.Xaml.Controls;
using Microsoft.UI.Xaml.Media;
using Windows.Storage.Pickers;
using WinRT.Interop;
using XlsxGrid.WinUI;

namespace XlsxGrid.SampleApp;

public sealed partial class MainWindow : Window
{
    private string _fileName = "Untitled";

    public MainWindow()
    {
        InitializeComponent();

        // Windows 11 material: Mica behind the window, the spreadsheet draws its own themed surface.
        SystemBackdrop = new MicaBackdrop();

        Sheet.SelectionChanged += (_, _) => UpdateStatus();
        Sheet.ActiveSheetChanged += (_, _) => UpdateStatus();
        Sheet.ContentChanged += (_, _) => UpdateStatus();

        LoadSampleWorkbook();
    }

    /// <summary>
    /// "Use system setting" follows Windows/app theme. Light/Dark are applied either to the whole window or,
    /// with "Apply theme to grid only", just to the SpreadsheetView through its RequestedTheme.
    /// </summary>
    private void OnThemeChanged(object sender, RoutedEventArgs e)
    {
        var theme = ThemeLightItem.IsChecked ? ElementTheme.Light
            : ThemeDarkItem.IsChecked ? ElementTheme.Dark
            : ElementTheme.Default;
        bool gridOnly = GridOnlyItem.IsChecked;

        Root.RequestedTheme = gridOnly ? ElementTheme.Default : theme;
        Sheet.RequestedTheme = gridOnly ? theme : ElementTheme.Default;
    }

    private void OnDensityChanged(object sender, RoutedEventArgs e) =>
        Sheet.Density = ComfortableItem.IsChecked ? SpreadsheetDensity.Standard : SpreadsheetDensity.Compact;

    // ---- Toolbar handlers ----

    private void OnNew(object sender, RoutedEventArgs e)
    {
        _fileName = "Untitled";
        Sheet.NewWorkbook();
        UpdateStatus();
    }

    private async void OnOpen(object sender, RoutedEventArgs e)
    {
        var picker = new FileOpenPicker();
        InitializeWithWindow.Initialize(picker, WindowNative.GetWindowHandle(this));
        picker.FileTypeFilter.Add(".xlsx");
        picker.FileTypeFilter.Add(".xls");

        var file = await picker.PickSingleFileAsync();
        if (file == null) return;

        try
        {
            await Sheet.OpenAsync(file);
            _fileName = file.Name;
            UpdateStatus();
        }
        catch (Exception ex)
        {
            await ShowErrorAsync("Could not open the file", ex.Message);
        }
    }

    private async void OnSaveAs(object sender, RoutedEventArgs e)
    {
        var picker = new FileSavePicker { SuggestedFileName = Path.GetFileNameWithoutExtension(_fileName) };
        InitializeWithWindow.Initialize(picker, WindowNative.GetWindowHandle(this));
        picker.FileTypeChoices.Add("Excel Workbook", new List<string> { ".xlsx" });

        var file = await picker.PickSaveFileAsync();
        if (file == null) return;

        try
        {
            await Sheet.SaveAsync(file);
            _fileName = file.Name;
            UpdateStatus();
        }
        catch (Exception ex)
        {
            await ShowErrorAsync("Could not save the file", ex.Message);
        }
    }

    private void OnLoadSample(object sender, RoutedEventArgs e) => LoadSampleWorkbook();
    private void OnUndo(object sender, RoutedEventArgs e) => Sheet.Undo();
    private void OnRedo(object sender, RoutedEventArgs e) => Sheet.Redo();
    private void OnReadOnlyToggled(object sender, RoutedEventArgs e) => Sheet.IsReadOnly = ReadOnlyToggle.IsChecked == true;

    // ---- Helpers ----

    private void LoadSampleWorkbook()
    {
        var wb = new Workbook();

        var budget = new Worksheet("Budget");
        string[] headers = { "Item", "Q1", "Q2", "Q3", "Q4", "Total" };
        for (int c = 0; c < headers.Length; c++)
            budget.SetValue(0, c, CellValue.FromText(headers[c]));

        (string Name, double[] Q)[] rows =
        {
            ("Hosting",   new[] { 1200.0, 1250, 1300, 1400 }),
            ("Licences",  new[] { 800.0, 800, 900, 900 }),
            ("Support",   new[] { 450.5, 460, 475.25, 480 }),
            ("Marketing", new[] { 2000.0, 1500, 2500, 3000 }),
        };

        for (int r = 0; r < rows.Length; r++)
        {
            int row = r + 1;
            budget.SetValue(row, 0, CellValue.FromText(rows[r].Name));
            for (int q = 0; q < 4; q++)
                budget.SetValue(row, q + 1, CellValue.FromNumber(rows[r].Q[q]));

            // A formula with a cached result: the grid shows the value, the editor shows "=SUM(...)".
            string range = $"B{row + 1}:E{row + 1}";
            budget.SetCell(row, 5, new Cell(CellValue.FromNumber(rows[r].Q.Sum()), $"SUM({range})"));
        }

        int totalRow = rows.Length + 1;
        budget.SetValue(totalRow, 0, CellValue.FromText("Total"));
        for (int c = 1; c <= 5; c++)
        {
            double sum = 0;
            for (int r = 1; r <= rows.Length; r++) sum += budget.GetValue(r, c).Number;
            string col = CellAddress.ColumnName(c);
            budget.SetCell(totalRow, c, new Cell(CellValue.FromNumber(sum), $"SUM({col}2:{col}{rows.Length + 1})"));
        }

        budget.ColumnWidths[0] = 18;
        for (int c = 1; c <= 5; c++) budget.ColumnWidths[c] = 12;
        wb.Sheets.Add(budget);

        var notes = new Worksheet("Notes");
        notes.SetValue(0, 0, CellValue.FromText("Try: arrow keys, typing, F2, Delete, Ctrl+C/V/Z/Y, Shift+click."));
        notes.SetValue(1, 0, CellValue.FromText("Edits in 'Budget' don't recalculate yet: formulas are preserved, not evaluated."));
        notes.SetValue(2, 0, CellValue.FromBoolean(true));
        notes.SetValue(3, 0, CellValue.FromError("#N/A"));
        notes.ColumnWidths[0] = 70;
        wb.Sheets.Add(notes);

        _fileName = "Sample";
        Sheet.Workbook = wb;
        UpdateStatus();
    }

    private void UpdateStatus()
    {
        var sel = Sheet.Selection;
        AddressBox.Text = Sheet.ActiveCellAddress;

        string range = sel.RowCount * sel.ColumnCount > 1
            ? $"  |  {sel.RowCount:N0} x {sel.ColumnCount:N0} selected"
            : "";
        string sheetName = Sheet.ActiveSheet?.Name ?? "-";
        string modified = Sheet.IsModified ? "  |  modified" : "";

        StatusText.Text = $"{_fileName}  |  {sheetName}{range}{modified}";
        Title = $"{_fileName}{(Sheet.IsModified ? " *" : "")} - XlsxGrid sample";
    }

    private async Task ShowErrorAsync(string title, string message)
    {
        var dialog = new ContentDialog
        {
            Title = title,
            Content = message,
            CloseButtonText = "OK",
            XamlRoot = Content.XamlRoot,
        };
        await dialog.ShowAsync();
    }
}
