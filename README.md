# XlsxGrid

A WinUI 3 / Windows App SDK control for viewing and editing `.xls` and `.xlsx` files.

```
XlsxGrid.Core/    net8.0 library, no UI dependencies
  Workbook, Worksheet, Cell, CellValue, CellRange, EditHistory
  IO/XlsxReader, XlsxWriter     own OOXML implementation (System.IO.Compression + System.Xml)
  IO/XlsReader, CompoundFile    own BIFF8 + OLE2 reader
XlsxGrid.WinUI/   net8.0-windows, SpreadsheetView (Win2D-drawn, virtualized grid)
```

## Build

```
dotnet new sln -n XlsxGrid
dotnet sln add XlsxGrid.Core XlsxGrid.WinUI XlsxGrid.SampleApp
dotnet build -c Debug -p:Platform=x64
dotnet run --project XlsxGrid.SampleApp -p:Platform=x64
```

`XlsxGrid.SampleApp` is an unpackaged, self-contained WinUI 3 app: New / Open (.xls, .xlsx) / Save as
(.xlsx) / Undo / Redo / read-only toggle, an address box, a status bar, and a built-in sample workbook
(two sheets, formulas with cached values, a boolean and an error cell).

NuGet versions in `XlsxGrid.WinUI.csproj` are floating (`1.8.*`, `1.3.*`); pin whatever restores for you.

## Use

```csharp
// Hosting
var sheet = new SpreadsheetView();
RootGrid.Children.Add(sheet);

// Open / save (file pickers must be initialized with your window handle)
await sheet.OpenAsync(storageFile);          // .xls or .xlsx, detected from content
await sheet.SaveAsync(outputFile);           // always writes .xlsx

// Model access
var ws = sheet.ActiveSheet!;
ws.SetValue(0, 0, CellValue.FromText("Total"));
ws.SetValue(0, 1, CellValue.FromNumber(42));

// Events
sheet.SelectionChanged += (_, _) => AddressBox.Text = sheet.ActiveCellAddress;
sheet.ContentChanged   += (_, _) => Title = sheet.IsModified ? "Book *" : "Book";
```

Core works without any UI, e.g. for conversion or tests:

```csharp
var wb = Workbook.Load("old.xls");
wb.SaveXlsx("new.xlsx");
```

## Theming

`SpreadsheetView` follows the Fluent theme automatically: dark on a dark theme, light on a light theme,
with the user's Windows accent color for selection. Colors are read from WinUI theme tokens
(`TextFillColorPrimaryBrush`, `AccentFillColorDefaultBrush`, `SolidBackgroundFillColor*Brush`), so they
update live when the system or app theme changes. The scroll bars, cell editor and sheet tabs
(`SelectorBar`) are stock Fluent controls and theme themselves.

```csharp
sheet.RequestedTheme = ElementTheme.Dark;      // force dark (Light = force light, Default = follow app/system)
rootGrid.RequestedTheme = ElementTheme.Light;  // or set it on any ancestor

// Full control over colors; null goes back to the theme-derived palette.
sheet.CustomPalette = SpreadsheetPalette.Dark with { Accent = Colors.OrangeRed };
```

The sample app has a theme picker (System / Light / Dark) and a "Grid only" checkbox that applies the
choice to the spreadsheet control alone. Window chrome (title bar) follows the system theme, not the
app's `RequestedTheme`; set `AppWindow.TitleBar` colors if you want it to match.

## Keyboard / mouse

Arrows, Shift+arrows, Tab/Shift+Tab, Enter/Shift+Enter, Home/End, Ctrl+Home/End, PageUp/Down,
F2 or typing or double-click to edit, Enter/Tab commit, Esc cancels, Delete clears,
Ctrl+A/C/X/V/Z/Y, mouse wheel (Shift = horizontal), click row/column headers to select.

## v1 limits (by design)

- **Saving rewrites the file.** Only values, formulas and column widths are written. Styles, number
  formats, merged cells, charts, images, defined names, etc. from the original are dropped.
  Fix for v2: keep the original package and patch only the changed sheet XML.
- **Formulas are not calculated.** XLSX formulas are preserved with their cached results; newly typed
  `=...` formulas are stored and Excel recalculates them on open. XLS formulas load as cached values
  (BIFF formula tokens are not decoded yet).
- Dates show as serial numbers (no number-format support yet).
- Shared-formula child cells keep their value but lose the formula.
- Row heights, hidden rows, freeze panes, column resizing by mouse: not implemented.
- XLS: BIFF8 only (Excel 97-2003). BIFF5 and password-protected files throw `NotSupportedException`.
- The Win2D canvas is not yet removed from the visual tree on unload
  (`CanvasControl.RemoveFromVisualTree()`), which Win2D recommends to avoid leaks.

## Status

The source was written without access to a .NET SDK, so it has **not been compiled or run**.
Expect a few compile fixes on first build, particularly in the Win2D drawing calls.
