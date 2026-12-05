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
(two sheets, formulas with cached values, a boolean and an error cell). The toolbar is a Fluent
`CommandBar` with icons, and the window uses a Mica backdrop.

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

The sample app's **View** menu has the theme choice (system / light / dark), "Apply theme to grid only",
and a comfortable row height option. Window chrome (title bar) follows the system theme, not the
app's `RequestedTheme`; set `AppWindow.TitleBar` colors if you want it to match.

## Fluent design guidelines

How the control maps to the [Windows app design guidelines](https://learn.microsoft.com/en-us/windows/apps/design/guidelines-overview):

| Guideline | What the control does |
|---|---|
| **Color** | Reads theme brushes instead of hard-coded colors; accent only for selection and the editor border; neutral solid surfaces (no pure white/black). |
| **High contrast** | Detects contrast themes (`ThemeSettings.HighContrast`) and switches to the system pairs: window/window text for content, highlight/highlight text for selection, with opaque fills and solid borders instead of translucent tints. |
| **Typography** | Segoe UI Variable Text, 14 epx Body for cells and headers, semibold for selected headers (no bold or italic), clipped (not ellipsized) text in well-defined cells, left-aligned text and right-aligned numbers. |
| **Text scaling** | Custom-drawn text, row height, header sizes and column widths follow the system **Text size** setting (1.0 to 2.25) and update live. |
| **Geometry** | The frame uses the theme's `ControlCornerRadius` (4 epx), overridable through the control's `CornerRadius`. Cells and the selection stay square because touching shapes aren't rounded; the in-cell editor has square corners for the same reason. Context menu and sheet tabs are stock Fluent controls. |
| **Keyboard and focus** | One tab stop for the whole grid, arrow-key navigation inside it, and a Fluent double focus ring (2 epx + 1 epx) on the active cell, shown only after keyboard input. Tab moves between cells, so **Ctrl+Tab / Ctrl+Shift+Tab** leaves the grid. |
| **Commanding** | Context menu with icons and shortcut hints: right-click, touch long-press, Menu key or Shift+F10. Every pointer action has a keyboard equivalent. |
| **Accessibility** | A UI Automation peer exposes the control as a "spreadsheet" with a Value pattern for the active cell, and raises name, value and focus events so Narrator reads each cell as you move. The cell editor and sheet tabs are real controls with names. |
| **Input** | Touch drags pan the grid (tap selects, double-tap edits, long-press opens the menu). `Density = Standard` gives 32 epx rows for touch or pen. |
| **Motion** | None added: Fluent says to avoid custom animation, and scrolling and selection should track the input directly. |
| **Writing** | Sentence case for all UI text ("Clear contents", "Select all"). |

Not done yet: per-cell UI Automation (Grid/Table patterns, so a screen reader could list rows and
columns), right-to-left layout, hover states on headers, and column resizing.

## Keyboard / mouse

Arrows, Shift+arrows, Tab/Shift+Tab (next/previous cell), Ctrl+Tab (leave the grid), Enter/Shift+Enter,
Home/End, Ctrl+Home/End, PageUp/Down, F2 or typing or double-click to edit, Enter/Tab commit, Esc
cancels, Delete clears, Ctrl+A/C/X/V/Z/Y, Menu key or Shift+F10 for the context menu, mouse wheel
(Shift = horizontal), touch drag to pan, click row/column headers to select.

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
