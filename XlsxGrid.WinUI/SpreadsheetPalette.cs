using Windows.UI;

namespace XlsxGrid.WinUI;

/// <summary>
/// Colors used to draw the grid. By default <see cref="SpreadsheetView"/> derives these from the active
/// Fluent theme; assign <see cref="SpreadsheetView.CustomPalette"/> to override them.
/// </summary>
public sealed record SpreadsheetPalette(
    Color Paper,          // cell background
    Color Grid,           // grid lines (usually translucent)
    Color Header,         // row/column header background
    Color HeaderText,     // header labels
    Color HeaderSelected, // header highlight for selected rows/columns (usually translucent)
    Color Text,           // cell text
    Color Accent,         // selection border, editor border
    Color SelectionFill)  // selection tint (usually translucent)
{
    /// <summary>Fallback palette for the light theme (used if theme tokens can't be resolved).</summary>
    public static SpreadsheetPalette Light { get; } = new(
        Paper: Color.FromArgb(255, 249, 249, 249),
        Grid: Color.FromArgb(36, 0, 0, 0),
        Header: Color.FromArgb(255, 238, 238, 238),
        HeaderText: Color.FromArgb(255, 96, 96, 96),
        HeaderSelected: Color.FromArgb(70, 0, 95, 184),
        Text: Color.FromArgb(255, 26, 26, 26),
        Accent: Color.FromArgb(255, 0, 95, 184),
        SelectionFill: Color.FromArgb(40, 0, 95, 184));

    /// <summary>Fallback palette for the dark theme (used if theme tokens can't be resolved).</summary>
    public static SpreadsheetPalette Dark { get; } = new(
        Paper: Color.FromArgb(255, 40, 40, 40),
        Grid: Color.FromArgb(36, 255, 255, 255),
        Header: Color.FromArgb(255, 28, 28, 28),
        HeaderText: Color.FromArgb(255, 200, 200, 200),
        HeaderSelected: Color.FromArgb(70, 96, 205, 255),
        Text: Color.FromArgb(255, 255, 255, 255),
        Accent: Color.FromArgb(255, 96, 205, 255),
        SelectionFill: Color.FromArgb(40, 96, 205, 255));
}
