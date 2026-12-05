using Windows.UI;

namespace XlsxGrid.WinUI;

/// <summary>
/// Colors used to draw the grid. By default <see cref="SpreadsheetView"/> derives these from the active
/// Fluent theme (and from the system colors in a high contrast theme); assign
/// <see cref="SpreadsheetView.CustomPalette"/> to override them.
/// </summary>
/// <param name="Paper">Cell background.</param>
/// <param name="Grid">Grid lines (usually translucent).</param>
/// <param name="Header">Row/column header background.</param>
/// <param name="HeaderText">Header labels.</param>
/// <param name="HeaderSelected">Header highlight for selected rows/columns.</param>
/// <param name="Text">Cell text.</param>
/// <param name="Accent">Selection border and editor border.</param>
/// <param name="SelectionFill">Tint (or, with <paramref name="OpaqueSelection"/>, fill) of selected cells.</param>
/// <param name="SelectedText">Text color on selected cells and headers. Null uses <paramref name="Text"/>.</param>
/// <param name="OpaqueSelection">True when the selection fill is opaque (high contrast): selected text switches to
/// <paramref name="SelectedText"/>, as the system highlight/highlight-text pair requires.</param>
/// <param name="FocusOuter">Outer (2px) keyboard focus ring. Null uses a theme default.</param>
/// <param name="FocusInner">Inner (1px) keyboard focus ring. Null uses a theme default.</param>
/// <param name="FrameBorder">Border of the rounded control frame. Null uses a theme default.</param>
public sealed record SpreadsheetPalette(
    Color Paper,
    Color Grid,
    Color Header,
    Color HeaderText,
    Color HeaderSelected,
    Color Text,
    Color Accent,
    Color SelectionFill,
    Color? SelectedText = null,
    bool OpaqueSelection = false,
    Color? FocusOuter = null,
    Color? FocusInner = null,
    Color? FrameBorder = null)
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
        SelectionFill: Color.FromArgb(40, 0, 95, 184),
        FocusOuter: Color.FromArgb(0xE4, 0, 0, 0),
        FocusInner: Color.FromArgb(0xB3, 255, 255, 255),
        FrameBorder: Color.FromArgb(0x0F, 0, 0, 0));

    /// <summary>Fallback palette for the dark theme (used if theme tokens can't be resolved).</summary>
    public static SpreadsheetPalette Dark { get; } = new(
        Paper: Color.FromArgb(255, 40, 40, 40),
        Grid: Color.FromArgb(36, 255, 255, 255),
        Header: Color.FromArgb(255, 28, 28, 28),
        HeaderText: Color.FromArgb(255, 200, 200, 200),
        HeaderSelected: Color.FromArgb(70, 96, 205, 255),
        Text: Color.FromArgb(255, 255, 255, 255),
        Accent: Color.FromArgb(255, 96, 205, 255),
        SelectionFill: Color.FromArgb(40, 96, 205, 255),
        FocusOuter: Color.FromArgb(255, 255, 255, 255),
        FocusInner: Color.FromArgb(0xB3, 0, 0, 0),
        FrameBorder: Color.FromArgb(0x19, 255, 255, 255));
}
