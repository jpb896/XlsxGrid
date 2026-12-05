namespace XlsxGrid.WinUI;

/// <summary>Row density, following Fluent's compact and standard control sizes.</summary>
public enum SpreadsheetDensity
{
    /// <summary>24 epx rows: the default for dense, pointer-driven spreadsheets.</summary>
    Compact,

    /// <summary>32 epx rows: easier to hit with touch or a pen.</summary>
    Standard,
}
