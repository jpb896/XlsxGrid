using System.Globalization;

namespace XlsxGrid;

public enum CellType { Empty, Number, Text, Boolean, Error }

/// <summary>An immutable typed cell value. default(CellValue) is Empty.</summary>
public readonly struct CellValue : IEquatable<CellValue>
{
    private CellValue(CellType type, double number, string? text)
    {
        Type = type;
        Number = number;
        Text = text;
    }

    public CellType Type { get; }

    /// <summary>Numeric value (Number) or 0/1 (Boolean).</summary>
    public double Number { get; }

    /// <summary>String value (Text) or error code such as "#DIV/0!" (Error).</summary>
    public string? Text { get; }

    public bool IsEmpty => Type == CellType.Empty;
    public bool Boolean => Number != 0;

    public static CellValue Empty => default;
    public static CellValue FromNumber(double value) => new(CellType.Number, value, null);
    public static CellValue FromText(string value) => new(CellType.Text, 0, value);
    public static CellValue FromBoolean(bool value) => new(CellType.Boolean, value ? 1 : 0, null);
    public static CellValue FromError(string code) => new(CellType.Error, 0, code);

    /// <summary>Text shown in the grid (General-style, ~10 significant digits).</summary>
    public string ToDisplayString() => Type switch
    {
        CellType.Number => Number.ToString("G10", CultureInfo.InvariantCulture),
        CellType.Text => Text ?? "",
        CellType.Boolean => Boolean ? "TRUE" : "FALSE",
        CellType.Error => Text ?? "#VALUE!",
        _ => "",
    };

    /// <summary>Text used for the in-cell editor and clipboard (15 significant digits).</summary>
    public string ToEditString() => Type == CellType.Number
        ? Number.ToString("G15", CultureInfo.InvariantCulture)
        : ToDisplayString();

    /// <summary>Interprets user-typed text: number, TRUE/FALSE, otherwise text. Empty input gives Empty.</summary>
    public static CellValue Parse(string? input)
    {
        if (string.IsNullOrEmpty(input)) return Empty;

        if (input.Equals("TRUE", StringComparison.OrdinalIgnoreCase)) return FromBoolean(true);
        if (input.Equals("FALSE", StringComparison.OrdinalIgnoreCase)) return FromBoolean(false);

        const NumberStyles styles = NumberStyles.Float | NumberStyles.AllowThousands;
        if (double.TryParse(input, styles, CultureInfo.CurrentCulture, out var d) && double.IsFinite(d))
            return FromNumber(d);
        if (double.TryParse(input, styles, CultureInfo.InvariantCulture, out d) && double.IsFinite(d))
            return FromNumber(d);

        return FromText(input);
    }

    public bool Equals(CellValue other) =>
        Type == other.Type && Number.Equals(other.Number) && string.Equals(Text, other.Text, StringComparison.Ordinal);

    public override bool Equals(object? obj) => obj is CellValue other && Equals(other);
    public override int GetHashCode() => HashCode.Combine(Type, Number, Text);
    public static bool operator ==(CellValue a, CellValue b) => a.Equals(b);
    public static bool operator !=(CellValue a, CellValue b) => !a.Equals(b);
    public override string ToString() => ToDisplayString();
}

/// <summary>
/// An immutable cell. <see cref="Formula"/> is the formula text without the leading '='.
/// When Formula is set, Value holds the cached result (Empty if never calculated).
/// </summary>
public sealed record Cell(CellValue Value, string? Formula = null);
