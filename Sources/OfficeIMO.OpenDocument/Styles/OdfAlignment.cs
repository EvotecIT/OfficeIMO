namespace OfficeIMO.OpenDocument;

internal static class OdfAlignment {
    internal static OfficeAlignment? ParseAlignment(string? value) {
        switch (value?.ToLowerInvariant()) {
            case "start": return OfficeAlignment.Start;
            case "left": return OfficeAlignment.Left;
            case "center": return OfficeAlignment.Center;
            case "right": return OfficeAlignment.Right;
            case "end": return OfficeAlignment.End;
            case "justify": return OfficeAlignment.Justify;
            default: return null;
        }
    }
    internal static string? FormatAlignment(OfficeAlignment? value) {
        switch (value) {
            case OfficeAlignment.Start: return "start";
            case OfficeAlignment.Left: return "left";
            case OfficeAlignment.Center: return "center";
            case OfficeAlignment.Right: return "right";
            case OfficeAlignment.End: return "end";
            case OfficeAlignment.Justify: return "justify";
            case null: return null;
            default: throw new ArgumentOutOfRangeException(nameof(value), value, "Unsupported OpenDocument paragraph alignment.");
        }
    }

    internal static OfficeTextVerticalAlignment? ParseVertical(string? token) => token?.ToLowerInvariant() switch {
        "top" => OfficeTextVerticalAlignment.Top,
        "middle" => OfficeTextVerticalAlignment.Center,
        "bottom" => OfficeTextVerticalAlignment.Bottom,
        _ => null
    };

    internal static string? FormatVertical(OfficeTextVerticalAlignment? value) => value switch {
        OfficeTextVerticalAlignment.Top => "top",
        OfficeTextVerticalAlignment.Center => "middle",
        OfficeTextVerticalAlignment.Bottom => "bottom",
        null => null,
        _ => throw new ArgumentOutOfRangeException(nameof(value))
    };
}
