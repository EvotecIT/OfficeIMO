namespace OfficeIMO.Excel;

/// <summary>Maps the shared underline and baseline vocabulary to SpreadsheetML <c>u</c> and <c>vertAlign</c> tokens.</summary>
internal static class ExcelTextFormattingTokens {
    /// <summary>Returns whether SpreadsheetML can store the underline style.</summary>
    internal static bool IsSupported(this OfficeTextDecorationStyle value) => value is OfficeTextDecorationStyle.None
        or OfficeTextDecorationStyle.Single or OfficeTextDecorationStyle.Double
        or OfficeTextDecorationStyle.SingleAccounting or OfficeTextDecorationStyle.DoubleAccounting;

    internal static string ToOpenXmlToken(this OfficeTextDecorationStyle value) => value switch {
        OfficeTextDecorationStyle.Single => "single",
        OfficeTextDecorationStyle.Double => "double",
        OfficeTextDecorationStyle.SingleAccounting => "singleAccounting",
        OfficeTextDecorationStyle.DoubleAccounting => "doubleAccounting",
        OfficeTextDecorationStyle.None => "none",
        _ => throw new NotSupportedException($"Excel cells support single, double and accounting underlines, not '{value}'.")
    };

    internal static bool TryParseOpenXmlValue(string? token, out OfficeTextDecorationStyle value) {
        switch (token) {
            case "single": value = OfficeTextDecorationStyle.Single; return true;
            case "double": value = OfficeTextDecorationStyle.Double; return true;
            case "singleAccounting": value = OfficeTextDecorationStyle.SingleAccounting; return true;
            case "doubleAccounting": value = OfficeTextDecorationStyle.DoubleAccounting; return true;
            case "none": value = OfficeTextDecorationStyle.None; return true;
            default: value = default; return false;
        }
    }

    internal static string ToOpenXmlToken(this OfficeTextBaseline value) => value switch {
        OfficeTextBaseline.Normal => "baseline",
        OfficeTextBaseline.Superscript => "superscript",
        OfficeTextBaseline.Subscript => "subscript",
        _ => throw new ArgumentOutOfRangeException(nameof(value), value, "Unsupported text baseline.")
    };

    internal static bool TryParseOpenXmlValue(string? token, out OfficeTextBaseline value) {
        switch (token) {
            case "baseline": value = OfficeTextBaseline.Normal; return true;
            case "superscript": value = OfficeTextBaseline.Superscript; return true;
            case "subscript": value = OfficeTextBaseline.Subscript; return true;
            default: value = default; return false;
        }
    }
}
