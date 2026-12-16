namespace OfficeIMO.Html;

internal static partial class HtmlStyleDeclarationParser {
    private static void ApplyTextDecoration(HtmlStyleDeclaration declaration, string value) {
        string normalized = " " + value.Replace('-', ' ') + " ";
        if (ContainsWord(normalized, "none")) {
            declaration.Underline = false;
            declaration.UnderlineStyle = OfficeTextDecorationStyle.None;
            declaration.UnderlineColor = null;
            declaration.Strikethrough = false;
            declaration.DoubleStrikethrough = false;
            return;
        }

        if (ContainsWord(normalized, "underline")) {
            declaration.Underline = true;
        }

        if (ContainsWord(normalized, "line through")) {
            declaration.Strikethrough = true;
        }

        foreach (string part in SplitTextDecorationParts(value)) {
            OfficeTextDecorationStyle? style = ParseTextDecorationStyle(part);
            if (style.HasValue) {
                declaration.UnderlineStyle = style;
                if (style.Value == OfficeTextDecorationStyle.Double) {
                    declaration.DoubleStrikethrough = true;
                }

                continue;
            }

            RtfColor? color = ParseColor(part);
            if (color != null) {
                declaration.UnderlineColor = color;
            }
        }
    }

    private static bool? ParseRtfStrikeStyle(string value) {
        switch (value) {
            case "single":
                return false;
            case "double":
                return true;
            case "none":
                return false;
            default:
                return null;
        }
    }

    private static void ApplyTextDecorationStyle(HtmlStyleDeclaration declaration, string value) {
        OfficeTextDecorationStyle? style = ParseTextDecorationStyle(value);
        if (!style.HasValue) {
            return;
        }

        declaration.UnderlineStyle = style;
        if (style.Value == OfficeTextDecorationStyle.Double) {
            declaration.DoubleStrikethrough = true;
        }
    }

    private static OfficeTextDecorationStyle? ParseTextDecorationStyle(string value) {
        switch (value) {
            case "solid":
                return OfficeTextDecorationStyle.Single;
            case "double":
                return OfficeTextDecorationStyle.Double;
            case "dotted":
                return OfficeTextDecorationStyle.Dotted;
            case "dashed":
                return OfficeTextDecorationStyle.Dashed;
            case "wavy":
                return OfficeTextDecorationStyle.Wavy;
            default:
                return null;
        }
    }

    private static OfficeTextDecorationStyle? ParseRtfUnderlineStyle(string value) {
        switch (value) {
            case "none":
                return OfficeTextDecorationStyle.None;
            case "single":
                return OfficeTextDecorationStyle.Single;
            case "words":
                return OfficeTextDecorationStyle.Words;
            case "double":
                return OfficeTextDecorationStyle.Double;
            case "dotted":
                return OfficeTextDecorationStyle.Dotted;
            case "dash":
                return OfficeTextDecorationStyle.Dashed;
            case "dash-dot":
                return OfficeTextDecorationStyle.DotDash;
            case "dash-dot-dot":
                return OfficeTextDecorationStyle.DotDotDash;
            case "thick":
                return OfficeTextDecorationStyle.Thick;
            case "thick-dotted":
                return OfficeTextDecorationStyle.DottedHeavy;
            case "thick-dash":
                return OfficeTextDecorationStyle.DashedHeavy;
            case "thick-dash-dot":
                return OfficeTextDecorationStyle.DotDashHeavy;
            case "thick-dash-dot-dot":
                return OfficeTextDecorationStyle.DotDotDashHeavy;
            case "wave":
                return OfficeTextDecorationStyle.Wavy;
            case "heavy-wave":
                return OfficeTextDecorationStyle.WavyHeavy;
            case "double-wave":
                return OfficeTextDecorationStyle.WavyDouble;
            case "long-dash":
                return OfficeTextDecorationStyle.DashedLong;
            case "thick-long-dash":
                return OfficeTextDecorationStyle.DashedLongHeavy;
            default:
                return null;
        }
    }

    private static string[] SplitTextDecorationParts(string value) =>
        value.Split(new[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
}
