using System.Text;

namespace OfficeIMO.Html;

internal static partial class RtfHtmlWriter {
    private static void AppendCharacterBorderStyle(StringBuilder builder, RtfCharacterBorder border, RtfDocument document) {
        if (!border.HasAnyValue) {
            return;
        }

        builder.Append("border:");
        if (border.WidthTwips.HasValue) {
            builder.Append(FormatPoints(border.WidthTwips.Value / 20d));
            builder.Append("pt ");
        }

        builder.Append(FormatParagraphBorderStyle(border.Style));
        if (TryGetColor(document, border.ColorIndex, out RtfColor? color)) {
            builder.Append(' ');
            builder.Append(FormatColor(color!));
        }

        builder.Append(';');
    }
}
