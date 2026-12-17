using System.Text;

namespace OfficeIMO.Html;

internal static partial class RtfHtmlWriter {
    private static bool HasRichUnderline(RtfRun run) =>
        run.Underline &&
        (run.UnderlineStyle != OfficeTextDecorationStyle.Single || run.UnderlineColorIndex.HasValue);

    private static bool HasRichStrike(RtfRun run) => run.StrikethroughStyle == OfficeTextDecorationStyle.Double;

    private static void AppendTextDecorationStyle(StringBuilder builder, RtfRun run, RtfDocument document) {
        bool richUnderline = HasRichUnderline(run);
        bool richStrike = HasRichStrike(run);
        if (!richUnderline && !richStrike) {
            return;
        }

        builder.Append("text-decoration-line:");
        if (richUnderline) {
            builder.Append("underline");
        }

        if (richStrike) {
            if (richUnderline) {
                builder.Append(' ');
            }

            builder.Append("line-through");
        }

        builder.Append(';');
        builder.Append("text-decoration-style:");
        builder.Append(richUnderline ? FormatCssUnderlineStyle(run.UnderlineStyle) : "double");
        builder.Append(';');

        if (richUnderline) {
            builder.Append("--officeimo-rtf-underline-style:");
            builder.Append(FormatRtfUnderlineStyle(run.UnderlineStyle));
            builder.Append(';');
        }

        if (richStrike) {
            builder.Append("--officeimo-rtf-strike-style:double;");
        }

        if (TryGetColor(document, run.UnderlineColorIndex, out RtfColor? color)) {
            builder.Append("text-decoration-color:");
            builder.Append(FormatColor(color!));
            builder.Append(';');
        }
    }

    private static string FormatCssUnderlineStyle(OfficeTextDecorationStyle style) {
        switch (style) {
            case OfficeTextDecorationStyle.Double:
                return "double";
            case OfficeTextDecorationStyle.Dotted:
            case OfficeTextDecorationStyle.DottedHeavy:
                return "dotted";
            case OfficeTextDecorationStyle.Dashed:
            case OfficeTextDecorationStyle.DotDash:
            case OfficeTextDecorationStyle.DotDotDash:
            case OfficeTextDecorationStyle.DashedHeavy:
            case OfficeTextDecorationStyle.DotDashHeavy:
            case OfficeTextDecorationStyle.DotDotDashHeavy:
            case OfficeTextDecorationStyle.DashedLong:
            case OfficeTextDecorationStyle.DashedLongHeavy:
                return "dashed";
            case OfficeTextDecorationStyle.Wavy:
            case OfficeTextDecorationStyle.WavyHeavy:
            case OfficeTextDecorationStyle.WavyDouble:
                return "wavy";
            default:
                return "solid";
        }
    }

    private static string FormatRtfUnderlineStyle(OfficeTextDecorationStyle style) {
        switch (style) {
            case OfficeTextDecorationStyle.None:
                return "none";
            case OfficeTextDecorationStyle.Words:
                return "words";
            case OfficeTextDecorationStyle.Double:
                return "double";
            case OfficeTextDecorationStyle.Dotted:
                return "dotted";
            case OfficeTextDecorationStyle.Dashed:
                return "dash";
            case OfficeTextDecorationStyle.DotDash:
                return "dash-dot";
            case OfficeTextDecorationStyle.DotDotDash:
                return "dash-dot-dot";
            case OfficeTextDecorationStyle.Thick:
                return "thick";
            case OfficeTextDecorationStyle.DottedHeavy:
                return "thick-dotted";
            case OfficeTextDecorationStyle.DashedHeavy:
                return "thick-dash";
            case OfficeTextDecorationStyle.DotDashHeavy:
                return "thick-dash-dot";
            case OfficeTextDecorationStyle.DotDotDashHeavy:
                return "thick-dash-dot-dot";
            case OfficeTextDecorationStyle.Wavy:
                return "wave";
            case OfficeTextDecorationStyle.WavyHeavy:
                return "heavy-wave";
            case OfficeTextDecorationStyle.WavyDouble:
                return "double-wave";
            case OfficeTextDecorationStyle.DashedLong:
                return "long-dash";
            case OfficeTextDecorationStyle.DashedLongHeavy:
                return "thick-long-dash";
            default:
                return "single";
        }
    }
}
