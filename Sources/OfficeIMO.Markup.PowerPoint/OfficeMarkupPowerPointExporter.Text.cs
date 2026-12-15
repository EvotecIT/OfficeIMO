using System.Diagnostics;
using OfficeIMO.PowerPoint;

namespace OfficeIMO.Markup.PowerPoint;

internal sealed partial class OfficeMarkupPowerPointExporter {
    private static bool IsMermaid(string language) =>
        string.Equals(language, "mermaid", StringComparison.OrdinalIgnoreCase);

    private static void ApplyTextStyle(PowerPointTextBox textBox, OfficeMarkupResolvedStyle? style) {
        textBox.TextMargins(global::OfficeIMO.OfficeLength.Inches(0.08), global::OfficeIMO.OfficeLength.Inches(0.04), global::OfficeIMO.OfficeLength.Inches(0.08), global::OfficeIMO.OfficeLength.Inches(0.04));

        if (style == null) {
            return;
        }

        if (!string.IsNullOrWhiteSpace(style.FontFamily)) {
            textBox.FontFamily = style.FontFamily;
        }

        if (style.FontSize != null) {
            textBox.FontSize = global::OfficeIMO.OfficeLength.Points(style.FontSize.Value);
        }

        if (style.Bold != null) {
            textBox.Bold = style.Bold.Value;
        }

        if (style.Italic != null) {
            textBox.Italic = style.Italic.Value;
        }

        if (OfficeColor.TryParse(style.TextColor, out var textColor)) textBox.Color = textColor;

        foreach (PowerPointParagraph paragraph in textBox.Paragraphs) {
            foreach (PowerPointTextRun run in paragraph.Runs) {
                if (style.UnderlineStyle != null) run.UnderlineStyle = ToPowerPointUnderline(style.UnderlineStyle.Value);
                if (style.StrikethroughStyle != null) run.StrikeStyle = ToPowerPointStrike(style.StrikethroughStyle.Value);
                if (style.Baseline != null) ApplyBaseline(run, style.Baseline.Value);
                if (style.TextCase is { } textCase && textCase != OfficeTextCase.None) run.TransformTextCase(textCase, CultureInfo.InvariantCulture);
                if (style.SmallCaps != null) run.Capitalization = style.SmallCaps.Value ? PowerPointCapitalization.SmallCaps : PowerPointCapitalization.None;
                if (OfficeColor.TryParse(style.HighlightColor, out var highlight)) run.BackgroundColor = highlight;
            }
        }

        if (OfficeColor.TryParse(style.FillColor, out var fillColor)) textBox.FillColor = fillColor;

        if (OfficeColor.TryParse(style.BorderColor, out var borderColor)) {
            textBox.OutlineColor = borderColor;
            textBox.OutlineWidth = global::OfficeIMO.OfficeLength.Points(0.75);
        }

        textBox.TextAutoFit(
            PowerPointTextAutoFit.Normal,
            new PowerPointTextAutoFitOptions(fontScalePercent: 82, lineSpaceReductionPercent: 18));
    }

    private static PowerPointUnderlineStyle ToPowerPointUnderline(OfficeTextDecorationStyle style) => style switch {
        OfficeTextDecorationStyle.None => PowerPointUnderlineStyle.None,
        OfficeTextDecorationStyle.Single => PowerPointUnderlineStyle.Single,
        OfficeTextDecorationStyle.Double => PowerPointUnderlineStyle.Double,
        OfficeTextDecorationStyle.Dotted => PowerPointUnderlineStyle.Dotted,
        OfficeTextDecorationStyle.Dashed => PowerPointUnderlineStyle.Dash,
        OfficeTextDecorationStyle.Wavy => PowerPointUnderlineStyle.Wavy,
        OfficeTextDecorationStyle.Words => PowerPointUnderlineStyle.Words,
        OfficeTextDecorationStyle.Thick => PowerPointUnderlineStyle.Heavy,
        OfficeTextDecorationStyle.DottedHeavy => PowerPointUnderlineStyle.HeavyDotted,
        OfficeTextDecorationStyle.DashedHeavy => PowerPointUnderlineStyle.DashHeavy,
        OfficeTextDecorationStyle.DashedLong => PowerPointUnderlineStyle.DashLong,
        OfficeTextDecorationStyle.DashedLongHeavy => PowerPointUnderlineStyle.DashLongHeavy,
        OfficeTextDecorationStyle.DotDash => PowerPointUnderlineStyle.DotDash,
        OfficeTextDecorationStyle.DotDashHeavy => PowerPointUnderlineStyle.DotDashHeavy,
        OfficeTextDecorationStyle.DotDotDash => PowerPointUnderlineStyle.DotDotDash,
        OfficeTextDecorationStyle.DotDotDashHeavy => PowerPointUnderlineStyle.DotDotDashHeavy,
        OfficeTextDecorationStyle.WavyHeavy => PowerPointUnderlineStyle.WavyHeavy,
        OfficeTextDecorationStyle.WavyDouble => PowerPointUnderlineStyle.WavyDouble,
        _ => throw new ArgumentOutOfRangeException(nameof(style))
    };

    private static PowerPointStrikeStyle ToPowerPointStrike(OfficeTextDecorationStyle style) => style switch {
        OfficeTextDecorationStyle.None => PowerPointStrikeStyle.None,
        OfficeTextDecorationStyle.Double => PowerPointStrikeStyle.Double,
        _ => PowerPointStrikeStyle.Single
    };

    private static void ApplyBaseline(PowerPointTextRun run, OfficeTextBaseline baseline) {
        switch (baseline) {
            case OfficeTextBaseline.Normal:
                run.Baseline();
                break;
            case OfficeTextBaseline.Superscript:
                run.Superscript();
                break;
            case OfficeTextBaseline.Subscript:
                run.Subscript();
                break;
            default:
                throw new ArgumentOutOfRangeException(nameof(baseline));
        }
    }

    private static void AddPanel(PowerPointSlide slide, LayoutCursor box, OfficeMarkupResolvedStyle? style, string name) {
        var fillColor = ToPowerPointColor(style?.FillColor);
        var borderColor = ToPowerPointColor(style?.BorderColor);
        if (string.IsNullOrWhiteSpace(fillColor) && string.IsNullOrWhiteSpace(borderColor)) {
            return;
        }

        var panel = slide.AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Inches(box.Left), OfficeIMO.OfficeLength.Inches(box.Top), OfficeIMO.OfficeLength.Inches(box.Width), OfficeIMO.OfficeLength.Inches(box.Height), name);
        if (!string.IsNullOrWhiteSpace(fillColor)) {
            panel.FillColor = OfficeColor.Parse(fillColor!);
        }

        if (!string.IsNullOrWhiteSpace(borderColor)) {
            panel.OutlineColor = OfficeColor.Parse(borderColor!);
            panel.OutlineWidth = global::OfficeIMO.OfficeLength.Points(0.75);
        }
    }
}
