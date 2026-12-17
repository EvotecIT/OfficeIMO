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
                if (style.StrikethroughStyle != null) run.StrikethroughStyle = ToPowerPointStrike(style.StrikethroughStyle.Value);
                if (style.Baseline != null) ApplyBaseline(run, style.Baseline.Value);
                if (style.TextCase is { } textCase && textCase != OfficeTextCase.None) run.TransformTextCase(textCase, CultureInfo.InvariantCulture);
                if (style.SmallCaps != null) run.Capitalization = style.SmallCaps.Value ? OfficeCapitalization.SmallCaps : OfficeCapitalization.None;
                if (OfficeColor.TryParse(style.HighlightColor, out var highlight)) run.BackgroundColor = highlight;
            }
        }

        if (OfficeColor.TryParse(style.FillColor, out var fillColor)) textBox.FillColor = fillColor;

        if (OfficeColor.TryParse(style.BorderColor, out var borderColor)) {
            textBox.StrokeColor = borderColor;
            textBox.StrokeWidth = global::OfficeIMO.OfficeLength.Points(0.75);
        }

        textBox.TextAutoFit(
            PowerPointTextAutoFit.Normal,
            new PowerPointTextAutoFitOptions(fontScalePercent: 82, lineSpaceReductionPercent: 18));
    }

    private static OfficeTextDecorationStyle ToPowerPointUnderline(OfficeTextDecorationStyle style) => style switch {
        OfficeTextDecorationStyle.None => OfficeTextDecorationStyle.None,
        OfficeTextDecorationStyle.Single => OfficeTextDecorationStyle.Single,
        OfficeTextDecorationStyle.Double => OfficeTextDecorationStyle.Double,
        OfficeTextDecorationStyle.Dotted => OfficeTextDecorationStyle.Dotted,
        OfficeTextDecorationStyle.Dashed => OfficeTextDecorationStyle.Dashed,
        OfficeTextDecorationStyle.Wavy => OfficeTextDecorationStyle.Wavy,
        OfficeTextDecorationStyle.Words => OfficeTextDecorationStyle.Words,
        OfficeTextDecorationStyle.Thick => OfficeTextDecorationStyle.Thick,
        OfficeTextDecorationStyle.DottedHeavy => OfficeTextDecorationStyle.DottedHeavy,
        OfficeTextDecorationStyle.DashedHeavy => OfficeTextDecorationStyle.DashedHeavy,
        OfficeTextDecorationStyle.DashedLong => OfficeTextDecorationStyle.DashedLong,
        OfficeTextDecorationStyle.DashedLongHeavy => OfficeTextDecorationStyle.DashedLongHeavy,
        OfficeTextDecorationStyle.DotDash => OfficeTextDecorationStyle.DotDash,
        OfficeTextDecorationStyle.DotDashHeavy => OfficeTextDecorationStyle.DotDashHeavy,
        OfficeTextDecorationStyle.DotDotDash => OfficeTextDecorationStyle.DotDotDash,
        OfficeTextDecorationStyle.DotDotDashHeavy => OfficeTextDecorationStyle.DotDotDashHeavy,
        OfficeTextDecorationStyle.WavyHeavy => OfficeTextDecorationStyle.WavyHeavy,
        OfficeTextDecorationStyle.WavyDouble => OfficeTextDecorationStyle.WavyDouble,
        _ => throw new ArgumentOutOfRangeException(nameof(style))
    };

    private static OfficeTextDecorationStyle ToPowerPointStrike(OfficeTextDecorationStyle style) => style switch {
        OfficeTextDecorationStyle.None => OfficeTextDecorationStyle.None,
        OfficeTextDecorationStyle.Double => OfficeTextDecorationStyle.Double,
        _ => OfficeTextDecorationStyle.Single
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
            panel.StrokeColor = OfficeColor.Parse(borderColor!);
            panel.StrokeWidth = global::OfficeIMO.OfficeLength.Points(0.75);
        }
    }
}
