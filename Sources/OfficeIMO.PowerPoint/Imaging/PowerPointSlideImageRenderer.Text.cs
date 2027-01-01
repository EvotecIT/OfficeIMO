using System.Globalization;
using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint;

internal static partial class PowerPointSlideImageRenderer {
    private static void AddTextBox(OfficeDrawing drawing, PowerPointTextBox textBox, List<OfficeDiagnostic> diagnostics, PowerPointShapeBoundsMapping mapping, OfficeXmlNode colorScheme,
        PowerPointEmbeddedImageReadBudget imageBudget, CancellationToken cancellationToken) {
        string text = ResolvePowerPointDisplayText(textBox);
        if (string.IsNullOrEmpty(text) && !HasVisibleFrame(textBox)) {
            return;
        }

        if (!TryGetBounds(textBox, drawing, diagnostics, mapping, out double left, out double top, out double width, out double height)) {
            return;
        }

        PowerPointShapePaintContext context = CreatePaintContext(left, top, diagnostics, mapping, imageBudget, cancellationToken);
        OfficeDrawing? textDrawing = null;
        if (!string.IsNullOrEmpty(text)) {
            Func<string?, double, string?, OfficeFontStyle, double> measure = OfficeDrawingTextLayout.CreateMetrics(drawing).MeasureText;
            textDrawing = CreateFittedTextBoxDrawing(textBox, width, height, diagnostics, colorScheme, measure, null, cancellationToken, context.ScaleX, context.ScaleY, context, drawing.Fonts, (_, effects) => {
                effects.TextShapingProvider = drawing.TextShapingProvider;
                effects.TextShapingLanguage = drawing.TextShapingLanguage;
                return true;
            });
        }
        // A shape that grows with its text is drawn around all of it, and the side its text is anchored to stays in place.
        if (textDrawing != null && textDrawing.Width > width) width = textDrawing.Width;
        if (textDrawing != null && textDrawing.Height > height) {
            (double x, double y) = textBox.PlaceFittingHeight(textDrawing.Height - height);
            left += x;
            top += y;
            height = textDrawing.Height;
        }
        if (CreateShapeDrawing(textBox, width, height, context, out string? reason, text: textDrawing) is { } frame) drawing.AddDrawingForClippedRendering(frame, left, top, null);
        else AddUnsupportedShapeDiagnostic(diagnostics, textBox, "Skipped the outline of a PowerPoint text shape because " + reason + ".");
        if (textDrawing != null) drawing.AddDrawingForClippedRendering(textDrawing, left, top, null);
    }

    private static bool HasVisibleFrame(PowerPointShape source) =>
        source.FillForExport(out _, out _, out _) is { IsNone: false } fill && !fill.Is(D, "noFill")
        || source.OutlinePaintForExport(out _) is { IsNone: false } line && line.Child(D, "noFill").IsNone;

    private static OfficeFontInfo CreateFont(PowerPointTextBox textBox, PowerPointShapeBoundsMapping mapping, string? defaultFontFamily) {
        PowerPointTextRun? firstRun = textBox.Paragraphs
            .SelectMany(paragraph => paragraph.ShownInlineNodes)
            .FirstOrDefault(node => node.Run != null && !string.IsNullOrEmpty(node.Text))?.Run;
        OfficeFontStyle style = OfficeFontStyle.Regular;
        if (firstRun?.Bold == true || textBox.Bold) {
            style |= OfficeFontStyle.Bold;
        }

        if (firstRun?.Italic == true || textBox.Italic) {
            style |= OfficeFontStyle.Italic;
        }

        return new OfficeFontInfo(
            firstRun?.FontFamily ?? textBox.FontFamily ?? ResolveTextBoxFallbackFont(textBox, defaultFontFamily),
            mapping.MapFontSize(firstRun?.FontSize?.ToPoints() ?? textBox.FontSize?.ToPoints() ?? 18),
            style);
    }

    private static List<OfficeRichTextRun> CreateRichTextRuns(PowerPointTextBox textBox, OfficeXmlNode colorScheme, PowerPointShapeBoundsMapping mapping, string? defaultFontFamily) {
        IReadOnlyList<PowerPointParagraph> paragraphs = textBox.Paragraphs;
        var richRuns = new List<OfficeRichTextRun>();
        var numberingState = new PowerPointParagraphNumberingState();
        for (int paragraphIndex = 0; paragraphIndex < paragraphs.Count; paragraphIndex++) {
            PowerPointParagraph paragraph = paragraphs[paragraphIndex];
            IReadOnlyList<PowerPointParagraphInline> inlineNodes = paragraph.ShownInlineNodes;
            PowerPointTextRun? firstRun = inlineNodes.FirstOrDefault(node => node.Run != null)?.Run;
            string? marker = numberingState.CreateMarker(paragraph);
            bool paragraphHasVisibleText = !string.IsNullOrEmpty(marker) || inlineNodes.Any(node => !string.IsNullOrEmpty(node.Text));
            if (!paragraphHasVisibleText) {
                continue;
            }

            if (richRuns.Count > 0) {
                richRuns.Add(CreateRichTextRun(Environment.NewLine, firstRun, textBox, paragraph, colorScheme, mapping, defaultFontFamily: defaultFontFamily));
            }

            if (!string.IsNullOrEmpty(marker)) {
                richRuns.Add(CreateRichTextRun(marker!, firstRun, textBox, paragraph, colorScheme, mapping, markerRun: true, defaultFontFamily: defaultFontFamily));
            }

            for (int inlineIndex = 0; inlineIndex < inlineNodes.Count; inlineIndex++) {
                PowerPointParagraphInline inline = inlineNodes[inlineIndex];
                string runText = inline.Text;
                if (string.IsNullOrEmpty(runText)) {
                    continue;
                }

                richRuns.AddRange(CreateEffectiveTextRuns(runText, inline.Run, textBox, paragraph, colorScheme, mapping, defaultFontFamily, equation: inline.IsEquation));
            }
        }

        return richRuns;
    }

    private static OfficeTextVerticalAlignment MapTextVerticalAlignment(OfficeTextVerticalAlignment? alignment) {
        if (alignment == OfficeTextVerticalAlignment.Center) {
            return OfficeTextVerticalAlignment.Center;
        }

        if (alignment == OfficeTextVerticalAlignment.Bottom) {
            return OfficeTextVerticalAlignment.Bottom;
        }

        return OfficeTextVerticalAlignment.Top;
    }
}
