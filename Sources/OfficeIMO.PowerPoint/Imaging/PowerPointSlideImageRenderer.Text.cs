using System.Globalization;
using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint;

internal static partial class PowerPointSlideImageRenderer {
    private static void AddTextBox(OfficeDrawing drawing, PowerPointTextBox textBox, List<OfficeDiagnostic> diagnostics, PowerPointShapeBoundsMapping mapping, OfficeXmlNode colorScheme, bool suppressFrame = false, Func<string?, double, string?, OfficeFontStyle, double>? measure = null, string? defaultFontFamily = null, CancellationToken cancellationToken = default) {
        string text = ResolvePowerPointDisplayText(textBox);
        bool hasVisibleFrame = HasVisibleFrame(textBox, colorScheme);
        if (string.IsNullOrEmpty(text) && !hasVisibleFrame) {
            return;
        }

        if (!TryGetBounds(textBox, drawing, diagnostics, mapping, out double left, out double top, out double width, out double height)) {
            return;
        }

        if (hasVisibleFrame && !suppressFrame && !TryAddCustomGeometryShape(drawing, textBox, left, top, width, height, diagnostics, mapping, colorScheme)) {
            OfficeShape frame = CreateTextBoxFrame(textBox, width, height, diagnostics);
            ApplyShapeStyle(frame, textBox, colorScheme, mapping, diagnostics);
            ApplyShapeTransform(frame, textBox, width, height);
            drawing.AddShape(frame, left, top);
        }

        if (string.IsNullOrEmpty(text)) {
            return;
        }

        measure ??= OfficeDrawingTextLayout.CreateMetrics(drawing).MeasureText;
        OfficeDrawing textDrawing = CreateFittedTextBoxDrawing(textBox, width, height, diagnostics,
            mapping, colorScheme, measure, defaultFontFamily, cancellationToken);
        drawing.AddDrawingForClippedRendering(textDrawing, left, top, null);
    }

    private static OfficeShape CreateTextBoxFrame(
        PowerPointTextBox textBox,
        double width,
        double height,
        List<OfficeDiagnostic> diagnostics) {
        string? presetName = GetAutoShapePresetName(textBox);
        if (string.IsNullOrEmpty(presetName)
            || string.Equals(presetName, "rect", StringComparison.OrdinalIgnoreCase)
            || string.Equals(presetName, "rectangle", StringComparison.OrdinalIgnoreCase)) {
            return OfficeShape.Rectangle(width, height);
        }
        if (TryCreatePresetForExport(textBox, presetName, width, height, out OfficeShape? preset) && preset != null) {
            return preset;
        }

        AddUnsupportedShapeDiagnostic(
            diagnostics,
            textBox,
            "Rendered the PowerPoint text content inside a rectangular frame because its preset frame geometry is not yet projected through OfficeIMO.Drawing.",
            OfficeConversionLossKind.Approximation);
        return OfficeShape.Rectangle(width, height);
    }

    private static bool HasVisibleFrame(PowerPointShape source, OfficeXmlNode colorScheme) {
        return (source.FillOpacity != 0D
                && (HasShapeFillGradient(source)
                    || TryResolveShapeFillColor(source, colorScheme, out _))) ||
            TryResolveShapeOutlineColor(source, colorScheme, out _);
    }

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
