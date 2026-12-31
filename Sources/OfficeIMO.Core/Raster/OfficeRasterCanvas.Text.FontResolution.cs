namespace OfficeIMO.Drawing;

internal sealed partial class OfficeRasterCanvas {
    private IOfficeFontProgram? ResolveTextFont(string? text, string? fontFamily, OfficeFontStyle style, double size) =>
        ResolveTextFont(text, fontFamily, style, size, out _);

    private IOfficeFontProgram? ResolveTextFont(string? text, string? fontFamily, OfficeFontStyle style, double size, out OfficeFontStyle resolvedStyle) {
        IOfficeFontProgram? font = ResolveTextFontCore(text, fontFamily, style, size, out resolvedStyle);
        // Callers imitate the requested styles that the resolved face lacks.
        resolvedStyle |= _unsynthesizedStyles;
        return font;
    }

    private IOfficeFontProgram? ResolveTextFontCore(string? text, string? fontFamily, OfficeFontStyle style, double size, out OfficeFontStyle resolvedStyle) {
        resolvedStyle = OfficeFontStyle.Regular;
        if (_preparedShaping != null && string.Equals(text, _preparedShaping.Text, StringComparison.Ordinal)) {
            resolvedStyle = style & ~_preparedShaping.SynthesizedStyle;
            return ResolvePreparedFont();
        }
        if (_fonts != null) {
            IOfficeFontProgram? scoped = _fonts.ResolveForText(text ?? string.Empty, fontFamily, RequestedTextFace(style), size / FontMetricScale, out resolvedStyle);
            if (scoped != null) {
                return ResolveMetricScale(scoped);
            }
        }

        if (_scopedFontResolutionOnly || _capturesTextPaint) return null;

        if (!string.IsNullOrWhiteSpace(fontFamily)) {
            OfficeTrueTypeFont? installed = OfficeTrueTypeFont.LoadFontFamilyForTextOrNull(fontFamily, RequestedTextFace(style), text, out resolvedStyle);
            installed = installed?.ForInstalledOpticalSize(size / FontMetricScale, RequestedTextFace(style).Weight >= 600);
            if (installed?.HasSelectedBoldWeight == true) resolvedStyle |= OfficeFontStyle.Bold;
            if (installed != null) return ResolveMetricScale(installed);
        }

        // Measurement, outline bounds and painting must reject the same incomplete
        // default face; otherwise an empty .notdef outline silently loses text.
        resolvedStyle = OfficeFontStyle.Regular;
        if (_font != null && (string.IsNullOrEmpty(text) || _font.HasGlyphs(text!) ||
            OfficeMissingSpaceMetrics.CoversWithSynthesis(_font, text!))) return ResolveMetricScale(_font);
        if (OfficeManagedTextShaper.RequiresComplexLayout(text)) ReportTextShapingFallback(incomplete: true);
        return null;
    }

    internal string FitTextToWidth(string text, double size, double availableWidth, string? fontFamily, OfficeFontStyle style) =>
        FitRasterText(text, size, availableWidth, fontFamily, style, featureSettings: null, OfficeTextDirection.Auto);

    // Every candidate can select a different face, including its appended ellipsis.
    // Resolve coverage and metrics again before choosing the final painted string.
    // Returns the text when it fits, otherwise the longest prefix that fits with an ellipsis,
    // and an empty string when not even the ellipsis fits.
    private string FitRasterText(
        string text, double size, double availableWidth, string? fontFamily, OfficeFontStyle style,
        OfficeTextFeatureSettings? featureSettings, OfficeTextDirection textDirection) {
        if (MeasurePositionedText(text, size, fontFamily, style, featureSettings, textDirection) <= availableWidth) return text;
        // The prefix is searched for rather than shortened one grapheme at a time, so a long
        // label cut down to a narrow box costs a logarithmic number of measurements, not one per
        // grapheme removed.
        return OfficeTextLayoutEngine.FindFittingTextElementSlice(
            text,
            size,
            availableWidth,
            (candidate, candidateSize) => {
                _cancellationToken.ThrowIfCancellationRequested();
                _textInkLayoutWork?.Invoke(candidate!.Length);
                return MeasurePositionedText(candidate!, candidateSize, fontFamily, style, featureSettings, textDirection);
            },
            trimStart: false,
            ellipsis: "...");
    }

}
