using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfExternalTextShaper {
    /// <summary>
    /// Shapes the run <see cref="TryShapeText(string, PdfTrueTypeFontProgram, PdfTextShapingOptions, out PdfGlyphRun)"/>
    /// would produce through default Latin shaping, or declines when drawing would take another path.
    /// </summary>
    internal static bool TryShapeCacheableDefaultLatinText(string text, PdfTrueTypeFontProgram font, PdfTextShapingOptions options, out PdfGlyphRun glyphRun) {
        if (options.PreservesPaintedGlyphs || options.ReportControlCharacters || !options.FeatureSettings.IsDefault ||
            !UsesDefaultLatinShaping(text, options) || RequiresCompleteDefaultLatinShaping(text)) {
            glyphRun = null!;
            return false;
        }
        return TryShapeDefaultLatinText(text, font.FontName, font.FontDataForInspection, false, font.UnitsPerEm, font.GlyphCount,
            font.GetGlyphWidth1000, options.RecordGlyphUsage ? font.RecordGlyphUsage : null, options, out glyphRun,
            options.RecordGlyphUsage ? font.RecordClusterGlyphText : null);
    }

    // Default Latin shaping has nominal advances plus default pair kerning. Project the shared
    // substituted tokens directly, retaining each source index and continuation cluster.
    private static bool TryShapeDefaultLatinText(string text, string fontName, byte[] fontData,
        bool isCff, int unitsPerEm, int glyphCount, Func<int, int> getGlyphWidth1000,
        Action<int, string>? recordGlyphUsage, PdfTextShapingOptions options, out PdfGlyphRun glyphRun,
        Action<int, string>? recordClusterText = null, bool recordAsShaped = true) {
        var request = new OfficeTextShapingRequest(text, fontName, fontData, isCff, unitsPerEm,
            options.Direction, options.Language, default, fontCollectionIndex: null, variationCoordinates: null,
            cloneFontData: false, featureSettings: options.FeatureSettings, applyDefaultLatinLigatures: true);
        if (!OfficeManagedTextShapingProvider.Instance.TryShapeDefaultLatinTokens(request, out var tokens, out OfficeTextDirection direction,
            out OfficeOpenTypeGlyphPositioning[]? positions, allowExplicitFeatures: !recordAsShaped,
            retainPresentationForms: options.RetainPresentationForms)) {
            glyphRun = null!;
            return false;
        }

        var glyphs = new List<PdfGlyphInfo>(tokens.Count);
        for (int index = 0; index < tokens.Count; index++) {
            OfficeOpenTypeSubstitution.GlyphToken token = tokens[index];
            ValidateMeasuredGlyph(token.GlyphId, glyphCount);
            if (token.TextIndex < 0 || token.TextIndex > text.Length) {
                throw new ArgumentException("PDF text shaping provider returned a text index outside the source text.", nameof(text));
            }
            int width = getGlyphWidth1000(token.GlyphId);
            int advance = positions == null ? width : checked(width + ScaleToPdfUnits(positions[index].XAdvance, unitsPerEm));
            int offsetX = positions == null ? 0 : ScaleToPdfUnits(positions[index].XPlacement, unitsPerEm);
            recordGlyphUsage?.Invoke(token.GlyphId, token.UnicodeText);
            glyphs.Add(new PdfGlyphInfo(token.GlyphId, token.UnicodeText, token.TextIndex,
                width, advance, 0, offsetX, 0, token.ClusterStart));
        }
        if (recordClusterText != null) PdfGlyphClusters.ReportClusterText(glyphs, recordClusterText);

        // Neutral-only text (such as a word space) resolves to Auto and is laid out left to right.
        bool includeActualText = direction is not (OfficeTextDirection.LeftToRight or OfficeTextDirection.Auto) || OfficeManagedTextShaper.RequiresComplexLayout(text);
        glyphRun = new PdfGlyphRun(glyphs, Array.Empty<PdfTextEncodingDiagnostic>(), includeActualText ? text : null,
            direction, preserveGlyphUnicode: !includeActualText, isAutomaticallyShaped: recordAsShaped) {
            DesignAdvanceAdjustments = positions?.Select(static position => position.XAdvance).ToArray()
        };
        if (recordAsShaped) options.ProviderShapedTextRecorder?.Invoke(text, fontName, isCff, true);
        return true;
    }
}
