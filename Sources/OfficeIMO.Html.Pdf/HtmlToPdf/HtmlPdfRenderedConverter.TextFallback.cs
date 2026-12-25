using OfficeIMO.Drawing;
using System.Globalization;
using System.Text;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Html.Pdf;

internal static partial class HtmlPdfRenderedConverter {
    private static string OmitUnavailablePrivateUseGlyphs(
        HtmlRenderText visual,
        RegisteredWebFonts webFonts,
        PdfCore.PdfConversionReport conversionReport,
        OfficeFontStyle requestedStyle,
        CancellationToken cancellationToken) {
        string text = visual.Text;
        StringBuilder? retained = null;
        for (int index = 0; index < text.Length; index++) {
            if ((index & 255) == 0) cancellationToken.ThrowIfCancellationRequested();
            int scalarLength = ScalarLength(text, index);
            if (CharUnicodeInfo.GetUnicodeCategory(text, index) == UnicodeCategory.PrivateUse) {
                string glyph = text.Substring(index, scalarLength);
                if (!CanPaintPrivateUseGlyph(visual, glyph, requestedStyle, webFonts, cancellationToken)) {
                    retained ??= new StringBuilder(text.Substring(0, index));
                    int scalar = scalarLength == 2 ? char.ConvertToUtf32(text, index) : text[index];
                    string codePoint = "U+" + scalar.ToString("X4", CultureInfo.InvariantCulture);
                    string family = visual.Font.FamilyName ?? string.Empty;
                    if (webFonts.ReportedPrivateUseOmissions.Add(family + "\0" + codePoint)) {
                        conversionReport.Add(new PdfCore.PdfConversionWarning(
                            "OfficeIMO.Html.Pdf",
                            HtmlPdfDiagnosticCodes.UnavailablePrivateUseGlyphOmitted,
                            visual.Source ?? "html-text",
                            "A private-use glyph was omitted because no usable PDF font or outline path was available.",
                            OfficeDiagnosticSeverity.Warning,
                            OfficeConversionLossKind.Omission,
                            details: new Dictionary<string, string> {
                                ["CodePoint"] = codePoint,
                                ["FontFamily"] = family
                            }));
                    }
                    index += scalarLength - 1;
                    continue;
                }
            }
            if (retained != null) retained.Append(text, index, scalarLength);
            index += scalarLength - 1;
        }
        return retained?.ToString() ?? text;
    }

    /// <summary>
    /// Replaces each text element no available font can encode, so one character costs one
    /// visible box rather than the whole document. Strict rendering keeps the encoding failure.
    /// </summary>
    private static string ReplaceUnpaintableTextElements(
        string text,
        HtmlRenderText visual,
        RegisteredWebFonts webFonts,
        Func<string, PdfCore.PdfTextRun[]> createRuns,
        CancellationToken cancellationToken) {
        if (webFonts.LossPolicy != OfficeLossPolicy.Report
            || !RequiresUnicodeFont(text)
            || IsPaintable(text, visual, webFonts, createRuns, cancellationToken)) return text;
        var retained = new StringBuilder(text.Length);
        foreach (string element in OfficeTextElements.Enumerate(text)) {
            cancellationToken.ThrowIfCancellationRequested();
            // The PDF text route joins an emoji sequence through the font's own ligature; an element
            // it cannot encode, such as a sequence in a font without its components, is replaced.
            if (!RequiresUnicodeFont(element) || IsPaintable(element, visual, webFonts, createRuns, cancellationToken)) {
                retained.Append(element);
                continue;
            }
            string replacement = PdfCore.PdfUncoveredText.ChooseReplacement(element,
                candidate => IsPaintable(candidate, visual, webFonts, createRuns, cancellationToken));
            retained.Append(replacement);
            string family = visual.Font.FamilyName ?? string.Empty;
            if (webFonts.ReportedUnpaintableText.Add(family + "\0" + element)) {
                webFonts.Diagnostics.Add(
                    "OfficeIMO.Html.Pdf",
                    OfficeDiagnosticCodes.TextGlyphReplaced,
                    PdfCore.PdfUncoveredText.DescribeReplacement(element),
                    OfficeDiagnosticSeverity.Warning,
                    visual.Source ?? "html-text",
                    family,
                    OfficeConversionLossKind.Approximation);
            }
        }
        return retained.ToString();
    }

    private static bool IsPaintable(
        string text,
        HtmlRenderText visual,
        RegisteredWebFonts webFonts,
        Func<string, PdfCore.PdfTextRun[]> createRuns,
        CancellationToken cancellationToken) {
        OfficeFontStyle style = (visual.Font.IsBold ? OfficeFontStyle.Bold : OfficeFontStyle.Regular)
            | (visual.Font.IsItalic ? OfficeFontStyle.Italic : OfficeFontStyle.Regular);
        IReadOnlyList<OfficeFontFallbackRun> runs = webFonts.Faces.PlanFallbackRuns(text, visual.Font.FamilyName, style);
        for (int index = 0; index < runs.Count; index++) {
            OfficeFontFallbackRun run = runs[index];
            if (webFonts.Faces.TryResolveFaceForText(run.Text, run.FamilyRequest, style, out OfficeFontFace? face)
                && face?.Program is OfficeTrueTypeFont program
                && program.ContainsUnpaintableColorGlyph(run.Text, cancellationToken)) return false;
        }
        return PdfCore.PdfTextDiagnostics.AnalyzeGeneratedTextRuns(
            createRuns(text), webFonts.Options, PdfCore.PdfStandardFont.Helvetica).Count == 0;
    }

    private static string? FilterLogicalPrivateUseGlyphs(
        string logicalText,
        IEnumerable<HtmlRenderVisual> visuals,
        RegisteredWebFonts webFonts,
        CancellationToken cancellationToken) {
        if (logicalText.Length == 0) return logicalText;
        var paintability = new Dictionary<string, int>(StringComparer.Ordinal);
        foreach (HtmlRenderText child in EnumerateVisuals(visuals).OfType<HtmlRenderText>()) {
            OfficeFontStyle style = (child.Font.IsBold ? OfficeFontStyle.Bold : OfficeFontStyle.Regular)
                | (child.Font.IsItalic ? OfficeFontStyle.Italic : OfficeFontStyle.Regular);
            for (int index = 0; index < child.Text.Length; index++) {
                if ((index & 255) == 0) cancellationToken.ThrowIfCancellationRequested();
                int length = ScalarLength(child.Text, index);
                if (CharUnicodeInfo.GetUnicodeCategory(child.Text, index) == UnicodeCategory.PrivateUse) {
                    string glyph = child.Text.Substring(index, length);
                    bool canPaint = CanPaintPrivateUseGlyph(child, glyph, style, webFonts, cancellationToken);
                    int state = canPaint ? 1 : 2;
                    paintability[glyph] = state | (paintability.TryGetValue(glyph, out int previous) ? previous : 0);
                }
                index += length - 1;
            }
        }
        // A mixed-font occurrence cannot be mapped back to the logical string by code point.
        // Let the painted child runs own extraction rather than claim an omitted glyph in ActualText.
        if (paintability.Values.Any(static value => value == 3)) return null;
        if (!paintability.Values.Any(static value => value == 2)) return logicalText;
        StringBuilder? retained = null;
        for (int index = 0; index < logicalText.Length; index++) {
            if ((index & 255) == 0) cancellationToken.ThrowIfCancellationRequested();
            int length = ScalarLength(logicalText, index);
            if (CharUnicodeInfo.GetUnicodeCategory(logicalText, index) == UnicodeCategory.PrivateUse
                && paintability.TryGetValue(logicalText.Substring(index, length), out int state)
                && state == 2) {
                retained ??= new StringBuilder(logicalText.Substring(0, index));
            } else if (retained != null) {
                retained.Append(logicalText, index, length);
            }
            index += length - 1;
        }
        return retained?.ToString() ?? logicalText;
    }

    private static bool ContainsPdfRenderableChild(IReadOnlyList<HtmlRenderVisual> children, RegisteredWebFonts webFonts,
        double surfaceWidth, double surfaceHeight, ClipBounds? activeClip, CancellationToken cancellationToken) {
        for (int index = 0; index < children.Count; index++) {
            if (ContainsPdfRenderableVisual(children[index], webFonts, surfaceWidth, surfaceHeight, activeClip, cancellationToken)) return true;
        }
        return false;
    }

    private static bool ContainsPdfRenderableVisual(
        HtmlRenderVisual visual,
        RegisteredWebFonts webFonts,
        double surfaceWidth,
        double surfaceHeight,
        ClipBounds? activeClip,
        CancellationToken cancellationToken) {
        if (visual is HtmlRenderBookmarkAnchor or HtmlRenderNamedDestination) return false;
        // Transparent groups are renderable when a child is; asking the whole subtree again
        // at every level would make nested boxes cost far more than their paint.
        if (!activeClip.HasValue && visual is not (HtmlRenderLayoutRegion or HtmlRenderSemanticGroup or HtmlRenderLogicalTextGroup)
            && !IntersectsSurface(visual, surfaceWidth, surfaceHeight)) return false;
        if (visual is HtmlRenderText text) {
            OfficeFontStyle style = (text.Font.IsBold ? OfficeFontStyle.Bold : OfficeFontStyle.Regular)
                | (text.Font.IsItalic ? OfficeFontStyle.Italic : OfficeFontStyle.Regular);
            for (int index = 0; index < text.Text.Length; index++) {
                if ((index & 255) == 0) cancellationToken.ThrowIfCancellationRequested();
                int length = ScalarLength(text.Text, index);
                if (CharUnicodeInfo.GetUnicodeCategory(text.Text, index) != UnicodeCategory.PrivateUse
                    || CanPaintPrivateUseGlyph(text, text.Text.Substring(index, length), style, webFonts, cancellationToken)) return true;
                index += length - 1;
            }
            return false;
        }
        IEnumerable<HtmlRenderVisual>? children = visual is HtmlRenderLayoutRegion region ? region.Visuals
            : visual is HtmlRenderSemanticGroup semantic ? semantic.Visuals
            : visual is HtmlRenderLogicalTextGroup logical ? logical.Visuals
            : visual is HtmlRenderClipGroup clip ? clip.Visuals
            : visual is HtmlRenderPathClipGroup pathClip ? pathClip.Visuals
            : visual is HtmlRenderEffectGroup effect ? effect.Visuals
            : null;
        if (children == null) return true;
        // A loop rather than Any: a lambda here would allocate its closure on every call, text visuals included.
        foreach (HtmlRenderVisual child in children) {
            if (ContainsPdfRenderableVisual(child, webFonts, surfaceWidth, surfaceHeight, activeClip, cancellationToken)) return true;
        }
        return false;
    }

    private static bool CanPaintPrivateUseGlyph(
        HtmlRenderText visual,
        string glyph,
        OfficeFontStyle style,
        RegisteredWebFonts webFonts,
        CancellationToken cancellationToken) {
        // Paintability cached while outlines were available cannot be reused after
        // exhaustion; a named or embedded PDF font may still cover the same glyph.
        bool outlinesAvailable = !webFonts.OutlineBudget.IsPathLimitReached;
        string key = (outlinesAvailable ? "outline" : "pdf-text") + "\0" + visual.Font.FamilyName
            + "\0" + ((int)style).ToString(CultureInfo.InvariantCulture)
            + "\0" + (visual.FeatureSettings.IsDefault ? "default" : "features") + "\0" + glyph;
        if (webFonts.PrivateUsePaintability.TryGetValue(key, out bool cached)) return cached;

        bool paintable = false;
        if (webFonts.Faces.TryResolveFaceForText(glyph, visual.Font.FamilyName, style, out OfficeFontFace? face)
            && face != null
            && outlinesAvailable
            && (!face.CanEmbedAsStaticPdfFont || !visual.FeatureSettings.IsDefault
                || ContainsColorGlyph(face.Program, glyph, cancellationToken))) {
            paintable = true;
        } else {
            OfficeFontFallbackRun? fallback = webFonts.Faces.PlanFallbackRuns(
                glyph, visual.Font.FamilyName, style).FirstOrDefault();
            string family = fallback?.FamilyRequest ?? visual.Font.FamilyName;
            if (EnumerateBoundedSystemFamilies(family).Any(candidate =>
                    NamedFontCoversTextWithStyleFallback(webFonts.Options, OfficeFontFamilyParser.Quote(candidate), glyph,
                        visual.Font.IsBold, visual.Font.IsItalic))) {
                webFonts.PrivateUsePaintability[key] = true;
                return true;
            }
            var run = new PdfCore.PdfTextRun(
                glyph,
                bold: visual.Font.IsBold,
                italic: visual.Font.IsItalic,
                fontSize: global::OfficeIMO.OfficeLength.Points(visual.Font.Size * PointsPerCssPixel),
                standardFont: MapFont(family, glyph, style, webFonts),
                fontFamily: family).WithFeatureSettings(visual.FeatureSettings);
            try {
                paintable = PdfCore.PdfWriter.MeasurePositionedText(run, webFonts.Options).HasValue;
            } catch (NotSupportedException) {
                paintable = false;
            } catch (ArgumentException) {
                paintable = false;
            }
        }
        webFonts.PrivateUsePaintability[key] = paintable;
        return paintable;
    }

    private static int ScalarLength(string text, int index) =>
        char.IsHighSurrogate(text[index]) && index + 1 < text.Length && char.IsLowSurrogate(text[index + 1])
            ? 2 : 1;
}
