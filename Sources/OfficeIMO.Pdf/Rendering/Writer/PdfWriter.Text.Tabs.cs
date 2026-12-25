namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    // Paragraph stops are consumed in source order on each line. A signed
    // cursor may move backwards without selecting an already consumed stop.
    private static PdfTabStop? TakeNextParagraphTabStop(PdfTabStop[]? stops,
        double cursor, ref int nextIndex) {
        if (stops == null) return null;
        while (nextIndex < stops.Length && (stops[nextIndex].Alignment == PdfTabAlignment.Bar ||
            stops[nextIndex].Position.ToPoints() <= cursor + .001D)) nextIndex++;
        return nextIndex < stops.Length ? stops[nextIndex++] : null;
    }

    private static PdfTabAlignment ResolveTabAlignment(PdfTabAlignment runAlignment, PdfTabStop? tabStop) =>
        tabStop != null && runAlignment == PdfTabAlignment.Left ? tabStop.Alignment : runAlignment;

    private static PdfTabLeaderStyle ResolveTabLeader(PdfTabLeaderStyle runLeader, PdfTabStop? tabStop) =>
        tabStop != null && runLeader == PdfTabLeaderStyle.None ? tabStop.Leader : runLeader;

    private static double MeasureDecimalAnchorWidth(string text, PdfStandardFont font, double fontSize, OfficeTextBaseline baseline, PdfCreateOptions? options = null, PdfNamedFontFace? namedFont = null, OfficeIMO.Drawing.OfficeTextFeatureSettings? featureSettings = null, double horizontalTextScaling = 100D, double characterSpacing = 0D, char? decimalSeparator = null) {
        if (string.IsNullOrEmpty(text)) {
            return 0D;
        }

        int decimalIndex = decimalSeparator.HasValue ? text.IndexOf(decimalSeparator.Value) : text.IndexOfAny(DecimalTabAnchorChars);
        if (decimalIndex < 0) {
            return MeasureRichText(text, font, namedFont, fontSize, baseline, options, featureSettings, horizontalTextScaling, characterSpacing);
        }

        // Shape the whole token: a pair spanning the separator can adjust both
        // the preceding advance and the separator's own painted position.
        PdfTextShowCommand command = EncodeTextShowCommand(text, font, namedFont, options, featureSettings,
            layoutHorizontalScaling: horizontalTextScaling);
        if (command.VisualGlyphs is { Count: > 0 } glyphs) {
            double effectiveSize = EffectiveRichFontSize(fontSize, baseline);
            double scale = horizontalTextScaling / 100D;
            double advance = 0D;
            double tracking = GetIntrinsicGlyphTrackingAdvance(command, effectiveSize);
            for (int index = 0; index < glyphs.Count; index++) {
                PdfGlyphInfo glyph = glyphs[index];
                if (glyph.TextIndex == decimalIndex) {
                    return advance + glyph.OffsetX1000 * effectiveSize / 1000D * scale;
                }
                double glyphAdvance = glyph.AdvanceWidth1000 * effectiveSize / 1000D;
                if (command.TrackingBoundaries?[index] == true) glyphAdvance += tracking;
                advance += glyphAdvance * scale + characterSpacing;
            }
        }

        return MeasureRichText(text.Substring(0, decimalIndex), font, namedFont, fontSize, baseline, options, featureSettings, horizontalTextScaling, characterSpacing);
    }

    // A short effective gap can select a leader without painting any glyphs.
    // Keep line metrics on exactly the same decision as the painter.
    private static bool HasPaintedRichTabLeader(RichSeg segment, PdfCreateOptions? options) =>
        segment.LeadingSpace && segment.LeadingIsTab &&
        segment.LeadingTabLeader != PdfTabLeaderStyle.None &&
        BuildTabLeaderText(segment.LeadingAdvance, segment, options ?? new PdfCreateOptions()).Length > 0;
    private const int MaxTabLeaderGlyphCount = 4_096;

    // Imported leader glyphs stand at whole multiples of their advance from the page edge, so those of successive lines align.
    private static string BuildTabLeaderText(double gap, RichSeg segment, PdfCreateOptions options, double pageX, out double offset) {
        offset = 0D;
        string leader = BuildTabLeaderText(gap, segment, options);
        if (leader.Length == 0 || !options.UseFontUnitTextLayout) return leader;
        double advance = MeasureRichText(leader.Substring(0, 1), segment.Font, segment.NamedFont, segment.FontSize, segment.Baseline,
            options, TabLeaderFeatures(segment, options), segment.HorizontalTextScaling, segment.CharacterSpacing,
            segment.TextDirection, segment.FontMetricScale);
        offset = Math.Max(0D, Math.Ceiling(pageX / advance - 0.001D) * advance - pageX);
        int count = Math.Min(leader.Length, (int)Math.Floor((gap - offset) / advance + 0.001D));
        return leader.Substring(0, Math.Max(0, count));
    }

    // Word never kerns a leader, whatever the font does between two dots of the text.
    private static OfficeIMO.Drawing.OfficeTextFeatureSettings TabLeaderFeatures(RichSeg segment, PdfCreateOptions options) =>
        options.UseFontUnitTextLayout ? segment.FeatureSettings.With("kern", 0) : segment.FeatureSettings;

    private static string BuildTabLeaderText(double gap, RichSeg segment, PdfCreateOptions options) {
        string leaderGlyph = segment.LeadingTabLeader switch {
            PdfTabLeaderStyle.Dots => ".",
            PdfTabLeaderStyle.Hyphens => "-",
            PdfTabLeaderStyle.Underscores => "_",
            _ => string.Empty
        };

        if (leaderGlyph.Length == 0) {
            return string.Empty;
        }

        var features = TabLeaderFeatures(segment, options);
        return OfficeIMO.Drawing.OfficeTextTabLeaderLayout.Create(leaderGlyph, gap, MaxTabLeaderGlyphCount,
            value => MeasureRichText(value, segment.Font, segment.NamedFont, segment.FontSize, segment.Baseline,
                options, features, segment.HorizontalTextScaling, segment.CharacterSpacing,
                segment.TextDirection, segment.FontMetricScale), System.Threading.CancellationToken.None,
            minimumGapGlyphs: 3).Text ?? string.Empty;
    }
}
