namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    internal sealed record PositionedTextBoxMeasurement(double Width, double Ascent, double Descent);

    internal static double? MeasurePositionedText(PdfTextRun run, PdfCreateOptions options) {
        List<PdfTextRun>? parts = GetPositionedTextMeasurementRuns(run, options);
        return parts?.Sum(part => GetRichSegmentWidth(CreatePositionedTextSegment(part, options.DefaultFontSize.ToPoints(), options)));
    }

    /// <summary>Measures advances and baseline extents using the same resolved fallback fonts as painting.</summary>
    internal static PositionedTextBoxMeasurement? MeasurePositionedTextBox(PdfTextRun run, PdfCreateOptions options) {
        List<PdfTextRun>? parts = GetPositionedTextMeasurementRuns(run, options);
        if (parts == null) return null;
        double width = 0D, ascent = 0D, descent = 0D;
        foreach (PdfTextRun part in parts) {
            RichSeg segment = CreatePositionedTextSegment(part, options.DefaultFontSize.ToPoints(), options);
            width += GetRichSegmentWidth(segment);
            double size = EffectiveRichFontSize(segment.FontSize, segment.Baseline);
            double rise = TextRiseForBaseline(segment.FontSize, segment.Baseline) + segment.BaselineShift;
            ascent = Math.Max(ascent, rise + GetAscenderForOptions(segment.Font, segment.NamedFont, size, options));
            descent = Math.Max(descent, GetDescenderForOptions(segment.Font, segment.NamedFont, size, options) - rise);
        }
        return new PositionedTextBoxMeasurement(width, ascent, descent);
    }

    /// <summary>The size the run is painted at: subscript and superscript text is smaller than its font size.</summary>
    internal static double MeasureRenderedFontSize(PdfTextRun run, PdfCreateOptions options) {
        PdfTextRun painted = run.Baseline == OfficeTextBaseline.Normal ? run : NormalizeFallbackRuns(new[] { run }, ChooseNormal(options.DefaultFont), options)[0];
        return EffectiveRichFontSize((painted.FontSize ?? options.DefaultFontSize).ToPoints(), painted.Baseline);
    }

    /// <summary>
    /// Widens each character of a bold run by one unit of its font when that font has no bold face and its square has no more than 256
    /// units. Characters that the font lacks are drawn by another one, together with the marks on them, and keep their width. Null when
    /// nothing changes.
    /// </summary>
    internal static IReadOnlyList<PdfTextRun>? WidenSyntheticBold(PdfTextRun run, PdfCreateOptions options) {
        PdfStandardFont font = ResolveFontForRun(run, ChooseNormal(options.DefaultFont));
        PdfNamedFontFace? namedFont = options.TryResolveNamedFontFace(run.FontFamily, run.Bold, run.Italic, out PdfNamedFontFace resolved) ? resolved : null;
        if (!options.NeedsSyntheticBold(font, namedFont)) return null;
        PdfTrueTypeFontProgram? program = null;
        if (namedFont.HasValue) options.TryGetNamedFontProgram(namedFont.Value, out program);
        else options.TryGetEmbeddedStandardFontProgram(font, out program);
        if (program is not { UnitsPerEm: > 0 and <= 256 }) return null;
        var spacing = global::OfficeIMO.OfficeLength.Points(run.CharacterSpacing.ToPoints() +
            MeasureRenderedFontSize(run, options) * run.HorizontalTextScaling / 100D / program.UnitsPerEm);
        var parts = new List<PdfTextRun>();
        string text = run.Text;
        for (int start = 0, end; start < text.Length; start = end) {
            bool drawn = IsDrawn(start, out int length);
            for (end = start + length; end < text.Length && IsDrawn(end, out length) == drawn; end += length) { }
            PdfTextRun part = start == 0 && end == text.Length ? run : run.WithText(text.Substring(start, end - start))
                .WithLayoutAnchor(PdfTextRun.KeepLayoutAnchorEdges(run.LayoutAnchor, start == 0, end == text.Length));
            parts.Add(drawn ? part.WithCharacterSpacing(spacing) : part);
        }
        return parts;

        bool IsDrawn(int index, out int length) => TryGetSelectedFontCoveredFallbackTextLength(text, index, run, font, options, out length);
    }

    /// <summary>
    /// Gives each emoji that the run's font lacks the square and the line box it has in a color emoji font, whatever font draws it.
    /// The glyph stands at the start of its square. Null when nothing changes.
    /// </summary>
    internal static IReadOnlyList<PdfTextRun>? SquareMissingEmoji(PdfTextRun run, double lineAbove, double lineBelow, PdfCreateOptions options) {
        PdfStandardFont font = ResolveFontForRun(run, ChooseNormal(options.DefaultFont));
        string text = run.Text;
        List<PdfTextRun>? parts = null;
        int copied = 0;
        for (int start = 0, length; start < text.Length; start += length) {
            if (TryGetSelectedFontCoveredFallbackTextLength(text, start, run, font, options, out length) ||
                !OfficeIMO.Drawing.OfficeTextElements.StartsWithEmoji(text.Substring(start, length))) continue;
            double size = MeasureRenderedFontSize(run, options);
            PdfTextRun emoji = Part(start, start + length);
            emoji.ScriptLineBox = emoji.ScriptLineBox with { LineAbove = size * lineAbove, LineBelow = size * lineBelow };
            // Several glyphs can stand in for one emoji, and each of them takes the character spacing.
            double spacing = run.CharacterSpacing.ToPoints();
            if (Width(spacing) is double width && Width(spacing + 1D) is double wider && wider > width) {
                double square = size * run.HorizontalTextScaling / 100D + spacing;
                emoji = emoji.WithCharacterSpacing(global::OfficeIMO.OfficeLength.Points(spacing + (square - width) / (wider - width)));
            }
            parts ??= new List<PdfTextRun>();
            if (start > copied) parts.Add(Part(copied, start));
            parts.Add(emoji);
            copied = start + length;

            double? Width(double points) => MeasurePositionedText(emoji.WithCharacterSpacing(global::OfficeIMO.OfficeLength.Points(points)), options);
        }
        if (parts != null && copied < text.Length) parts.Add(Part(copied, text.Length));
        return parts;

        PdfTextRun Part(int start, int end) => run.WithText(text.Substring(start, end - start)).WithEndSpacing(end == text.Length ? run.EndSpacing : 0D)
            .WithLayoutAnchor(PdfTextRun.KeepLayoutAnchorEdges(run.LayoutAnchor, start == 0, end == text.Length));
    }

    private static List<PdfTextRun>? GetPositionedTextMeasurementRuns(PdfTextRun run, PdfCreateOptions options) {
        PdfStandardFont baseFont = ChooseNormal(options.DefaultFont);
        var parts = NormalizeFallbackRuns(new[] { run }, baseFont, options).ToList();
        // Automatic fallback fonts may only be registered once the full scene is known.
        return parts.Any(part => !CanWriteRunWithSelectedFont(part, baseFont, options)) ? null : parts;
    }

    private static PdfTrueTypeFontProgram? ResolvePreparedDrawingFont(RichSeg segment, PdfCreateOptions options) {
        if (segment.NamedFont.HasValue)
            return options.TryGetNamedFontProgram(segment.NamedFont.Value, out PdfTrueTypeFontProgram? named) ? named : null;
        return options.TryGetEmbeddedStandardFontProgram(segment.Font, out PdfTrueTypeFontProgram? standard) ? standard : null;
    }

    private static RichSeg CreatePositionedTextSegment(PdfTextRun run, double fontSize, PdfCreateOptions options, double fontMetricScale = 1D) {
        PdfStandardFont font = ResolveFontForRun(run, ChooseNormal(options.DefaultFont));
        PdfNamedFontFace? namedFont = options.TryResolveNamedFontFace(run.FontFamily, run.Bold, run.Italic, out PdfNamedFontFace resolved)
            ? resolved : null;
        double effectiveFontSize = (run.FontSize?.ToPoints()) ?? fontSize;
        double measuredWidth = MeasurePositionedTextWidth(
            run.Text, font, namedFont, effectiveFontSize, run.Baseline, options,
            run.FeatureSettings, run.TextDirection, run.HorizontalTextScaling, (run.CharacterSpacing.ToPoints()), fontMetricScale,
            run.PreservesPaintedGlyphs);
        return new RichSeg(run.Text, run.Bold, run.Italic, run.Underline, run.Strikethrough,
            run.Color, run.BackgroundColor, run.LinkUri, run.LinkDestinationName, run.LinkContents,
            font, effectiveFontSize, run.Baseline, measuredWidth, namedFont: namedFont,
            underlineStyle: run.UnderlineStyle, strikethroughStyle: run.StrikethroughStyle,
            decorationColor: run.DecorationColor, featureSettings: run.FeatureSettings,
            textDirection: run.TextDirection, horizontalTextScaling: run.HorizontalTextScaling, characterSpacing: (run.CharacterSpacing.ToPoints()), fontMetricScale: fontMetricScale,
            preservesPaintedGlyphs: run.PreservesPaintedGlyphs, formField: run.FormField, layoutAnchor: run.LayoutAnchor, sourceText: run.SourceText, baselineShift: run.BaselineShift, scriptLineBox: run.ScriptLineBox);
    }

    private static double MeasurePositionedTextWidth(
        string text,
        PdfStandardFont font,
        PdfNamedFontFace? namedFont,
        double fontSize,
        OfficeTextBaseline baseline,
        PdfCreateOptions options,
        OfficeIMO.Drawing.OfficeTextFeatureSettings featureSettings,
        OfficeIMO.Drawing.OfficeTextDirection direction, double horizontalTextScaling = 100D,
        double characterSpacing = 0D, double fontMetricScale = 1D, bool preservesPaintedGlyphs = false) {
        featureSettings = options.ResolveTextFeatureSettings(featureSettings);
        if (preservesPaintedGlyphs) {
            return MeasureRichText(text, font, namedFont, fontSize, baseline, options, featureSettings,
                horizontalTextScaling, characterSpacing, direction, fontMetricScale, preservesPaintedGlyphs: true);
        }
        if (HasRichTextSpacing(horizontalTextScaling, characterSpacing)) {
            return MeasureRichText(text, font, namedFont, fontSize, baseline, options, featureSettings,
                horizontalTextScaling, characterSpacing, direction, fontMetricScale);
        }
        if (direction == OfficeIMO.Drawing.OfficeTextDirection.Auto && fontMetricScale == 1D) {
            return MeasureRichText(text, font, namedFont, fontSize, baseline, options, featureSettings);
        }

        double effectiveFontSize = EffectiveRichFontSize(fontSize, baseline);
        PdfTextShapingOptions shapingOptions;
        if (namedFont.HasValue &&
            options.TryGetNamedFontProgram(namedFont.Value, out PdfTrueTypeFontProgram? namedTrueType) &&
            namedTrueType != null) {
            if (direction == OfficeIMO.Drawing.OfficeTextDirection.Auto && !namedTrueType.HasTracking)
                return MeasureRichText(text, font, namedFont, fontSize, baseline, options, featureSettings);
            shapingOptions = PdfTextShapingOptions.ForRendering(
                namedTrueType.FontName, options.TextShapingModeFor(text), options.TextShapingProviderSnapshot,
                options.RecordProviderShapedTextRunDelegate, options.EffectiveTextShapingLanguage, featureSettings, direction);
            return namedTrueType.MeasureShapedTextWidth(text, namedTrueType.ShapeText(text, shapingOptions), effectiveFontSize, fontMetricScale, options.UseFontUnitTextLayout);
        }
        if (namedFont.HasValue &&
            options.TryGetNamedOpenTypeCffFontProgram(namedFont.Value, out PdfOpenTypeCffFontProgram? namedCff) &&
            namedCff != null) {
            if (direction == OfficeIMO.Drawing.OfficeTextDirection.Auto)
                return MeasureRichText(text, font, namedFont, fontSize, baseline, options, featureSettings);
            shapingOptions = PdfTextShapingOptions.ForRendering(
                namedCff.FontName, options.TextShapingModeFor(text), options.TextShapingProviderSnapshot,
                options.RecordProviderShapedTextRunDelegate, options.EffectiveTextShapingLanguage, featureSettings, direction);
            PdfGlyphRun run = namedCff.ShapeText(text, shapingOptions);
            return (options.UseFontUnitTextLayout ? namedCff.MeasureFontUnitAdvanceWidth1000(run) : run.TotalAdvanceWidth1000) * effectiveFontSize / 1000D;
        }
        if (options.TryGetEmbeddedStandardFontProgram(font, out PdfTrueTypeFontProgram? standardTrueType) &&
            standardTrueType != null) {
            if (direction == OfficeIMO.Drawing.OfficeTextDirection.Auto && !standardTrueType.HasTracking)
                return MeasureRichText(text, font, namedFont, fontSize, baseline, options, featureSettings);
            shapingOptions = PdfTextShapingOptions.ForRendering(
                standardTrueType.FontName, options.TextShapingModeFor(text), options.TextShapingProviderSnapshot,
                options.RecordProviderShapedTextRunDelegate, options.EffectiveTextShapingLanguage, featureSettings, direction);
            return standardTrueType.MeasureShapedTextWidth(text, standardTrueType.ShapeText(text, shapingOptions), effectiveFontSize, fontMetricScale, options.UseFontUnitTextLayout);
        }
        if (options.TryGetEmbeddedStandardOpenTypeCffFontProgram(font, out PdfOpenTypeCffFontProgram? standardCff) &&
            standardCff != null) {
            if (direction == OfficeIMO.Drawing.OfficeTextDirection.Auto)
                return MeasureRichText(text, font, namedFont, fontSize, baseline, options, featureSettings);
            shapingOptions = PdfTextShapingOptions.ForRendering(
                standardCff.FontName, options.TextShapingModeFor(text), options.TextShapingProviderSnapshot,
                options.RecordProviderShapedTextRunDelegate, options.EffectiveTextShapingLanguage, featureSettings, direction);
            PdfGlyphRun run = standardCff.ShapeText(text, shapingOptions);
            return (options.UseFontUnitTextLayout ? standardCff.MeasureFontUnitAdvanceWidth1000(run) : run.TotalAdvanceWidth1000) * effectiveFontSize / 1000D;
        }
        return MeasureRichText(text, font, namedFont, fontSize, baseline, options, featureSettings);
    }

    private static (List<List<RichSeg>> Lines, List<double> LineHeights) CreatePositionedTextLine(
        IEnumerable<PdfTextRun> runs, double fontSize, double leading, PdfCreateOptions options, double fontMetricScale = 1D) =>
        CreateResolvedTextLine(NormalizeFallbackRuns(runs, ChooseNormal(options.DefaultFont), options), fontSize, leading, options, fontMetricScale);

    /// <summary>Places runs whose fallback fonts are already resolved.</summary>
    private static (List<List<RichSeg>> Lines, List<double> LineHeights) CreateResolvedTextLine(
        IReadOnlyList<PdfTextRun> resolvedRuns, double fontSize, double leading, PdfCreateOptions options, double fontMetricScale) {
        var segments = new List<RichSeg>(resolvedRuns.Count);
        for (int index = 0; index < resolvedRuns.Count; index++) segments.Add(CreatePositionedTextSegment(resolvedRuns[index], fontSize, options, fontMetricScale));
        return (new List<List<RichSeg>> { segments }, new List<double> { leading });
    }
}
