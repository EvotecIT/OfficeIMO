namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    // A wrapped line owns its placement as well as its advance. Keeping that
    // placement on the line preserves it when tables and columns slice lines,
    // including paragraphs whose fallback size differs from the cell size.
    private sealed class RichLine : List<RichSeg> {
        public RichLine() { }
        public RichLine(int capacity) : base(capacity) { }

        // Fragment plans survive ordinary row slicing, but never a segment-copy transformation.
        internal IReadOnlyList<RichLineFragment>? Fragments { get; set; }
        internal double FragmentTopGap { get; set; }
        internal bool IsFragmentContext { get; set; }
        internal double BaselineOffset { get; set; }
        /// <summary>The text's own depth below the baseline, for lines whose box comes from the font's line metrics.</summary>
        internal double? FontDescent { get; set; }
        /// <summary>The space multiple line spacing adds below the text's own line box; null on a document grid, which adds its own.</summary>
        internal double? FontLeading { get; set; }
        internal double SpaceAbove { get; set; }
        internal double SpaceBelow { get; set; }
        internal double? FrameFitHeight { get; set; }
        internal double MinimumContentHeight { get; set; }
        internal PdfTabStop[]? BarTabStops { get; set; }
        internal double BarOriginOffset { get; set; }
        internal double BarLineHeight { get; set; }
        internal double BarSpacingBefore { get; set; }
        internal double BarSpacingAfter { get; set; }
        internal bool IsFirstParagraphLine { get; set; }
        internal bool IsLastParagraphLine { get; set; }

        /// <summary>Creates an empty line retaining placement and paragraph decorations independently of its text.</summary>
        internal RichLine CopyPlacement() => new RichLine {
            IsFragmentContext = IsFragmentContext, BaselineOffset = BaselineOffset, FontDescent = FontDescent, FontLeading = FontLeading, SpaceAbove = SpaceAbove, SpaceBelow = SpaceBelow, FrameFitHeight = FrameFitHeight, MinimumContentHeight = MinimumContentHeight,
            BarTabStops = BarTabStops, BarOriginOffset = BarOriginOffset, BarLineHeight = BarLineHeight,
            BarSpacingBefore = BarSpacingBefore, BarSpacingAfter = BarSpacingAfter,
            IsFirstParagraphLine = IsFirstParagraphLine, IsLastParagraphLine = IsLastParagraphLine
        };
    }

    private static double ResolveRichContentHeight(double contentHeight, PdfLineSpacing? spacing,
        double textAscent, double textDescent, double bodyAscent,
        double inlineAscent, double inlineDescent, bool hasInline, RaisedTextExtent raised) {
        if (spacing?.IsExact == true) return contentHeight;
        // An inline object that stands inside the text's own box, such as the gap after a list label, leaves the raised text its room.
        if (raised.IsPresent && inlineAscent <= textAscent && inlineDescent <= textDescent) {
            raised.AddInline(inlineAscent, inlineDescent);
            contentHeight = Math.Max(contentHeight, raised.ExtraAscent(textAscent) + raised.ExtraDescent(textDescent) +
                ResolveRichContentHeight(0D, spacing, textAscent, textDescent, bodyAscent, inlineAscent, inlineDescent, false, raised.WithoutShift()));
        }
        double combined = Math.Max(textAscent, inlineAscent) + Math.Max(textDescent, inlineDescent);
        if (spacing?.FontLineBoxMultiplier is not double natural)
            return hasInline ? Math.Max(contentHeight, combined) : contentHeight;
        if (spacing.LineGridPitch.HasValue)
            return Math.Max(contentHeight, spacing.GetGridAdvance(combined));
        double textAdvance = textAscent + textDescent;
        if (spacing.Rule == OfficeLineSpacingRule.Multiple)
            textAdvance = bodyAscent == 0D && textDescent == 0D ? 0D
                : (bodyAscent + textDescent) * Math.Min(1D, spacing.MultipleValue!.Value / natural)
                    + raised.GetLeading(bodyAscent + textDescent, spacing) + Math.Max(0D, textAscent - bodyAscent);
        contentHeight = Math.Max(contentHeight, textAdvance);
        // A taller inline object raises the line's ascent only. Multiple spacing keeps its
        // leading below the baseline, as Word does, so the next line keeps its usual pitch.
        if (spacing.Rule == OfficeLineSpacingRule.Multiple && textAdvance - textAscent > textDescent)
            combined = Math.Max(textAscent, inlineAscent) + Math.Max(textAdvance - textAscent, inlineDescent);
        return hasInline && (inlineAscent > textAscent || inlineDescent > textDescent)
            ? Math.Max(contentHeight, combined) : contentHeight;
    }

    /// <summary>
    /// How far text that is raised or lowered by a distance reaches from its line's baseline. Word adds that reach to the
    /// line without scaling it by the line spacing, and never lets raised text pull the line's bottom above the baseline.
    /// Also the tallest box of a single run: multiple spacing adds a share of that below the line, whatever the runs of a line come to together.
    /// </summary>
    private struct RaisedTextExtent {
        private double _ascent, _descent;
        internal bool IsPresent { get; private set; }
        internal double TallestRun { get; private set; }

        internal void Add(double ascent, double descent, double shift, PdfLineSpacing? spacing) {
            if (spacing?.FontLineBoxMultiplier == null || spacing.IsExact) return;
            IsPresent |= shift != 0D;
            TallestRun = Math.Max(TallestRun, ascent + descent);
            _ascent = Math.Max(_ascent, ascent + shift);
            _descent = Math.Max(_descent, descent - shift);
        }

        /// <summary>Has the line keep room for an inline object, which does not move with the raised text beside it.</summary>
        internal void AddInline(double ascent, double descent) {
            _ascent = Math.Max(_ascent, ascent);
            _descent = Math.Max(_descent, descent);
        }

        internal readonly RaisedTextExtent WithoutShift() => new() { TallestRun = TallestRun };

        /// <summary>The space multiple line spacing adds below text that is <paramref name="height"/> high.</summary>
        internal readonly double GetLeading(double height, PdfLineSpacing spacing) =>
            (TallestRun > 0D ? Math.Min(height, TallestRun) : height) * Math.Max(0D, spacing.MultipleValue!.Value / spacing.FontLineBoxMultiplier!.Value - 1D);

        internal readonly double ExtraAscent(double textAscent) => IsPresent ? _ascent - textAscent : 0D;
        internal readonly double ExtraDescent(double textDescent) => IsPresent ? _descent - textDescent : 0D;
    }

    private static void RefreshRichLinePlacementMetrics(RichLine line, PdfStandardFont baseFont,
        double fontSize, PdfCreateOptions? options, PdfLineSpacing? spacing) {
        foreach (RichSeg segment in line) segment.LineAlignmentRise = ResolveRichRunLineAlignmentRise(segment, options, spacing);
        line.BaselineOffset = ResolveRichLineBaselineOffset(line, baseFont, fontSize, options, spacing, out double fontDescent,
            out double extraAscent, out double extraDescent, out RaisedTextExtent runs);
        line.FontDescent = spacing is { IsExact: true, FixedLineBoxBaselineOffset: { } exactBaseline } ? spacing.Height.GetValueOrDefault().ToPoints() - exactBaseline
            : spacing?.FontLineBoxMultiplier != null && !spacing.IsExact ? fontDescent + extraDescent : null;
        line.FontLeading = spacing?.LineGridPitch != null ? null
            : spacing is { FontLineBoxMultiplier: not null, Rule: OfficeLineSpacingRule.Multiple }
            ? runs.GetLeading(line.BaselineOffset - extraAscent + fontDescent, spacing) : 0D;
        line.MinimumContentHeight = 0D;
        line.FrameFitHeight = null;
        if (spacing == null) {
            GetRichLineInkMetrics(line, options ?? new PdfCreateOptions(), out _, out double descent);
            line.MinimumContentHeight = line.BaselineOffset + descent;
        }
        if (spacing?.FontLineBoxMultiplier != null && spacing.Rule == OfficeLineSpacingRule.Multiple)
            line.FrameFitHeight = ResolveImportedLineFrameFitHeight(line, baseFont, fontSize, options, spacing);
    }

    private static double ResolveRichLineBaselineOffset(
        IReadOnlyList<RichSeg> segments, PdfStandardFont baseFont, double fontSize,
        PdfCreateOptions? options, PdfLineSpacing? spacing, out double descent, out double extraAscent, out double extraDescent, out RaisedTextExtent raised) {
        descent = extraAscent = extraDescent = 0D;
        raised = default;
        double fallbackAscent = GetAscenderForOptions(baseFont, fontSize, options);
        if (spacing?.IsExact == true) return spacing.FixedLineBoxBaselineOffset ?? fallbackAscent;

        double ascent = 0D;
        double bodyAscent = 0D;
        double inlineAscent = 0D, inlineDescent = 0D, textAscent = 0D, textDescent = 0D;
        double smallestTextSize = double.MaxValue;
        foreach (RichSeg segment in segments) {
            if (segment.InlineElement == null && segment.Text.Length > 0) smallestTextSize = Math.Min(smallestTextSize, segment.FontSize);
            // The mark of a line of pictures sizes it, not the break behind the mark.
            if (segment.EndsWithHardBreak && !segment.ContributesLineBoxDescent && segment.InlineElement == null) continue;
            if (TakesNoLineHeight(segment, spacing)) continue;
            // Empty separators move the baseline only when they paint a tab leader.
            if (segment.Text.Length == 0 && (segment.LeadingSpace || segment.LeadingIsTab) && segment.InlineElement == null &&
                !HasPaintedRichTabLeader(segment, options)) continue;
            if (segment.InlineElement is PdfInlineFormWidget { SourceRun: not null } widget) {
                GetInlineFormWidgetLineMetrics(widget, baseFont, fontSize, options, spacing,
                    out double runAscent, out double runDescent);
                ascent = Math.Max(ascent, runAscent);
                textAscent = Math.Max(textAscent, runAscent);
                if (segment.ContributesLineBoxDescent) textDescent = Math.Max(textDescent, runDescent);
                raised.Add(runAscent, segment.ContributesLineBoxDescent ? runDescent : 0D, segment.BaselineShift - segment.ScriptLineBox.Rise, spacing);
                if (segment.ContributesLineBoxDescent) {
                    bodyAscent = Math.Max(bodyAscent, runAscent);
                    descent = Math.Max(descent, runDescent);
                }
            } else if (segment.InlineElement is { } inline && !UsesInlineRunTextMetrics(inline)) {
                double inlineLineDescent = ResolveInlineLineDescent(inline, segment.Font, segment.NamedFont, segment.FontSize,
                    segment.Underline, options, spacing);
                double inlineLineAscent = ResolveInlineLineAscent(inline, inlineLineDescent, spacing);
                ascent = Math.Max(ascent, inlineLineAscent);
                inlineAscent = Math.Max(inlineAscent, inlineLineAscent);
                inlineDescent = Math.Max(inlineDescent, inlineLineDescent);
                descent = Math.Max(descent, inlineDescent);
            } else {
                GetRichRunLineMetrics(segment.Font, segment.NamedFont,
                    ResolveScriptLineBoxSize(segment.FontSize, segment.ScriptLineBox, spacing), segment.Baseline,
                    options, spacing, out double runAscent, out double runDescent, segment.ScriptLineBox);
                ascent = Math.Max(ascent, runAscent);
                textAscent = Math.Max(textAscent, runAscent);
                if (segment.ContributesLineBoxDescent) textDescent = Math.Max(textDescent, runDescent);
                raised.Add(runAscent, segment.ContributesLineBoxDescent ? runDescent : 0D, segment.BaselineShift - segment.ScriptLineBox.Rise, spacing);
                if (segment.ContributesLineBoxDescent) {
                    bodyAscent = Math.Max(bodyAscent, runAscent);
                    descent = Math.Max(descent, runDescent);
                } else if (segment.IsLineBoxStrut && inlineAscent > 0D && bodyAscent == 0D) {
                    descent += ResolvePictureLineMarkLeading(segment.Font, segment.NamedFont, segment.FontSize, options, spacing);
                }
            }
        }
        if (inlineAscent <= textAscent && inlineDescent <= textDescent) {
            raised.AddInline(inlineAscent, inlineDescent);
            extraAscent = raised.ExtraAscent(ascent);
            extraDescent = raised.ExtraDescent(descent);
        }
        if (spacing?.LineGridPitch != null)
            ascent += spacing.GetGridBaselineExpansion(ascent + descent);
        else if (spacing?.FontLineBoxMultiplier is double natural && spacing.Rule == OfficeLineSpacingRule.Multiple)
            // Spacing below single cuts the line's top. Text that is lowered below the line's descent takes as much from the cut.
            ascent = Math.Max(inlineAscent, ascent - Math.Max(0D, bodyAscent - extraDescent) * (1D - Math.Min(1D, spacing.MultipleValue!.Value / natural)));
        else if (spacing?.FontLineBoxMultiplier != null && spacing.Rule == OfficeLineSpacingRule.AtLeast)
            ascent = Math.Max(ascent, spacing.Height!.Value.ToPoints() - descent - extraAscent - extraDescent);
        if (ascent == 0D) return fallbackAscent;
        ascent += extraAscent;
        // A line set only in a smaller-ascent face, such as inline code in a table cell, keeps the paragraph
        // font's baseline as CSS line boxes do with their strut, so it lines up with neighbouring text.
        // Only text at the paragraph size takes the strut; deliberately smaller text keeps its own line box.
        if (spacing == null && bodyAscent > 0D && inlineAscent == 0D && bodyAscent < fallbackAscent &&
            smallestTextSize >= fontSize * 0.85D && smallestTextSize != double.MaxValue) ascent = Math.Max(ascent, fallbackAscent);
        return ascent;
    }

    // In a word-processor line box, the spaces a line can end with size their line no more than an ordinary space does.
    private static bool TakesNoLineHeight(RichSeg segment, PdfLineSpacing? spacing) =>
        segment.InlineElement == null && TakesNoLineHeight(segment.Text, spacing);

    private static bool TakesNoLineHeight(string text, PdfLineSpacing? spacing) =>
        spacing?.FontLineBoxMultiplier != null && text.Length > 0 && PdfTextLineBreakRules.WithoutEndingWideSpaces(text).Length == 0;

    // Word lays out for a 600 dpi device.
    private const double LineGridPictureDot = 72D / 600D;

    /// <summary>The height an inline object gives its line. A picture on a line grid is measured in whole dots of the layout device.</summary>
    /// <remarks>An object lower than its line gives the room for its underline from the space above it.</remarks>
    private static double ResolveInlineLineAscent(PdfInlineElement inline, double descent, PdfLineSpacing? spacing) =>
        spacing?.LineGridPitch != null && inline is PdfInlineImage { EquationText: null, EquationSource: null }
            ? Math.Round(inline.LineAscent / LineGridPictureDot, MidpointRounding.AwayFromZero) * LineGridPictureDot
            : inline.LineAscent - Math.Min(Math.Max(0D, inline.SpaceAbove), Math.Max(0D, descent - Math.Max(0D, -inline.BaselineOffset.ToPoints())));

    /// <summary>The room an inline object keeps below the baseline of its line.</summary>
    /// <remarks>
    /// Under font line-box spacing a picture stands on the baseline and its run adds no descent. An underlined picture
    /// keeps the font's descent, where the underline is drawn.
    /// </remarks>
    private static double ResolveInlineLineDescent(PdfInlineElement inline, PdfStandardFont font, PdfNamedFontFace? namedFont,
        double fontSize, bool underlined, PdfCreateOptions? options, PdfLineSpacing? spacing) {
        double below = Math.Max(0D, -inline.BaselineOffset.ToPoints());
        if (inline is not PdfInlineImage { EquationText: null, EquationSource: null } ||
            spacing?.FontLineBoxMultiplier == null || spacing.IsExact || !underlined) return below;
        GetRichRunLineMetrics(font, namedFont, fontSize, OfficeTextBaseline.Normal, options, spacing, out _, out double descent);
        return Math.Max(below, descent);
    }

    /// <summary>
    /// The distance multiple spacing adds below a line of pictures that ends its paragraph: the paragraph mark's font
    /// line is spaced as text is, so its extra leading stays below the pictures.
    /// </summary>
    private static double ResolvePictureLineMarkLeading(PdfStandardFont font, PdfNamedFontFace? namedFont,
        double fontSize, PdfCreateOptions? options, PdfLineSpacing? spacing) {
        if (spacing?.FontLineBoxMultiplier is not double natural || spacing.Rule != OfficeLineSpacingRule.Multiple ||
            spacing.LineGridPitch.HasValue) return 0D;
        GetRichRunLineMetrics(font, namedFont, fontSize, OfficeTextBaseline.Normal, options, spacing, out double ascent, out double descent);
        return Math.Max(0D, (ascent + descent) * (spacing.MultipleValue!.Value / natural - 1D));
    }

    // Imported script text is resized before layout; under font line-box spacing its line box, and so the
    // line's baseline and advance, still follow the stated size.
    private static double ResolveScriptLineBoxSize(double fontSize, PdfScriptLineBox scriptLineBox, PdfLineSpacing? spacing) =>
        spacing?.FontLineBoxMultiplier != null && scriptLineBox.FontSize > 0D ? scriptLineBox.FontSize : fontSize;

    private static void GetRichRunLineMetrics(PdfStandardFont font, PdfNamedFontFace? namedFont,
        double fontSize, OfficeTextBaseline baseline, PdfCreateOptions? options, PdfLineSpacing? spacing,
        out double ascent, out double descent, PdfScriptLineBox lineBox = default) {
        // Word-processor line boxes (font line-box spacing) size superscript and subscript runs at their
        // stated size without the shift: they never make the line taller, and a line set only in raised
        // text keeps the baseline of plain text at that size.
        double size = spacing?.FontLineBoxMultiplier != null ? fontSize : EffectiveRichFontSize(fontSize, baseline);
        double rise = spacing?.FontLineBoxMultiplier != null ? 0D : TextRiseForBaseline(fontSize, baseline);
        if (spacing?.IsExact == false)
            rise += ResolveFontLineAlignmentRise(font, namedFont, size, options, spacing);
        if (spacing?.FontLineBoxMultiplier is double natural) {
            OfficeIMO.Drawing.OfficeOpenTypeLineMetrics? metrics = ResolveFontLineMetrics(font, namedFont, options);
            if (lineBox.OmitsEastAsianLeading) metrics = metrics?.WithoutEastAsianLeading();
            double fontDescent = metrics.HasValue ? size * metrics.Value.LineBoxDescentRatio
                : GetDescenderForOptions(font, namedFont, size, options);
            ascent = rise + (spacing.FixedFontLeading.HasValue
                ? spacing.GetFixedFontLineBox(size, IsFixedPitchFont(font, metrics))
                : size * (metrics?.HorizontalAdvanceRatio ?? natural)) - fontDescent;
            if (lineBox.LineAbove > 0D) {
                ascent = rise + lineBox.LineAbove;
                fontDescent = lineBox.LineBelow;
            }
            descent = fontDescent - rise + lineBox.EffectBelow;
            ascent += lineBox.EffectAbove;
        } else {
            ascent = rise + GetAscenderForOptions(font, namedFont, size, options);
            descent = GetDescenderForOptions(font, namedFont, size, options) - rise;
            // A spreadsheet's line has the room its font has there, with any font that stands in for it. Taller glyphs keep theirs.
            ascent = Math.Max(ascent, lineBox.LineAbove);
            descent = Math.Max(descent, lineBox.LineBelow);
        }
    }

    // A source glyph keeps its text line-box policy even when its ink is owned
    // by an editable widget. Its annotation rectangle is a separate paint box.
    private static void GetInlineFormWidgetLineMetrics(PdfInlineFormWidget widget, PdfStandardFont baseFont,
        double fontSize, PdfCreateOptions? options, PdfLineSpacing? spacing, out double ascent, out double descent) {
        ascent = 0D;
        descent = 0D;
        foreach (PdfTextRun run in NormalizeFallbackRuns(new[] { widget.SourceRun! }, baseFont, options)) {
            PdfStandardFont font = ResolveFontForRun(run, baseFont);
            PdfNamedFontFace? namedFont = options != null &&
                options.TryResolveNamedFontFace(run.FontFamily, run.Bold, run.Italic, out PdfNamedFontFace resolved)
                    ? resolved : null;
            GetRichRunLineMetrics(font, namedFont, (run.FontSize?.ToPoints()) ?? fontSize, run.Baseline,
                options, spacing, out double runAscent, out double runDescent);
            ascent = Math.Max(ascent, runAscent);
            if (run.ContributesLineBoxDescent) descent = Math.Max(descent, runDescent);
        }
    }

    private static bool IsFixedPitchFont(PdfStandardFont font, PdfNamedFontFace? namedFont, PdfCreateOptions? options) =>
        IsFixedPitchFont(font, ResolveFontLineMetrics(font, namedFont, options));

    private static bool IsFixedPitchFont(PdfStandardFont font, OfficeIMO.Drawing.OfficeOpenTypeLineMetrics? metrics) =>
        metrics?.IsFixedPitch ?? PdfStandardFontMapper.GetFontFamily(font) == PdfStandardFont.Courier;

    private static OfficeIMO.Drawing.OfficeOpenTypeLineMetrics? ResolveFontLineMetrics(
        PdfStandardFont font, PdfNamedFontFace? namedFont, PdfCreateOptions? options) {
        if (options == null) return null;
        OfficeIMO.Drawing.OfficeOpenTypeLineMetrics? metrics = ReadFontLineMetrics(font, namedFont, options);
        return options.UseHorizontalHeaderLineMetrics ? metrics?.WithHorizontalHeaderLine() : metrics;
    }

    private static OfficeIMO.Drawing.OfficeOpenTypeLineMetrics? ReadFontLineMetrics(
        PdfStandardFont font, PdfNamedFontFace? namedFont, PdfCreateOptions options) {
        if (namedFont.HasValue) {
            if (options.IsAutomaticFallbackFamily(namedFont.Value.FamilyKey))
                return ResolveNamedFontLineMetrics(namedFont.Value, options)?.WithoutEastAsianLeading();
            if (ResolveNamedFontLineMetrics(namedFont.Value, options) is { } named) return named;
        }
        if (options.TryGetEmbeddedStandardFontProgram(font, out PdfTrueTypeFontProgram? trueType) && trueType != null)
            return options.IsAutomaticFallbackFamily(font) ? trueType.LineMetrics?.WithoutEastAsianLeading() : trueType.LineMetrics;
        if (options.TryGetEmbeddedStandardOpenTypeCffFontProgram(font, out PdfOpenTypeCffFontProgram? cff) && cff != null)
            return cff.LineMetrics;
        return null;
    }

    private static OfficeIMO.Drawing.OfficeOpenTypeLineMetrics? ResolveNamedFontLineMetrics(PdfNamedFontFace namedFont, PdfCreateOptions options) =>
        options.TryGetNamedFontProgram(namedFont, out PdfTrueTypeFontProgram? trueType) && trueType != null ? trueType.LineMetrics
            : options.TryGetNamedOpenTypeCffFontProgram(namedFont, out PdfOpenTypeCffFontProgram? cff) ? cff?.LineMetrics : null;

    private static double AdjustRichLineBaseline(double baseline, IReadOnlyList<RichSeg> segments,
        PdfCreateOptions options, double fontSize, PdfStandardFont? baselineFont = null) {
        double baseAscent = GetAscenderForOptions(baselineFont ?? ChooseNormal(options.DefaultFont), fontSize, options);
        if (segments is RichLine line) return SnapRichLineBaseline(baseline + baseAscent - line.BaselineOffset, line, options);

        // Positioned text already carries an authored baseline. Retain that
        // geometry; these lines do not participate in paragraph line layout.
        double requiredAscent = baseAscent;
        foreach (RichSeg segment in segments) {
            if (segment.InlineElement is { } inline)
                requiredAscent = Math.Max(requiredAscent, inline.BaselineOffset.ToPoints() + inline.Height.ToPoints());
        }
        return SnapTextBaseline(baseline - Math.Max(0D, requiredAscent - baseAscent), options);
    }

    private static void GetRichLineInkMetrics(IReadOnlyList<RichSeg> line, PdfCreateOptions options,
        out double ascender, out double descender) {
        ascender = 0D; descender = 0D;
        for (int index = 0; index < line.Count; index++) {
            RichSeg segment = line[index];
            if (segment.IsLineBoxStrut) continue;
            if (segment.Text.Length == 0 && segment.LeadingIsTab && segment.InlineElement == null &&
                !HasPaintedRichTabLeader(segment, options)) continue;
            if (segment.InlineElement is { } inline) {
                if (inline is PdfInlineBox { SourceRule: { } rule } box) {
                    if (box.Width.ToPoints() > 0D) {
                        foreach (PdfInlineRule.InkBand band in rule.Bands) {
                            ascender = Math.Max(ascender, segment.LineAlignmentRise + band.BaselineOffset + band.Height);
                            descender = Math.Max(descender, -band.BaselineOffset - segment.LineAlignmentRise);
                        }
                    }
                    continue;
                }
                ascender = Math.Max(ascender, inline.BaselineOffset.ToPoints() + inline.Height.ToPoints());
                descender = Math.Max(descender, -inline.BaselineOffset.ToPoints());
            } else {
                double rise = TextRiseForBaseline(segment.FontSize, segment.Baseline) + segment.LineAlignmentRise;
                double size = EffectiveRichFontSize(segment.FontSize, segment.Baseline);
                ascender = Math.Max(ascender, rise + GetAscenderForOptions(segment.Font, segment.NamedFont, size, options));
                descender = Math.Max(descender, GetDescenderForOptions(segment.Font, segment.NamedFont, size, options) - rise);
            }
        }
    }
}
