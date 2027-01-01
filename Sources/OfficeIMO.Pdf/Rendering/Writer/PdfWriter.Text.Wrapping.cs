using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private static (System.Collections.Generic.List<System.Collections.Generic.List<RichSeg>> Lines, System.Collections.Generic.List<double> LineHeights) WrapRichRuns(System.Collections.Generic.IEnumerable<PdfTextRun> runs, double maxWidthPts, double fontSize, PdfStandardFont baseFont, double lineHeight, double? firstLineWidthPts = null, double tabStopWidth = DefaultParagraphTabStopWidth) =>
        WrapRichRunsCore(runs, maxWidthPts, fontSize, baseFont, lineHeight, firstLineWidthPts, tabStopWidth, options: null);

    private static PdfTabStop[]? NormalizeExplicitTabStops(System.Collections.Generic.IReadOnlyList<PdfTabStop>? tabStops, double frameWidth) {
        if (tabStops == null || tabStops.Count == 0) {
            return null;
        }

        PdfTabStop[] stops = tabStops
            .Where(tabStop => tabStop.Alignment != PdfTabAlignment.Bar && !tabStop.IsDefaultStopOrigin)
            .Select(tabStop => tabStop.ResolveFramePosition(frameWidth))
            .OrderBy(tabStop => tabStop.Position)
            .ToArray();
        return stops.Length == 0 ? null : stops;
    }

    private static (System.Collections.Generic.List<System.Collections.Generic.List<RichSeg>> Lines, System.Collections.Generic.List<double> LineHeights) WrapRichRunsCore(System.Collections.Generic.IEnumerable<PdfTextRun> runs, double maxWidthPts, double fontSize, PdfStandardFont baseFont, double lineHeight, double? firstLineWidthPts, double tabStopWidth, PdfCreateOptions? options, System.Collections.Generic.IReadOnlyList<PdfTabStop>? tabStops = null, System.Threading.CancellationToken cancellationToken = default) {
        return WrapRichRunsCoreWithFirstLineOrigin(runs, maxWidthPts, fontSize, baseFont, lineHeight, firstLineWidthPts, null, tabStopWidth, options, tabStops, cancellationToken: cancellationToken);
    }

    private static (System.Collections.Generic.List<System.Collections.Generic.List<RichSeg>> Lines, System.Collections.Generic.List<double> LineHeights) WrapRichRunsWithSpacing(System.Collections.Generic.IEnumerable<PdfTextRun> runs, double maxWidthPts, double fontSize, PdfStandardFont baseFont, double lineHeight, double? firstLineWidthPts, double tabStopWidth, PdfCreateOptions? options, PdfLineSpacing? lineSpacing, PdfJustificationMode? wordJustificationMode = null, IReadOnlyList<PdfTabStop>? tabStops = null, System.Threading.CancellationToken cancellationToken = default) =>
        WrapRichRunsCoreWithFirstLineOrigin(runs, maxWidthPts, fontSize, baseFont, lineHeight, firstLineWidthPts, null, tabStopWidth, options, tabStops, lineSpacing: lineSpacing, wordJustificationMode: wordJustificationMode, cancellationToken: cancellationToken);

    private static (System.Collections.Generic.List<System.Collections.Generic.List<RichSeg>> Lines, System.Collections.Generic.List<double> LineHeights) WrapRichRunsGeneral(System.Collections.Generic.IEnumerable<PdfTextRun> runs, double maxWidthPts, double fontSize, PdfStandardFont baseFont, double lineHeight, double? firstLineWidthPts, double? firstLineOriginOffsetPts, double tabStopWidth, PdfCreateOptions? options, System.Collections.Generic.IReadOnlyList<PdfTabStop>? tabStops = null, Func<int, double, double, double, (double Width, double Origin, double Gap)>? lineLayout = null, double? minimumLineHeight = null, PdfLineSpacing? lineSpacing = null, PdfTextWhitespaceMode? textWhitespaceMode = null, RichWrapPurpose purpose = RichWrapPurpose.Layout, double? inlineRuleWidth = null, double? firstLineInlineRuleWidth = null, PdfJustificationMode? wordJustificationMode = null, RichRowLayout? rowLayout = null, bool runsNormalized = false, System.Threading.CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfTextWhitespaceMode whitespaceMode = textWhitespaceMode ?? options?.TextWhitespaceMode ?? PdfTextWhitespaceMode.Collapse;
        bool compressWordSpaces = wordJustificationMode.HasValue && purpose == RichWrapPurpose.Layout;
        double fixedCompression = compressWordSpaces ? Math.Max(0D, options?.WordJustificationOverflowEms ?? 0D) * fontSize : 0D;
        var rowComposition = rowLayout == null ? null : new RichRowComposition(rowLayout);
        (double Width, double Origin, double Gap)? ResolveCurrentFrame(int index, double completed,
            double height, double minimumWidth, bool empty, out bool invalidated) {
            invalidated = false;
            return rowComposition != null
                ? rowComposition.Resolve(index, completed, height, minimumWidth, empty, out invalidated)
                : lineLayout?.Invoke(index, completed, height, minimumWidth);
        }
        var admittedLineWidths = new List<double>();
        bool preserveWhitespace = whitespaceMode != PdfTextWhitespaceMode.Collapse;
        bool preformattedWhitespace = whitespaceMode == PdfTextWhitespaceMode.Preformatted;
        System.Collections.Generic.IReadOnlyList<PdfTextRun> effectiveRuns = runsNormalized
            ? (System.Collections.Generic.IReadOnlyList<PdfTextRun>)runs : NormalizeFallbackRuns(runs, baseFont, options);
        // Where a word wider than the line starts and breaks follows Word only for text laid out as Word lays it out.
        bool followsWordLines = FollowsWordLines(whitespaceMode, options);
        var runNeighbors = followsWordLines ? FindNoBreakSpaceNeighbors(effectiveRuns) : null;
        var runKerning = new RichRunKerning(options);
        PdfTextRun? currentTextRun = null;
        var wordContinuations = MeasureRichWordContinuations(effectiveRuns, baseFont, fontSize, options, runNeighbors);
        PdfTabStop[]? explicitTabStops = NormalizeExplicitTabStops(tabStops, maxWidthPts);
        PdfTabStop[]? barTabStops = SnapshotBarTabStops(tabStops, maxWidthPts);
        // Without East Asian line breaking an imported line treats ideographs as the letters of a word.
        bool breaksIdeographsAsLetters = options is { UseFontUnitTextLayout: true, BreaksBetweenIdeographs: false };
        double? defaultTabOrigin = tabStops?.FirstOrDefault(stop => stop.IsDefaultStopOrigin)?.Position.ToPoints();
        // A field selected at a left stop can wrap and select an earlier non-left stop.
        bool mayReselectNonLeftTabStop = explicitTabStops?.Any(stop => AlignsCompleteTabField(stop.Alignment)) == true;
        var lines = new System.Collections.Generic.List<System.Collections.Generic.List<RichSeg>> { new RichLine() };
        var heights = new System.Collections.Generic.List<double>();
        double lineWidth = 0;
        double pendingLeadingAdvance = 0;
        int pendingLeadingSpaceCount = 0;
        var pendingSpaceFragments = new PendingSpaceFragments();
        List<RichSeg>? spacesBeforeBreak = null;
        List<(List<RichSeg> Line, RichSeg Anchor, RichSeg? SpaceStyle)>? invisibleFootnoteAnchors = null;
        RichSeg? currentSpaceStyle = null;
        SpaceSeparatorFormat? currentRunSpaceFormat = null, pendingSeparatorFormat = null;
        RichSeg? pendingTabSourceStyle = null;
        int pendingTabSourceLine = -1;
        RichTabFieldMeasurement? pendingBufferedTabField = null;
        double pendingBufferedTabFollowingWidth = 0D;
        double? pendingBufferedTabSpaceWidth = null;
        double pendingBufferedTabContentHeight = 0D;
        bool pendingLeadingSeparator = false;
        bool pendingLeadingIsOrdinarySpace = false;
        bool pendingLeadingSpaceKerned = false;
        bool oversizedWordContinuation = false;
        OfficeIMO.OfficeTextDecorationStyle pendingLeadingUnderlineStyle = OfficeIMO.OfficeTextDecorationStyle.None;
        global::OfficeIMO.OfficeColor? pendingLeadingDecorationColor = null;
        double pendingLeadingDecorationFontSize = 0;
        double pendingLeadingDecorationTextRise = 0;
        OfficeIMO.OfficeTextDecorationStyle pendingLeadingStrikethroughStyle = OfficeIMO.OfficeTextDecorationStyle.None;
        bool pendingLeadingIsExpandable = true;
        bool pendingLeadingIsTab = false;
        PdfTabAlignment pendingLeadingTabAlignment = PdfTabAlignment.Left;
        PdfTabLeaderStyle pendingLeadingTabLeader = PdfTabLeaderStyle.None;
        PdfTabStop? pendingLeadingTabStop = null;
        PdfTextRun? pendingRelativeTabRun = null;
        int nextExplicitTabStopIndex = 0;
        double lineHeightRatio = fontSize > 0 ? lineHeight / fontSize : 1.2D;
        // The paragraph font's ascent plus descent per point of size, for spotting faces taller than it.
        double baseFaceRatio = lineSpacing == null && fontSize > 0D
            ? (GetAscenderForOptions(baseFont, fontSize, options) + GetDescenderForOptions(baseFont, fontSize, options)) / fontSize
            : 0D;
        double currentLineTallFaceHeight = 0D;
        bool currentRunContributesDescent = true;
        double completedHeight = 0;
        double currentContentHeight = lineHeight;
        double currentMinimumWidth = 0;
        PdfNamedFontFace? currentRunNamedFont = null;
        PdfStandardFont currentRunFont = baseFont;
        PdfScriptLineBox currentRunScriptLineBox = default;
        PdfTextHyphenation? currentRunHyphenation = null;
        PdfRunEffects? currentRunEffects = null;
        string resumedWordStart = string.Empty;
        int runStartLine = 0, runStartSegment = 0;
        PdfTextLineBreakRules? currentRunBreakRules = null;
        PdfTextEmbedding? currentRunEmbedding = null;
        bool currentRunIsLabel = false;
        string? currentRunAnchor = null;
        // How many characters of the current word, counted from the next run, the line still takes before it ends at a dash.
        int? charactersToLineEnd = null;
        // The same for a word with East Asian text, whose marks and spaces are weighed across its runs.
        int? eastAsianLineEnd = null;
        bool fitsEastAsianLines = purpose == RichWrapPurpose.Layout && effectiveRuns.Any(candidate =>
            candidate.LineBreakRules is { } rules && (rules.BreaksAroundMarks || (rules.Punctuation & EastAsianLineFits) != PdfPunctuationFit.None));
        double CurrentRunLineBoxSize(double size) => ResolveScriptLineBoxSize(size, currentRunScriptLineBox, lineSpacing);
        bool currentRunTakesNoHeight = false;
        double RunLineHeight(double size) => !currentRunContributesDescent || currentRunTakesNoHeight ? 0D
            : lineSpacing?.FixedFontLeading.HasValue == true
                ? lineSpacing.GetFixedFontAdvance(size, IsFixedPitchFont(currentRunFont, currentRunNamedFont, options))
                : lineSpacing?.GetAdvance(size) ?? size * lineHeightRatio;
        double currentRunAscent = 0;
        double currentRunDescent = 0;
        double currentRunShift = 0D;
        var currentLineRaised = new RaisedTextExtent();
        double currentLineTextAscent = 0;
        double currentLineBodyTextAscent = 0;
        double currentLineTextDescent = 0;
        double currentLineInlineAscent = 0;
        double currentLineInlineDescent = 0;
        // What the inline objects themselves reach below the baseline, without the leading of their line.
        double currentLineInlineObjectDescent = 0;
        double currentRunObjectDescent = 0;
        bool currentRunIsInline = false;
        bool currentLineHasInline = false;
        global::OfficeIMO.OfficeColor? currentRunDecorationColor = null;
        OfficeTextFeatureSettings currentRunFeatureSettings = OfficeTextFeatureSettings.Default;
        double currentRunHorizontalTextScaling = 100D, currentRunCharacterSpacing = 0D;
        OfficeIMO.OfficeTextDecorationStyle currentRunUnderlineStyle = OfficeIMO.OfficeTextDecorationStyle.None;
        global::OfficeIMO.OfficeColor? currentRunUnderlineColor = null;
        OfficeIMO.OfficeTextDecorationStyle currentRunStrikethroughStyle = OfficeIMO.OfficeTextDecorationStyle.None;
        double currentRunDecorationFontSize = 0;
        double currentRunDecorationTextRise = 0;
        var currentFrame = ResolveCurrentFrame(0, completedHeight, CurrentFrameFitHeight(lineHeight, includeCurrentRun: false), 0, true, out _);
        double currentLineHeight = Math.Max(lineHeight, minimumLineHeight ?? 0) + (currentFrame?.Gap ?? 0);
        // The height that the row already has from its text on the other side of an object.
        double earlierIntervalsHeight = 0D;
        double tabPastLineEnd = 0D;
        int tabPastLineEndLine = -1;
        List<(bool Tab, bool Text, bool Nothing)>? tabsFollowedBy = null;
        int tabIndex = 0;
        double CurrentMaxWidth() => (currentFrame?.Width ?? (lines.Count == 1 ? firstLineWidthPts ?? maxWidthPts : maxWidthPts)) +
            (tabPastLineEndLine == lines.Count - 1 ? tabPastLineEnd : 0D);
        double CurrentLineOriginOffset() => currentFrame?.Origin ?? (lines.Count == 1 ? firstLineOriginOffsetPts ?? 0D : 0D);
        double MinimumLineWidth(IReadOnlyList<RichSeg> candidate, double naturalWidth) => compressWordSpaces
            ? naturalWidth - LineCompression(MeasureWordCompressionCapacity(candidate, options)) : naturalWidth;
        double LineCompression(double spaceCapacity) => EffectiveWordCompression(spaceCapacity, fixedCompression);
        double CompressionCandidateCapacity(RichSeg probe, IReadOnlyList<RichSeg>? continuation) {
            bool includeLeading = lines[lines.Count - 1].Count > 0 || preserveWhitespace || pendingLeadingIsTab;
            return MeasureWordCompressionCandidateCapacity(lines[lines.Count - 1],
                includeLeading ? pendingSpaceFragments : Array.Empty<PendingSpaceFragment>(),
                includeLeading ? pendingLeadingAdvance : 0D, includeLeading ? pendingLeadingSpaceCount : 0,
                pendingLeadingIsTab, pendingLeadingIsExpandable, includeLeading && pendingLeadingIsOrdinarySpace,
                pendingLeadingTabAlignment, probe, continuation, options);
        }
        double MinimumCandidateWidth(RichSeg? probe, IReadOnlyList<RichSeg>? continuation, double naturalWidth) =>
            compressWordSpaces ? naturalWidth - LineCompression(CompressionCandidateCapacity(probe!, continuation)) : naturalWidth;

        void RegisterLineHeight(double runFontSize) {
            double advance = RunLineHeight(runFontSize);
            // A larger run in a face with a smaller line box than the paragraph's font, such as a symbol, brings its own box.
            if (lineSpacing is { FontLineBoxMultiplier: double natural, Rule: OfficeLineSpacingRule.Multiple, LineGridPitch: null } && !currentRunIsInline &&
                currentRunAscent + currentRunDescent > 0D)
                advance = Math.Min(advance, (currentRunAscent + currentRunDescent) * lineSpacing.MultipleValue!.Value / natural);
            currentLineHeight = Math.Max(currentLineHeight, advance + (currentFrame?.Gap ?? 0));
            RegisterTallFaceHeight(runFontSize);
            RegisterLineMetrics();
        }

        // Without explicit spacing a line advances by its size times the paragraph leading, and its baseline sits
        // below the tallest ascent. A face that is taller than both that advance and the paragraph font (Arabic,
        // Devanagari) would then run into the spacing below and touch the next paragraph, so the line also holds
        // its ink plus the gap the paragraph font leaves under its own ink.
        void RegisterTallFaceHeight(double runFontSize) {
            if (lineSpacing != null || currentRunIsInline || !currentRunContributesDescent || runFontSize <= 0D) return;
            double ink = currentRunAscent + currentRunDescent;
            double advance = RunLineHeight(runFontSize);
            double baseInk = baseFaceRatio * runFontSize;
            if (ink <= advance || ink <= baseInk) return;
            currentLineTallFaceHeight = Math.Max(currentLineTallFaceHeight, ink + Math.Max(0D, advance - baseInk));
        }

        void RegisterLineMetrics() {
            if (lineSpacing?.IsExact == true) return;
            if (currentRunIsInline) {
                currentLineInlineAscent = Math.Max(currentLineInlineAscent, currentRunAscent);
                currentLineInlineDescent = Math.Max(currentLineInlineDescent, currentRunDescent);
                currentLineInlineObjectDescent = Math.Max(currentLineInlineObjectDescent, currentRunObjectDescent);
            } else {
                currentLineRaised.Add(currentRunAscent, currentRunDescent, currentRunShift, lineSpacing);
                currentLineTextAscent = Math.Max(currentLineTextAscent, currentRunAscent);
                currentLineTextDescent = Math.Max(currentLineTextDescent, currentRunDescent);
                if (currentRunContributesDescent)
                    currentLineBodyTextAscent = Math.Max(currentLineBodyTextAscent, currentRunAscent);
            }
            currentLineHasInline |= currentRunIsInline;
            currentLineHeight = Math.Max(currentLineHeight,
                CombinedContentHeight(0, includeCurrentRun: false) + (currentFrame?.Gap ?? 0));
        }

        double SourceTabAdvance(RichSeg tab) => tab.ContributesLineBoxDescent
            ? lineSpacing?.GetAdvance(tab.FontSize) ?? tab.FontSize * lineHeightRatio : 0D;

        void RegisterRetainedTabLeaderMetrics(RichSeg tab) {
            if (!HasPaintedRichTabLeader(tab, options)) return;
            GetRichRunLineMetrics(tab.Font, tab.NamedFont, tab.FontSize, tab.Baseline,
                options, lineSpacing, out double ascent, out double descent);
            if (!tab.ContributesLineBoxDescent) descent = 0D;
            if (lineSpacing?.IsExact != true) {
                currentLineTextAscent = Math.Max(currentLineTextAscent, ascent);
                currentLineTextDescent = Math.Max(currentLineTextDescent, descent);
                if (tab.ContributesLineBoxDescent)
                    currentLineBodyTextAscent = Math.Max(currentLineBodyTextAscent, ascent);
            }
            double advance = SourceTabAdvance(tab);
            currentLineHeight = Math.Max(currentLineHeight,
                Math.Max(advance, CombinedContentHeight(0D, includeCurrentRun: false)) + (currentFrame?.Gap ?? 0D));
        }

        void AppendRetainedSpaceFragments(ref double advance, bool clipped = false) {
            if (pendingSpaceFragments.Count > 0 && pendingSpaceFragments[0].Style.LeadingIsTab) {
                PendingSpaceFragment first = pendingSpaceFragments[0];
                bool consumeAll = Math.Abs(advance - pendingSpaceFragments.TotalAdvance) <= 0.001D;
                double prefix = consumeAll ? first.Advance : Math.Min(first.Advance, advance);
                // A preserved tab can be clipped at the line edge. Admit the
                // source font only for the prefix that will actually paint here.
                double followingSpaces = pendingSpaceFragments.TotalAdvance - first.Advance;
                RichSeg prepared = PrepareRetainedTabFrame(first.Style.WithLeadingAdvance(prefix),
                    pendingBufferedTabFollowingWidth, pendingBufferedTabSpaceWidth,
                    field: pendingBufferedTabField, followingSpaces: followingSpaces,
                    clipToCurrentFrame: clipped, maximumAdvance: prefix, followingContentHeight: pendingBufferedTabContentHeight);
                double delta = prepared.LeadingAdvance - prefix;
                pendingSpaceFragments[0] = new PendingSpaceFragment(
                    prepared.WithLeadingAdvance(first.Advance + delta));
                advance += delta;
            }
            // Frame preparation can move the tab. Resolve the destination only
            // after it completes, then append the fragments to it directly.
            List<RichSeg> destination = lines[lines.Count - 1];
            int firstAppended = destination.Count;
            ConsumePreservedSpaceFragments(pendingSpaceFragments, advance, destination);
            for (int index = firstAppended; index < destination.Count; index++) RegisterRetainedTabLeaderMetrics(destination[index]);
            lineWidth += advance;
        }
        RichSeg PrepareRetainedTabFrame(RichSeg tab, double followingWidth = 0D,
            double? spaceWidth = null, string followingText = "", PdfStandardFont? followingFont = null,
            double? followingSize = null, OfficeTextBaseline? followingBaseline = null,
            RichTabFieldMeasurement? field = null, double followingSpaces = 0D,
            bool clipToCurrentFrame = false, double? maximumAdvance = null, double followingContentHeight = 0D) {
            double PaintableAdvance(RichSeg candidate) => clipToCurrentFrame
                ? Math.Min(candidate.LeadingAdvance, Math.Min(maximumAdvance ?? double.MaxValue,
                    Math.Max(0D, CurrentMaxWidth() - lineWidth))) : candidate.LeadingAdvance;
            bool HasLeaderInk() => HasPaintedRichTabLeader(tab.WithLeadingAdvance(PaintableAdvance(tab)), options);
            if (!HasLeaderInk()) return tab;
            bool useSourceFont = !followingFont.HasValue;
            PdfStandardFont measuredFont = followingFont ?? tab.Font;
            double measuredSize = followingSize ?? tab.FontSize;
            OfficeTextBaseline measuredBaseline = followingBaseline ?? tab.Baseline;
            PdfNamedFontFace? measuredNamedFont = useSourceFont ? tab.NamedFont : currentRunNamedFont;
            OfficeTextFeatureSettings measuredFeatures = useSourceFont ? tab.FeatureSettings : currentRunFeatureSettings;
            double measuredScaling = useSourceFont ? tab.HorizontalTextScaling : currentRunHorizontalTextScaling;
            double measuredTracking = useSourceFont ? tab.CharacterSpacing : currentRunCharacterSpacing;
            double measuredSpace = spaceWidth ?? MeasureRichText(" ", tab.Font, tab.NamedFont,
                tab.FontSize, tab.Baseline, options, tab.FeatureSettings, tab.HorizontalTextScaling,
                tab.CharacterSpacing, tab.TextDirection, tab.FontMetricScale);
            int originalLine = lines.Count - 1;
            double originalWidth = CurrentMaxWidth(), originalOrigin = CurrentLineOriginOffset();
            double originalHeight = currentLineHeight - (currentFrame?.Gap ?? 0D);
            void PrepareSourceFrame(double minimumWidth) {
                // Admit the prospective source leader together with the following
                // content, without committing either contribution to this line.
                PrepareLineFrame(Math.Max(SourceTabAdvance(tab), followingContentHeight), minimumWidth,
                    includeCurrentRun: followingContentHeight > 0D, sourceTab: tab);
            }
            PrepareSourceFrame(PaintableAdvance(tab) + followingSpaces + followingWidth);
            if ((lineLayout == null && rowComposition == null) || originalLine == lines.Count - 1 &&
                Math.Abs(originalWidth - CurrentMaxWidth()) <= 0.001D &&
                Math.Abs(originalOrigin - CurrentLineOriginOffset()) <= 0.001D)
                return maximumAdvance.HasValue ? tab.WithLeadingAdvance(PaintableAdvance(tab)) : tab;

            PdfTabStop? stop = tab.LeadingTabStop;
            int stopLine = originalLine;
            double selectedWidth = followingWidth;
            void ResolveTabInCurrentFrame() {
                if (stopLine != lines.Count - 1) {
                    stop = ResolveRelativeTabStop(tab.SourceTabRun ?? pendingRelativeTabRun) ?? ResolveNextExplicitTabStop();
                    stopLine = lines.Count - 1;
                }
                PdfTabAlignment alignment = stop?.Alignment ?? tab.LeadingTabAlignment;
                PdfTabLeaderStyle leader = stop?.Leader ?? tab.LeadingTabLeader;
                selectedWidth = field != null && AlignsCompleteTabField(alignment) ? field.Width : followingWidth;
                double advance = CalculateTabAdvance(lineWidth, followingSpaces + selectedWidth, measuredSpace,
                    alignment, tabStopWidth, followingText, measuredFont, measuredSize, measuredBaseline,
                    options, CurrentMaxWidth(), stop, CurrentLineOriginOffset(), measuredNamedFont,
                    measuredFeatures, measuredScaling, measuredTracking,
                    decimalAnchorWidthOverride: ResolveRichDecimalTabAnchor(field, alignment, stop, options, followingSpaces),
                    defaultTabCursor: DefaultTabCursor());
                tab = CreatePreservedTabFragment(tab, advance, stop, alignment, leader);
            }
            void RestoreGeometryHeight() => currentLineHeight = Math.Max(
                originalLine == lines.Count - 1 ? originalHeight : lineHeight,
                minimumLineHeight ?? 0D) + (currentFrame?.Gap ?? 0D);

            ResolveTabInCurrentFrame();
            if (!HasLeaderInk()) {
                RestoreGeometryHeight();
                PrepareLineFrame(followingContentHeight, PaintableAdvance(tab) + followingSpaces + selectedWidth, includeCurrentRun: followingContentHeight > 0D);
                ResolveTabInCurrentFrame();
                if (HasLeaderInk()) {
                    // The smaller box restored the old origin and made the leader
                    // visible again. A width-only exclusion callback cannot require
                    // that origin: a72pt span still fits to the right of a left float
                    // whose origin is100pt. Preserve the admitted painted tab in the
                    // full paragraph interval, using the existing below-float policy.
                    double clearWidth = lines.Count == 1 ? firstLineWidthPts ?? maxWidthPts : maxWidthPts;
                    PrepareSourceFrame(clearWidth);
                    ResolveTabInCurrentFrame();
                    if (!HasLeaderInk()) {
                        // A newly selected stop can explicitly remove the leader.
                        RestoreGeometryHeight();
                        PrepareLineFrame(followingContentHeight, clearWidth, includeCurrentRun: followingContentHeight > 0D);
                        ResolveTabInCurrentFrame();
                    }
                }
            }
            return maximumAdvance.HasValue ? tab.WithLeadingAdvance(PaintableAdvance(tab)) : tab;
        }
        // Words stay whole while the line would end within the hyphenation zone, or after enough hyphenated lines in a row.
        PdfTextHyphenation? LineEndHyphenation() {
            if (currentRunHyphenation == null) return null;
            // The space before the word would hang at the line end, so it is part of what the line leaves empty.
            double lineEnd = lineWidth;
            List<RichSeg> line = lines[lines.Count - 1];
            for (int index = line.Count - 1; index >= 0 && line[index] is { Text.Length: 0, InlineElement: null, LeadingSpace: true, LeadingIsTab: false } space; index--)
                lineEnd -= space.LeadingAdvance;
            if (CurrentMaxWidth() - lineEnd + HyphenationCompression(null) <= currentRunHyphenation.Zone) return null;
            int consecutive = 0;
            for (int index = lines.Count - 2; currentRunHyphenation.ConsecutiveLimit > 0 && index >= 0 && lines[index].Count > 0 &&
                lines[index][lines[index].Count - 1].EndsWithAddedHyphen; index--) {
                if (++consecutive >= currentRunHyphenation.ConsecutiveLimit) return null;
            }
            return currentRunHyphenation;
        }

        // The document's hyphenation limits apply to each line; the caller's own callback has none and plans a whole word at once.
        bool HyphenatesByLine() => currentRunHyphenation != null && options?.TextHyphenationCallbackSnapshot == null;

        // The rest of a word wider than its line is laid out as the next word: it can still be wider than the next line.
        int ResumeWord(string text, string wordStart, int tokenStart, int consumed) {
            oversizedWordContinuation = false;
            int next = tokenStart + consumed;
            // After an authored hyphen the next part is a word of its own.
            if (!char.IsPunctuation(text[next - 1])) resumedWordStart = text.Substring(tokenStart - wordStart.Length, wordStart.Length + consumed);
            return next;
        }

        // The spaces of a justified line shrink for part of a word as they do for a whole one.
        double HyphenationCompression(RichSeg? probe) => currentRunHyphenation == null || !compressWordSpaces ? 0D
            : LineCompression(probe == null ? MeasureWordCompressionCapacity(lines[lines.Count - 1], options) : CompressionCandidateCapacity(probe, null));

        // The part of a word up to its own hyphen or dash is weighed like a whole word: the spaces of a justified line shrink
        // to take it unless ending the line one break earlier stretches them less.
        double DashBreakCompression(RichSeg? probe, double available, bool continuesWord, Func<double, (int Consumed, double Width)> findBreak) {
            if (probe != null && FitsPunctuation(probe.Text)) return 0D;
            if (currentRunHyphenation != null) return HyphenationCompression(probe);
            if (!compressWordSpaces || !preserveWhitespace || probe == null || available <= 0D && !continuesWord || wordJustificationMode != PdfJustificationMode.Words) return 0D;
            double capacity = CompressionCandidateCapacity(probe, null), compression = LineCompression(capacity);
            if (compression <= 0D) return 0D;
            (int naturalBreak, double naturalWidth) = findBreak(available);
            (int compressedBreak, double compressedWidth) = findBreak(available + compression);
            if (compressedBreak <= naturalBreak) return 0D;
            // The line already holds the start of the word, so it has to reach a place where the word can end it.
            if (lineLayout != null || fixedCompression > 0D || naturalBreak == 0 && continuesWord) return compression;
            List<RichSeg> line = lines[lines.Count - 1];
            double space = 0D;
            double preferred = line.Skip(WordCompressionStart(line)).Sum(WordPreferredExpansionCapacity);
            if (naturalBreak > 0) {
                if (pendingLeadingSeparator && pendingLeadingIsOrdinarySpace && !pendingLeadingIsTab) preferred += pendingLeadingAdvance / 2D;
            } else {
                // Ending the line at the space before the word leaves that space out of it.
                if (pendingLeadingSeparator) space = pendingLeadingAdvance;
                for (int index = line.Count - 1; index >= 0 && line[index] is { Text.Length: 0, InlineElement: null, LeadingSpace: true, LeadingIsTab: false } trailing; index--) {
                    space += trailing.LeadingAdvance;
                    preferred -= WordPreferredExpansionCapacity(trailing);
                }
            }
            return line.Any(segment => segment.Text.Length > 0) && PreferExpansion(available - naturalWidth + space, preferred,
                compressedWidth - available, capacity) ? 0D : compression;
        }

        // Whether a line whose spaces could shrink to take a whole word ends at a dash inside the word instead, because
        // stretching the line from there is the smaller change. Each dash is weighed in turn, like the end of a word.
        // Returns the length of the word's part on this line, or null for the whole word.
        int? FindPreferredDash(RichSeg probe, double available, double wordWidth, double capacity, Func<double, (int Consumed, double Width)> findBreak) {
            (int consumed, double width) = findBreak(available);
            if (consumed == 0) {
                double compression = DashBreakCompression(probe, available, continuesWord: false, findBreak);
                return compression > 0D ? findBreak(available + compression).Consumed : null;
            }
            List<RichSeg> line = lines[lines.Count - 1];
            double preferred = line.Skip(WordCompressionStart(line)).Sum(WordPreferredExpansionCapacity) + pendingLeadingAdvance / 2D;
            return PreferExpansion(available - width, preferred, wordWidth - available, capacity) ? consumed : null;
        }

        // Whether the marks of the current run's text can make room at the line end.
        bool FitsPunctuation(string text) => purpose == RichWrapPurpose.Layout && options != null && text.Length > 0 &&
            CurrentPunctuation() is var punctuation && punctuation != PdfPunctuationFit.None &&
            (wordJustificationMode.HasValue || punctuation.HasFlag(PdfPunctuationFit.AnyAlignment)) &&
            (text.Any(character => IsEastAsianText(character) || IsCompressibleMark(character)) || EndsWithEastAsianWord(lines[lines.Count - 1]));

        // Latin text goes by the East Asian text it follows without a space.
        PdfPunctuationFit CurrentPunctuation() => ((currentRunBreakRules?.Punctuation ?? PdfPunctuationFit.None) | (PrecedingBreakRules()?.Punctuation ?? PdfPunctuationFit.None)) &
            (PdfPunctuationFit.Hangs | PdfPunctuationFit.Compresses | PdfPunctuationFit.AnyAlignment | PdfPunctuationFit.Gaps);

        bool EndsWithEastAsianWord(List<RichSeg> line) => !pendingLeadingSeparator && GetUnfinishedWord(line).Any(IsEastAsianText);

        // An older layout that squeezes its spaces adds words until the line is full without weighing how far it would stretch.
        bool WeighsExpansion() => currentRunBreakRules?.Punctuation.HasFlag(PdfPunctuationFit.Spaces) != true;

        // Normal lines are short. Fall back to the ordinary word break for repeatedly refitted long lines.
        long fittingWork = 4096L + 32L * effectiveRuns.Count;
        bool simplifiedFit = false;
        bool TryFitPunctuation(int count) {
            if ((fittingWork -= count) >= 0) return true;
            if (!simplifiedFit) {
                options?.AddLayoutDiagnostic("punctuation-fit-simplified", "Paragraph",
                    "An unusually long line uses ordinary spacing instead of punctuation compression.", PdfLayoutDiagnosticKind.SimplifiedContent, lossKind: OfficeConversionLossKind.None);
                simplifiedFit = true;
            }
            return false;
        }

        Func<string, double> PunctuationFitMeasure(string text, bool startsLine, Func<string, double> measure) {
            if (!startsLine && !TryFitPunctuation(lines[lines.Count - 1].Count)) return measure;
            RichSeg style = CreateRunKerningProbe(text.Substring(0, 1), currentTextRun!, baseFont, fontSize, options);
            List<RichSeg> line = lines[lines.Count - 1];
            PdfPunctuationFit punctuation = CurrentPunctuation(), run = currentRunBreakRules?.Punctuation ?? PdfPunctuationFit.None;
            PunctuationRoom room = startsLine ? default : MeasurePunctuationRoom(line, text, lines.Count - 1 == runStartLine ? runStartSegment : 0, run, punctuation, compressWordSpaces, options!)
                with { EndsWithCharacter = !pendingLeadingSeparator && EndsWithCharacter(line, line.Count) };
            // Marks give up width and hang by the rules of their own run.
            punctuation &= run | ~(PdfPunctuationFit.Compresses | PdfPunctuationFit.Hangs);
            return part => MeasurePunctuationFit(part, style, punctuation, room, measure, options!);
        }

        bool FitsPunctuationOnLine(List<RichSeg> line) => purpose == RichWrapPurpose.Layout &&
            line.Any(segment => segment.LineBreakRules?.Punctuation.HasFlag(PdfPunctuationFit.AnyAlignment) == true);

        bool IsRuledSpace(RichSeg space) => options?.RulesEndingSpaces == true && (space.LeadingUnderlineStyle != OfficeIMO.OfficeTextDecorationStyle.None ||
            space.LeadingStrikethroughStyle != OfficeIMO.OfficeTextDecorationStyle.None);

        // The spaces after the last text of the paragraph or before a line break, up to the end of the line.
        List<RichSeg>? TakeEndingSpaces() {
            if (options?.RulesEndingSpaces != true || pendingLeadingIsTab || !pendingSpaceFragments.Any(fragment => IsRuledSpace(fragment.Style))) return null;
            var spaces = new List<RichSeg>();
            double room = CurrentMaxWidth() - lineWidth;
            foreach (PendingSpaceFragment fragment in pendingSpaceFragments) {
                double advance = Math.Min(fragment.Advance, room);
                if (advance <= 0D) break;
                room -= advance;
                if (!fragment.Style.LeadingIsTab) spaces.Add(fragment.Style.WithLeadingAdvance(advance));
            }
            return spaces;
        }

        // A tab before those spaces goes on the line and leaves none of them pending, so they are taken first.
        List<RichSeg>? EndLineAtSpaces() {
            List<RichSeg>? spaces = TakeEndingSpaces();
            CommitPendingTab();
            return spaces;
        }

        // A line of pictures that ends because the next word or picture does not fit has no text or paragraph mark to give it their leading.
        // Its spaces add no descent.
        void SizeWrappedPictureLine(RichSeg? endingSpace) {
            if (lineSpacing is not { FontLineBoxMultiplier: not null, Rule: OfficeLineSpacingRule.Multiple, LineGridPitch: null }) return;
            List<RichSeg> line = lines[lines.Count - 1];
            double leading = 0D;
            bool ownLeading = false;
            foreach (RichSeg segment in line) {
                if (segment.InlineElement is not PdfInlineImage { EquationText: null, EquationSource: null } picture) return;
                ownLeading |= picture.LeadingWhenWrapped.HasValue;
                leading = Math.Max(leading, picture.LeadingWhenWrapped ?? 0D);
            }
            if (line.Count == 0) return;
            if (!ownLeading && endingSpace != null)
                leading = ResolvePictureLineMarkLeading(endingSpace.Font, endingSpace.NamedFont, endingSpace.FontSize, options, lineSpacing);
            currentLineHeight = Math.Max(earlierIntervalsHeight, Math.Max(lineHeight, currentLineInlineAscent + currentLineInlineObjectDescent + leading) + (currentFrame?.Gap ?? 0D));
        }

        // Before Word 2013 the spaces after a picture that reaches past the line's end start the next line.
        bool StartsLineAfterOverflowingPicture() => preserveWhitespace && pendingLeadingAdvance <= 0D && lineWidth > CurrentMaxWidth() + RichTextWidthTolerance &&
            lineSpacing?.FontLineBoxMultiplier != null && lines[lines.Count - 1].LastOrDefault()?.InlineElement is
                PdfInlineImage { AllowFrameOverflow: true, LeadingWhenWrapped: null, EquationText: null, EquationSource: null };

        // Spaces that an object wider than the rest of the line leaves alone on it take the height of their own font, not the paragraph's.
        void SizeLineBySpaces() {
            var run = (currentRunAscent, currentRunDescent, currentRunContributesDescent, currentRunShift, currentRunIsInline);
            foreach (PendingSpaceFragment fragment in pendingSpaceFragments) {
                RichSeg space = fragment.Style;
                if (space.LeadingIsTab) continue;
                GetRichRunLineMetrics(space.Font, space.NamedFont, space.FontSize, space.Baseline, options, lineSpacing, out currentRunAscent, out currentRunDescent, space.ScriptLineBox);
                (currentRunContributesDescent, currentRunShift, currentRunIsInline) = (true, space.BaselineShift - space.ScriptLineBox.Rise, false);
                lines[lines.Count - 1].Add(new RichSeg(string.Empty, space.Bold, space.Italic, false, false, null, null, null, null, null, space.Font, space.FontSize,
                    space.Baseline, 0D, namedFont: space.NamedFont, isLineBoxStrut: true, baselineShift: space.BaselineShift, scriptLineBox: space.ScriptLineBox));
                RegisterLineHeight(space.FontSize);
            }
            (currentRunAscent, currentRunDescent, currentRunContributesDescent, currentRunShift, currentRunIsInline) = run;
        }

        // Ends a line before a word, whose spaces stay behind.
        void EndLineBeforeWord(List<RichSeg> line) {
            RichSeg? endingSpace = PendingSeparatorStyle();
            if (pendingLeadingAdvance > 0D) {
                MarkRichLineTextSeparator(line, PendingSeparatorStyle());
            }

            if (whitespaceMode == PdfTextWhitespaceMode.Preserve) {
                // Trailing spaces do not participate in the previous line's
                // alignment or justification after its following word wraps.
                RichSeg? trailingSpace = null;
                List<RichSeg>? endingSpaces = null;
                while (line.Count > 0 && line[line.Count - 1] is RichSeg trailing
                       && trailing.Text.Length == 0 && trailing.InlineElement == null
                       && trailing.LeadingSpace && !trailing.LeadingIsTab) {
                    trailingSpace = trailing;
                    endingSpace = trailing;
                    (endingSpaces ??= new List<RichSeg>()).Insert(0, trailing);
                    line.RemoveAt(line.Count - 1);
                }
                // The line-ending space keeps the formatting of its own run, as in Word.
                // A line that ends between two runs of one word has none.
                if (trailingSpace != null || pendingLeadingSeparator) MarkRichLineTextSeparator(line, trailingSpace ?? PendingSeparatorStyle());
                if (endingSpaces?.Any(IsRuledSpace) == true && line.Count > 0) line[line.Count - 1].EndingSpaces = endingSpaces;
            }
            StartNewLine(endingSpace: endingSpace);
        }

        // Where the line ends in the rest of a word with East Asian text, when every run of it is known and the word follows Word's rules.
        int? PlanEastAsianLineEnd(string token, IReadOnlyList<RichSeg>? following, double leading, double boundary, bool startsWord) {
            if (!fitsEastAsianLines || options?.BreaksBetweenIdeographs != true || !followsWordLines || pendingLeadingIsTab || currentRunHyphenation != null) return null;
            List<RichSeg> line = lines[lines.Count - 1];
            RichSeg first = CreateRunKerningProbe(token, currentTextRun!, baseFont, fontSize, options);
            first.LineBreakRules = currentRunBreakRules;
            var parts = new List<RichSeg> { first };
            if (following != null) parts.AddRange(following);
            if (!TryFitPunctuation(line.Count)) return null;
            if (!parts.Concat(line).Any(part => part.Text.Any(IsEastAsianText))) return null;
            bool hasText = HasLineText(line);
            string unfinished = startsWord ? string.Empty : GetUnfinishedWord(line);
            PunctuationRoom room = !hasText ? default : MeasurePunctuationRoom(line, startsWord ? " " : token, lines.Count - 1 == runStartLine ? runStartSegment : line.Count,
                currentRunBreakRules?.Punctuation ?? PdfPunctuationFit.None, currentRunBreakRules?.Punctuation ?? PdfPunctuationFit.None, compressWordSpaces, options)
                with { EndsWithCharacter = !startsWord && EndsWithCharacter(line, line.Count) };
            PunctuationRoom leadingRoom = default;
            foreach (PendingSpaceFragment fragment in pendingSpaceFragments) {
                RichSeg space = fragment.Style.WithLeadingAdvance(fragment.Advance);
                leadingRoom = new PunctuationRoom(leadingRoom.Compression + (compressWordSpaces ? WordCompressionCapacity(space, options) : 0D),
                    leadingRoom.Expansion + WordPreferredExpansionCapacity(space));
            }
            bool endsBefore = hasText && (startsWord || unfinished.Length > 0 &&
                StartsAtLineEndBreak(unfinished, token, options, PrecedingBreakRules(), currentRunBreakRules, cancellationToken));
            return FindEastAsianLineEnd(parts, new EastAsianLineStart(line, room, CurrentMaxWidth() + RichTextWidthTolerance - lineWidth - leading - boundary, leading,
                leadingRoom, unfinished, endsBefore, wordJustificationMode.HasValue), PrecedingBreakRules(), runKerning, options, cancellationToken);
        }

        PdfTextLineBreakRules? PrecedingBreakRules() => lines[lines.Count - 1] is { Count: > 0 } line ? line[line.Count - 1].LineBreakRules : null;

        // Marks where the run just wrapped starts and gives its segments its hyphenation, line break rules and stated direction.
        void RetainRunProvenance() {
            if (PdfTextRun.HasLayoutAnchorEdges(currentRunAnchor)) KeepRunAnchorEdges();
            if (options?.TextPlacement is { RunBlocks: true } && currentTextRun is { Text.Length: > PdfTextPlacement.RunBlockLength } run) MarkRunBlocks(run.Text);
            bool started = false;
            for (int line = runStartLine; line < lines.Count; line++) {
                for (int index = line == runStartLine ? runStartSegment : 0; index < lines[line].Count; index++) {
                    RichSeg segment = lines[line][index];
                    if (!started) segment.StartsRun = started = true;
                    if (currentRunHyphenation == null && currentRunBreakRules == null && currentRunEffects == null && currentRunEmbedding == null && !currentRunIsLabel) return;
                    // White space carries its own run's effects, which can be those of the run before.
                    if (segment.Text.Length > 0) segment.Effects = currentRunEffects;
                    segment.Hyphenation ??= currentRunHyphenation;
                    segment.Embedding ??= currentRunEmbedding;
                    segment.IsLabel |= currentRunIsLabel;
                    segment.LineBreakRules ??= currentRunBreakRules;
                }
            }
        }

        // Finds the segments in which the next blocks of a long run start, following the run's text from segment to segment.
        void MarkRunBlocks(string text) {
            int position = 0, block = PdfTextPlacement.RunBlockLength;
            for (int line = runStartLine; line < lines.Count; line++) {
                for (int index = line == runStartLine ? runStartSegment : 0; index < lines[line].Count; index++) {
                    RichSeg segment = lines[line][index];
                    if (segment.Text.Length == 0) continue;
                    while (position < text.Length && char.IsWhiteSpace(text[position])) position++;
                    // Text that is not painted as it was written has no known place in the run.
                    if (string.CompareOrdinal(text, position, segment.Text, 0, segment.Text.Length) != 0) return;
                    int end = position + segment.Text.Length;
                    if (block < end) {
                        segment.BlockStart = block - position;
                        while (block < end) block += PdfTextPlacement.RunBlockLength;
                    }
                    position = end;
                }
            }
        }

        // What an anchor marks at the start or the end of its run stays with the first or the last piece of a run that wraps.
        void KeepRunAnchorEdges() {
            // A space of the run before can be among them; it keeps its own anchor.
            var pieces = lines.Skip(runStartLine).SelectMany((line, index) => index == 0 ? line.Skip(runStartSegment) : line)
                .Where(segment => segment.LayoutAnchor == currentRunAnchor).ToList();
            // A space at the end of a line can still go, so the last word keeps what marks the end as well.
            int first = pieces.FindIndex(HasContent), last = pieces.FindLastIndex(HasContent);
            if (first < 0) return;
            for (int index = 0; index < pieces.Count; index++)
                pieces[index].LayoutAnchor = PdfTextRun.KeepLayoutAnchorEdges(pieces[index].LayoutAnchor, index <= first, index >= last);

            static bool HasContent(RichSeg segment) => segment.Text.Length > 0 || segment.InlineElement != null;
        }

        // The run whose optional hyphen ends the line draws the hyphen, also when the word goes on in another run.
        void ShowOptionalHyphen(List<RichSeg> line) {
            if (options == null || line.Count == 0) return;
            RichSeg last = line[line.Count - 1];
            if (last.EndsWithHardBreak || last.EndsWithTextSeparator || last.InlineElement != null || last.Text.Length == 0 ||
                last.Text[last.Text.Length - 1] != PdfTextLineBreakRules.OptionalHyphen) return;
            RichSeg hyphenated = last.WithBidiPaintSlice(last.Text + "-", start: 0, last: true, options);
            // A part of a word that fills the line by itself leaves no room for the hyphen, and Word shows none there.
            if (lineWidth + hyphenated.MeasuredWidth - last.MeasuredWidth > CurrentMaxWidth() + RichTextWidthTolerance &&
                line.All(segment => !segment.LeadingSpace && !segment.Text.Any(IsEastAsianText))) return;
            line[line.Count - 1] = hyphenated;
            line[line.Count - 1].EndsWithAddedHyphen = true;
        }

        void StartNewLine(bool forceRow = false, RichSeg? endingSpace = null) {
            if (!forceRow) SizeWrappedPictureLine(endingSpace);
            ShowOptionalHyphen(lines[lines.Count - 1]);
            bool sameRow = rowComposition?.TryContinue(lines.Count, forceRow) == true;
            if ((rowComposition?.RowIndex ?? lines.Count) >= MaximumTextLayoutLines)
                throw new System.IO.InvalidDataException("PDF paragraph layout exceeds the 100,000-line limit.");
            BindRichLineBarTabs((RichLine)lines[lines.Count - 1], barTabStops, CurrentLineOriginOffset(),
                currentLineHeight - (currentFrame?.Gap ?? 0D));
            admittedLineWidths.Add(CurrentMaxWidth());
            heights.Add(sameRow ? 0D : currentLineHeight);
            earlierIntervalsHeight = sameRow ? currentLineHeight : 0D;
            if (!sameRow) completedHeight += currentLineHeight;
            // Lines of one paragraph carry similar segment counts; sizing from the last skips regrowing each line.
            lines.Add(new RichLine(lines[lines.Count - 1].Count));
            lineWidth = 0;
            if (!sameRow) {
                currentLineTextAscent = 0;
                currentLineRaised = default;
                currentLineBodyTextAscent = 0;
                currentLineTextDescent = 0;
                currentLineInlineAscent = 0;
                currentLineInlineDescent = 0;
                currentLineInlineObjectDescent = 0;
                currentLineHasInline = false;
                currentLineTallFaceHeight = 0D;
                currentContentHeight = lineHeight;
            }
            currentFrame = ResolveCurrentFrame(lines.Count - 1, completedHeight,
                CurrentFrameFitHeight(currentContentHeight, includeCurrentRun: false), 0, true, out _);
            double nextHeight = Math.Max(currentContentHeight, minimumLineHeight ?? 0) + (currentFrame?.Gap ?? 0);
            currentLineHeight = sameRow ? Math.Max(currentLineHeight, nextHeight) : nextHeight;
            currentMinimumWidth = 0;
            nextExplicitTabStopIndex = 0;
        }

        void PrepareLineFrame(double contentHeight, double minimumWidth = 0, bool includeCurrentRun = true, RichSeg? sourceTab = null) {
            if (lineLayout == null && rowComposition == null) return;
            if (lineSpacing?.IsExact == true) contentHeight = lineHeight;
            double incomingContentHeight = contentHeight;
            contentHeight = CombinedContentHeight(contentHeight, includeCurrentRun, sourceTab);
            double oldHeight = currentLineHeight - (currentFrame?.Gap ?? 0);
            var oldFrame = currentFrame;
            double height = lines[lines.Count - 1].Count == 0 ? Math.Max(lineHeight, contentHeight) : Math.Max(oldHeight, contentHeight);
            double requiredWidth = Math.Max(currentMinimumWidth, minimumWidth);
            var frame = ResolveCurrentFrame(lines.Count - 1, completedHeight,
                CurrentFrameFitHeight(height, includeCurrentRun, sourceTab), requiredWidth,
                lines[lines.Count - 1].Count == 0, out bool invalidated)!.Value;
            bool admittedContentDoesNotFit = lines[lines.Count - 1].Count > 0 &&
                (MinimumLineWidth(lines[lines.Count - 1], lineWidth) > frame.Width + 0.001 || minimumWidth > 0 && frame.Gap > (oldFrame?.Gap ?? 0) + 0.001);
            if (invalidated || admittedContentDoesNotFit) {
                // Re-resolve the accepted row so a rejected probe cannot move it to the next page.
                ResolveCurrentFrame(lines.Count - 1, completedHeight, CurrentFrameFitHeight(oldHeight, includeCurrentRun: false), currentMinimumWidth, false, out _);
                currentFrame = oldFrame;
                StartNewLine(forceRow: invalidated);
                contentHeight = CombinedContentHeight(incomingContentHeight, includeCurrentRun, sourceTab);
                height = Math.Max(lineHeight, contentHeight);
                requiredWidth = minimumWidth;
                frame = ResolveCurrentFrame(lines.Count - 1, completedHeight, CurrentFrameFitHeight(height, includeCurrentRun, sourceTab), requiredWidth, true, out invalidated)!.Value;
                if (invalidated) {
                    // The incoming run can also invalidate a second interval on the accepted row.
                    ResolveCurrentFrame(lines.Count - 1, completedHeight,
                        CurrentFrameFitHeight(currentLineHeight - (currentFrame?.Gap ?? 0), includeCurrentRun: false),
                        currentMinimumWidth, true, out _);
                    StartNewLine(forceRow: true);
                    contentHeight = CombinedContentHeight(incomingContentHeight, includeCurrentRun, sourceTab);
                    height = Math.Max(lineHeight, contentHeight);
                    frame = ResolveCurrentFrame(lines.Count - 1, completedHeight, CurrentFrameFitHeight(height, includeCurrentRun, sourceTab), requiredWidth, true, out _)!.Value;
                }
            }
            currentFrame = frame;
            currentMinimumWidth = requiredWidth;
            currentContentHeight = Math.Max(lineHeight, contentHeight);
            currentLineHeight = height + frame.Gap;
        }

        (double Ascent, double Descent, double BodyAscent) SourceTabFrameMetrics(RichSeg? sourceTab) {
            if (sourceTab == null) return default;
            GetRichRunLineMetrics(sourceTab.Font, sourceTab.NamedFont, sourceTab.FontSize, sourceTab.Baseline,
                options, lineSpacing, out double ascent, out double descent);
            return (ascent, sourceTab.ContributesLineBoxDescent ? descent : 0D,
                sourceTab.ContributesLineBoxDescent ? ascent : 0D);
        }

        double CombinedContentHeight(double contentHeight, bool includeCurrentRun = true, RichSeg? sourceTab = null) {
            if (lineSpacing?.IsExact == true) return contentHeight;
            bool hasInline = currentLineHasInline || includeCurrentRun && currentRunIsInline;
            double textAscent = Math.Max(currentLineTextAscent,
                includeCurrentRun && !currentRunIsInline ? currentRunAscent : 0);
            double textDescent = Math.Max(currentLineTextDescent,
                includeCurrentRun && !currentRunIsInline ? currentRunDescent : 0);
            double bodyAscent = Math.Max(currentLineBodyTextAscent,
                includeCurrentRun && !currentRunIsInline && currentRunContributesDescent ? currentRunAscent : 0);
            double inlineAscent = Math.Max(currentLineInlineAscent,
                includeCurrentRun && currentRunIsInline ? currentRunAscent : 0);
            double inlineDescent = Math.Max(currentLineInlineDescent,
                includeCurrentRun && currentRunIsInline ? currentRunDescent : 0);
            var tab = SourceTabFrameMetrics(sourceTab);
            RaisedTextExtent raised = currentLineRaised;
            if (includeCurrentRun && !currentRunIsInline) raised.Add(currentRunAscent, currentRunDescent, currentRunShift, lineSpacing);
            return Math.Max(lineSpacing == null ? currentLineTallFaceHeight : 0D, ResolveRichContentHeight(contentHeight, lineSpacing, Math.Max(textAscent, tab.Ascent), Math.Max(textDescent, tab.Descent),
                Math.Max(bodyAscent, tab.BodyAscent), inlineAscent, inlineDescent, hasInline, raised));
        }

        // Exclusions need the line's occupied box; completedHeight still carries
        // its full advance so subsequent baselines retain the authored spacing.
        double CurrentFrameFitHeight(double advance, bool includeCurrentRun = true, RichSeg? sourceTab = null) {
            if (lineSpacing?.FontLineBoxMultiplier is not double natural || lineSpacing.Rule != OfficeLineSpacingRule.Multiple)
                return advance;
            double textAscent = Math.Max(currentLineTextAscent, includeCurrentRun && !currentRunIsInline ? currentRunAscent : 0D);
            double bodyAscent = Math.Max(currentLineBodyTextAscent,
                includeCurrentRun && !currentRunIsInline && currentRunContributesDescent ? currentRunAscent : 0D);
            double textDescent = Math.Max(currentLineTextDescent, includeCurrentRun && !currentRunIsInline ? currentRunDescent : 0D);
            double inlineAscent = Math.Max(currentLineInlineAscent, includeCurrentRun && currentRunIsInline ? currentRunAscent : 0D);
            double inlineDescent = Math.Max(currentLineInlineDescent, includeCurrentRun && currentRunIsInline ? currentRunDescent : 0D);
            var tab = SourceTabFrameMetrics(sourceTab);
            textAscent = Math.Max(textAscent, tab.Ascent);
            textDescent = Math.Max(textDescent, tab.Descent);
            bodyAscent = Math.Max(bodyAscent, tab.BodyAscent);
            double ascent = Math.Max(textAscent, inlineAscent), descent = Math.Max(textDescent, inlineDescent);
            if (ascent == 0D && descent == 0D) {
                GetRichRunLineMetrics(baseFont, null, fontSize, OfficeTextBaseline.Normal, options, lineSpacing, out ascent, out descent);
                bodyAscent = ascent;
            }
            // Raised and lowered text reaches past the text box, as in the finished line.
            double extra = 0D;
            if (inlineAscent <= textAscent && inlineDescent <= textDescent) {
                RaisedTextExtent raised = currentLineRaised;
                if (includeCurrentRun && !currentRunIsInline) raised.Add(currentRunAscent, currentRunContributesDescent ? currentRunDescent : 0D, currentRunShift, lineSpacing);
                raised.Add(tab.Ascent, tab.Descent, 0D, lineSpacing);
                raised.AddInline(inlineAscent, inlineDescent);
                extra = raised.ExtraAscent(ascent) + raised.ExtraDescent(descent);
            }
            if (lineSpacing.LineGridPitch.HasValue)
                ascent += lineSpacing.GetGridBaselineExpansion(ascent + descent);
            else ascent = Math.Max(inlineAscent, ascent - bodyAscent * (1D - Math.Min(1D, lineSpacing.MultipleValue!.Value / natural)));
            return Math.Min(advance, Math.Max(0D, ascent + descent + extra));
        }

        // A tab at the end of a full line goes to the next line, unless a stop past the line's end holds it there.
        bool StartsPastLineEnd() {
            double end = CurrentMaxWidth(), cursor = CurrentLineOriginOffset() + lineWidth;
            return lines[lines.Count - 1].Count > 0 && lineWidth >= end - RichTextWidthTolerance &&
                explicitTabStops?.Any(stop => stop.Position.ToPoints() > cursor + .001D && (stop.KeepsTabsOnFullLine ||
                    stop.Position.ToPoints() - CurrentLineOriginOffset() - end <= stop.LineEndAllowance + RichTextWidthTolerance)) != true;
        }

        // A positional tab goes to the next line when the text already reaches past its place on this one.
        bool StartsPastRelativeTab() => lineWidth > RichTextWidthTolerance && ResolveRelativeTabStop(currentTextRun) is { } stop &&
            stop.Position.ToPoints() - CurrentLineOriginOffset() <= lineWidth + RichTextWidthTolerance;

        // Default stops count from the text margin, also for what goes on beside a floating object.
        double? DefaultTabCursor() => defaultTabOrigin.HasValue || followsWordLines && rowComposition?.IsPastFirstInterval == true
            ? CurrentLineOriginOffset() + lineWidth - defaultTabOrigin.GetValueOrDefault() : null;

        PdfTabStop? ResolveNextExplicitTabStop() {
            PdfTabStop? stop = TakeNextParagraphTabStop(explicitTabStops, CurrentLineOriginOffset() + lineWidth, ref nextExplicitTabStopIndex);
            if (stop is { LineEndAllowance: > 0D } && tabPastLineEndLine != lines.Count - 1) {
                double past = PastLineEnd(stop);
                bool startsText = stop is { KeepsTabsOnFullLine: true, Alignment: PdfTabAlignment.Left } && past > -RichTextWidthTolerance;
                if ((past > 0D || startsText) && past <= stop.LineEndAllowance + RichTextWidthTolerance) {
                    // Text before a right tab ends at the stop; other text goes on up to the margin.
                    tabPastLineEnd = stop.Alignment == PdfTabAlignment.Right ? past : stop.LineEndAllowance;
                    tabPastLineEndLine = lines.Count - 1;
                }
            }
            return stop;
        }
        double PastLineEnd(PdfTabStop stop) => stop.Position.ToPoints() - CurrentLineOriginOffset() - CurrentMaxWidth();

        // Word has no room on a line for a tab whose stop lies past the margin. Only the last tab of the line, when it
        // aligns text that ends or centers at its stop, brings that text up to the margin instead. A stop at the margin
        // itself has room for the tab, but not for text right after it.
        bool LeavesLine(PdfTabStop? stop, (bool Tab, bool Text, bool Nothing) followed) => followsWordLines && stop is { KeepsTabsOnFullLine: false } &&
            tabPastLineEndLine != lines.Count - 1 && (stop.Alignment == PdfTabAlignment.Left
                ? PastLineEnd(stop) > stop.LineEndAllowance + (followed.Text ? -RichTextWidthTolerance : RichTextWidthTolerance)
                : followed.Tab && PastLineEnd(stop) > stop.LineEndAllowance + RichTextWidthTolerance);

        // Before Word 2013 tabs that end a line stay on it when one of the paragraph's stops stands at its end or past it.
        bool HoldsEndingTabs() {
            double end = CurrentLineOriginOffset() + CurrentMaxWidth() - RichTextWidthTolerance;
            return explicitTabStops?.Any(stop => stop.KeepsTabsOnFullLine && stop.Position.ToPoints() >= end) == true;
        }

        // For the tabs of the paragraph in turn: whether another one stands before the next line break, whether text comes
        // right after, and whether nothing but tabs and spaces is left on the line.
        (bool Tab, bool Text, bool Nothing) TakeTabFollower() {
            if (explicitTabStops == null) return default;
            if (tabsFollowedBy == null) {
                tabsFollowedBy = new List<(bool, bool, bool)>();
                bool sameLine = false, adjacent = false;
                int ending = 0;
                foreach (PdfTextRun run in effectiveRuns) {
                    foreach (char character in run.InlineElement != null ? "\uFFFC" : run.Text ?? string.Empty) {
                        int last = tabsFollowedBy.Count - 1;
                        if (character == '\t') {
                            if (sameLine) tabsFollowedBy[last] = (true, tabsFollowedBy[last].Text, tabsFollowedBy[last].Nothing);
                            tabsFollowedBy.Add((false, false, true));
                            sameLine = adjacent = true;
                            continue;
                        }
                        if (character is '\n' or '\r') {
                            sameLine = false;
                            ending = last + 1;
                        } else if (character != ' ') {
                            for (; ending <= last; ending++)
                                tabsFollowedBy[ending] = (tabsFollowedBy[ending].Tab, adjacent && ending == last, false);
                        }
                        adjacent = false;
                    }
                }
            }
            return tabIndex < tabsFollowedBy.Count ? tabsFollowedBy[tabIndex++] : default;
        }
        PdfTabStop? ResolveRelativeTabStop(PdfTextRun? run) => run?.RelativeTabStop is { } relative
            ? new PdfTabStop(global::OfficeIMO.OfficeLength.Points(Math.Max(0.001D, maxWidthPts * relative.Fraction + relative.Offset)), run.TabAlignment, run.TabLeader)
            : null;

        void ResolvePendingLeadingTabForCurrentLine(double followingTextWidth, double spaceW, string followingText, PdfStandardFont followingFont, double followingFontSize, OfficeTextBaseline followingBaseline, RichTabFieldMeasurement? field = null) {
            PdfTabAlignment fallbackAlignment = pendingLeadingTabAlignment;
            PdfTabLeaderStyle fallbackLeader = pendingLeadingTabLeader;
            // Same-line inline measurement retains the selected stop. A new
            // line selects again from its own origin and available stops.
            PdfTabStop? explicitTabStop = pendingTabSourceLine == lines.Count - 1
                ? pendingLeadingTabStop : ResolveRelativeTabStop(pendingRelativeTabRun) ?? ResolveNextExplicitTabStop();
            pendingLeadingTabAlignment = explicitTabStop?.Alignment ?? fallbackAlignment;
            pendingLeadingTabLeader = explicitTabStop?.Leader ?? fallbackLeader;
            pendingLeadingTabStop = explicitTabStop;
            pendingTabSourceLine = lines.Count - 1;
            double selectedWidth = field != null && AlignsCompleteTabField(pendingLeadingTabAlignment)
                ? field.Width : followingTextWidth;
            pendingLeadingAdvance = CalculateTabAdvance(lineWidth, selectedWidth, spaceW, pendingLeadingTabAlignment, tabStopWidth, followingText, followingFont, followingFontSize, followingBaseline, options, CurrentMaxWidth(), pendingLeadingTabStop, CurrentLineOriginOffset(), currentRunNamedFont, currentRunFeatureSettings, currentRunHorizontalTextScaling, currentRunCharacterSpacing, decimalAnchorWidthOverride: ResolveRichDecimalTabAnchor(field, pendingLeadingTabAlignment, pendingLeadingTabStop, options), defaultTabCursor: DefaultTabCursor());
        }

        void ResetPendingLeading() {
            pendingLeadingAdvance = 0;
            pendingLeadingSpaceCount = 0;
            pendingBufferedTabField = null;
            pendingBufferedTabFollowingWidth = 0D;
            pendingBufferedTabSpaceWidth = null;
            pendingBufferedTabContentHeight = 0D;
            pendingSpaceFragments.Clear();
            pendingTabSourceStyle = null;
            pendingTabSourceLine = -1;
            pendingLeadingSeparator = false;
            pendingLeadingIsOrdinarySpace = false;
            pendingLeadingSpaceKerned = false;
            pendingLeadingUnderlineStyle = OfficeIMO.OfficeTextDecorationStyle.None;
            pendingLeadingDecorationColor = null;
            pendingLeadingDecorationFontSize = 0;
            pendingLeadingDecorationTextRise = 0;
            pendingLeadingStrikethroughStyle = OfficeIMO.OfficeTextDecorationStyle.None;
            pendingLeadingIsExpandable = true;
            pendingLeadingIsTab = false;
            pendingLeadingTabAlignment = PdfTabAlignment.Left;
            pendingLeadingTabLeader = PdfTabLeaderStyle.None;
            pendingLeadingTabStop = null;
            pendingRelativeTabRun = null;
        }

        void RevalidateLeadingTabFrame(double contentHeight, double followingWidth, double spaceWidth, string followingText, PdfStandardFont font, double size, OfficeTextBaseline baseline, RichTabFieldMeasurement? field = null) {
            if (!pendingLeadingIsTab || pendingTabSourceStyle == null) return;
            if ((lineLayout != null || rowComposition != null) && lines[lines.Count - 1].Count == 0) {
                // Retain the existing geometric-tab frame admission even when
                // the source leader has no ink and needs no extra font metrics.
                double width = field != null && AlignsCompleteTabField(pendingLeadingTabAlignment)
                    ? field.Width : followingWidth;
                PrepareLineFrame(contentHeight, pendingLeadingAdvance + width);
                ResolvePendingLeadingTabForCurrentLine(followingWidth, spaceWidth, followingText, font, size, baseline, field);
                width = field != null && AlignsCompleteTabField(pendingLeadingTabAlignment)
                    ? field.Width : followingWidth;
                PrepareLineFrame(contentHeight, pendingLeadingAdvance + width);
            }
            double selectedWidth = field != null && AlignsCompleteTabField(pendingLeadingTabAlignment)
                ? field.Width : followingWidth;
            // A non-consuming snapshot keeps source note ownership on its origin
            // until the final tab fragment is emitted after the wrap decision.
            RichSeg tab = pendingTabSourceStyle.WithTabPlacement(pendingLeadingAdvance, pendingLeadingTabStop,
                pendingLeadingTabAlignment, pendingLeadingTabLeader).WithFootnoteReferenceOrigin(pendingTabSourceStyle);
            tab = PrepareRetainedTabFrame(tab, selectedWidth, spaceWidth, followingText, font, size, baseline, field,
                followingContentHeight: contentHeight);
            pendingTabSourceStyle = tab;
            pendingLeadingAdvance = tab.LeadingAdvance;
            pendingLeadingTabStop = tab.LeadingTabStop;
            pendingLeadingTabAlignment = tab.LeadingTabAlignment;
            pendingLeadingTabLeader = tab.LeadingTabLeader;
            pendingTabSourceLine = lines.Count - 1;
        }

        bool AppendPendingSourceTab(double advance) {
            if (!pendingLeadingIsTab || pendingTabSourceStyle == null || pendingLeadingTabLeader == PdfTabLeaderStyle.None) return false;
            RichSeg tab = CreatePreservedTabFragment(pendingTabSourceStyle, advance,
                pendingLeadingTabStop, pendingLeadingTabAlignment, pendingLeadingTabLeader);
            // Final field/wrap/frame decisions are complete. The caller accounts
            // for the gap once together with its following content width.
            lines[lines.Count - 1].Add(tab);
            RegisterRetainedTabLeaderMetrics(tab);
            ResetPendingLeading();
            return true;
        }

        void CommitPendingTab() {
            RichSeg? tab = null;
            if (pendingLeadingIsTab && pendingTabSourceStyle != null) {
                // Word moves a tab to the next line when its default stop lies past the end of this one.
                if (followsWordLines && pendingLeadingTabStop == null && pendingRelativeTabRun == null && lines[lines.Count - 1].Count > 0 &&
                    lineWidth < CurrentMaxWidth() - RichTextWidthTolerance &&
                    lineWidth + pendingLeadingAdvance > CurrentMaxWidth() + RichTextWidthTolerance) {
                    StartNewLine();
                    ResolvePendingLeadingTabForCurrentLine(0D, 0D, string.Empty, ChooseNormal(baseFont), fontSize, OfficeTextBaseline.Normal);
                }
                tab = CreatePreservedTabFragment(pendingTabSourceStyle, pendingLeadingAdvance,
                    pendingLeadingTabStop, pendingLeadingTabAlignment, pendingLeadingTabLeader);
            } else if (pendingSpaceFragments.Count > 0 && pendingSpaceFragments[0].Style.LeadingIsTab) {
                // Keep a buffered tab's ink, while trailing flow spaces stay omitted.
                PendingSpaceFragment fragment = pendingSpaceFragments[0];
                tab = fragment.Style.WithLeadingAdvance(fragment.Advance);
            } else if (pendingTabSourceStyle?.LeadingIsTab == true) {
                tab = pendingTabSourceStyle;
            }
            if (tab == null) return;
            tab = PrepareRetainedTabFrame(tab);
            lines[lines.Count - 1].Add(tab);
            RegisterRetainedTabLeaderMetrics(tab);
            lineWidth += tab.LeadingAdvance;
            ResetPendingLeading();
        }

        // A line-ending word space keeps the formatting of its own run, as in Word.
        RichSeg? PendingSeparatorStyle() => pendingLeadingSeparator && pendingLeadingIsOrdinarySpace &&
            pendingSeparatorFormat is { } format
                ? new RichSeg(string.Empty, false, false, false, false, null, null, null, null, null, format.Font, format.FontSize,
                    format.Baseline, 0D, namedFont: format.NamedFont, featureSettings: format.FeatureSettings,
                    horizontalTextScaling: format.HorizontalTextScaling, characterSpacing: format.CharacterSpacing,
                    baselineShift: format.BaselineShift)
                : null;

        void SetPendingSeparator(bool hadTab, double spaceW, PdfTabAlignment tabAlignment, PdfTabLeaderStyle tabLeader) {
            (bool Tab, bool Text, bool Nothing) followed = default;
            if (hadTab) {
                // Spaces before a tab are part of the line, also when they run past its end.
                if (preserveWhitespace && pendingSpaceFragments.Count > 0 && pendingLeadingAdvance > 0D &&
                    (options is { UseFontUnitTextLayout: true } || !pendingSpaceFragments[0].Style.LeadingIsTab)) {
                    AppendRetainedSpaceFragments(ref pendingLeadingAdvance);
                    ResetPendingLeading();
                } else if (pendingLeadingIsTab || pendingTabSourceStyle?.LeadingIsTab == true) CommitPendingTab();
                followed = TakeTabFollower();
                if (!(followed.Nothing && HoldsEndingTabs()) && StartsPastLineEnd() || StartsPastRelativeTab()) StartNewLine();
            }
            oversizedWordContinuation = false;
            pendingLeadingSeparator = true;
            pendingLeadingIsOrdinarySpace = !hadTab;
            pendingLeadingSpaceKerned = false;
            if (!hadTab) {
                bool startsLine = StartsLineAfterOverflowingPicture();
                if (startsLine) StartNewLine();
                if (pendingLeadingIsTab && pendingTabSourceStyle != null) {
                    RichSeg tab = CreatePreservedTabFragment(pendingTabSourceStyle, pendingLeadingAdvance,
                        pendingLeadingTabStop, pendingLeadingTabAlignment, pendingLeadingTabLeader);
                    if (preserveWhitespace) pendingSpaceFragments.Add(new PendingSpaceFragment(tab));
                    else pendingTabSourceStyle = tab;
                }
                pendingLeadingAdvance = preserveWhitespace ? pendingLeadingAdvance + spaceW : spaceW;
                pendingLeadingSpaceCount = preserveWhitespace ? pendingLeadingSpaceCount + 1 : 1;
                if (pendingLeadingSpaceCount == 1) pendingSeparatorFormat = currentRunSpaceFormat;
                if (preserveWhitespace && currentSpaceStyle != null) {
                    if (pendingSpaceFragments.Count > 0 && ReferenceEquals(pendingSpaceFragments[pendingSpaceFragments.Count - 1].Style, currentSpaceStyle))
                        pendingSpaceFragments.AddSpaceToLast();
                    else pendingSpaceFragments.Add(new PendingSpaceFragment(currentSpaceStyle));
                }
                pendingLeadingUnderlineStyle = currentRunUnderlineStyle;
                pendingLeadingDecorationColor = currentRunUnderlineColor;
                pendingLeadingDecorationFontSize = currentRunDecorationFontSize;
                pendingLeadingDecorationTextRise = currentRunDecorationTextRise;
                pendingLeadingStrikethroughStyle = currentRunStrikethroughStyle;
                pendingLeadingIsExpandable = !preformattedWhitespace;
                pendingLeadingIsTab = false;
                pendingLeadingTabAlignment = PdfTabAlignment.Left;
                pendingLeadingTabLeader = PdfTabLeaderStyle.None;
                pendingLeadingTabStop = null;
                pendingRelativeTabRun = null;
                if (startsLine) SizeLineBySpaces();
                return;
            }

            // Commit ordinary preserved separators before selecting the next stop.
            if (preserveWhitespace && pendingLeadingAdvance > 0D && currentSpaceStyle != null) {
                AppendRetainedSpaceFragments(ref pendingLeadingAdvance);
            }
            pendingRelativeTabRun = currentTextRun?.RelativeTabStop.HasValue == true ? currentTextRun : null;
            PdfTabStop? explicitTabStop = ResolveRelativeTabStop(pendingRelativeTabRun) ?? ResolveNextExplicitTabStop();
            bool leavesLine = pendingRelativeTabRun == null && LeavesLine(explicitTabStop, followed);
            // Beside a floating object the rest of the row comes before the next line, and a part that the tab leaves stays empty.
            while (leavesLine && (lines[lines.Count - 1].Count > 0 || rowComposition != null &&
                (rowComposition.HasNextInterval || lines.Skip(rowComposition.RowStart).Any(part => part.Count > 0)))) {
                StartNewLine();
                explicitTabStop = ResolveNextExplicitTabStop();
                leavesLine = LeavesLine(explicitTabStop, followed);
            }
            if (explicitTabStop is { IsHangingIndent: true }) explicitTabStop = new PdfTabStop(explicitTabStop.Position, tabAlignment, tabLeader);
            pendingSpaceFragments.Clear();
            pendingLeadingSpaceCount = 0;
            pendingLeadingTabAlignment = explicitTabStop?.Alignment ?? tabAlignment;
            pendingLeadingTabLeader = explicitTabStop?.Leader ?? tabLeader;
            pendingLeadingTabStop = explicitTabStop;
            pendingLeadingAdvance = CalculateTabAdvance(lineWidth, 0D, spaceW, pendingLeadingTabAlignment, tabStopWidth, options: options, maxWidth: CurrentMaxWidth(), explicitTabStop: pendingLeadingTabStop, lineOriginOffset: CurrentLineOriginOffset(), followingNamedFont: currentRunNamedFont, featureSettings: currentRunFeatureSettings, horizontalTextScaling: currentRunHorizontalTextScaling, characterSpacing: currentRunCharacterSpacing, defaultTabCursor: DefaultTabCursor());
            pendingLeadingUnderlineStyle = OfficeIMO.OfficeTextDecorationStyle.None;
            pendingLeadingStrikethroughStyle = OfficeIMO.OfficeTextDecorationStyle.None;
            pendingLeadingDecorationFontSize = currentRunDecorationFontSize;
            pendingLeadingDecorationTextRise = currentRunDecorationTextRise;
            pendingLeadingIsExpandable = false;
            pendingLeadingIsTab = true;
            pendingTabSourceStyle = currentSpaceStyle?.WithSourceTabRun(currentTextRun);
            pendingTabSourceLine = lines.Count - 1;
            // The tab takes a line of its own when its stop is out of reach there too, and what follows starts the next.
            if (leavesLine) CommitPendingTab();
        }

        RichSeg? BufferedTabStyle() =>
            pendingSpaceFragments.Count > 0 && pendingSpaceFragments[0].Style.LeadingIsTab
                ? pendingSpaceFragments[0].Style
                : !preserveWhitespace && !pendingLeadingIsTab && pendingTabSourceStyle?.LeadingIsTab == true ? pendingTabSourceStyle : null;

        bool BufferedTabNeedsFieldMeasurement() => BufferedTabStyle() is { } tab &&
            (AlignsCompleteTabField(tab.LeadingTabAlignment) || mayReselectNonLeftTabStop);

        void ResolveBufferedTab(double followingWidth, double spaceWidth, string followingText,
            PdfStandardFont font, double size, OfficeTextBaseline baseline, RichTabFieldMeasurement? field = null, double followingContentHeight = 0D) {
            RichSeg? tab = BufferedTabStyle();
            if (tab == null) return;
            PendingSpaceFragment? fragment = pendingSpaceFragments.Count > 0 && pendingSpaceFragments[0].Style.LeadingIsTab
                ? pendingSpaceFragments[0] : null;
            double spaces = pendingLeadingAdvance - (fragment?.Advance ?? 0D);
            double selectedWidth = field != null && AlignsCompleteTabField(tab.LeadingTabStop?.Alignment ?? tab.LeadingTabAlignment)
                ? field.Width : followingWidth;
            double advance = CalculateTabAdvance(lineWidth, spaces + selectedWidth, spaceWidth,
                tab.LeadingTabAlignment, tabStopWidth, new string(' ', pendingLeadingSpaceCount) + followingText,
                font, size, baseline, options, CurrentMaxWidth(), tab.LeadingTabStop, CurrentLineOriginOffset(),
                currentRunNamedFont, currentRunFeatureSettings, currentRunHorizontalTextScaling, currentRunCharacterSpacing,
                decimalAnchorWidthOverride: ResolveRichDecimalTabAnchor(field, tab.LeadingTabAlignment, tab.LeadingTabStop, options, spaces),
                defaultTabCursor: DefaultTabCursor());
            tab = PrepareRetainedTabFrame(tab.WithLeadingAdvance(advance), selectedWidth, spaceWidth,
                new string(' ', pendingLeadingSpaceCount) + followingText, font, size, baseline, field, spaces,
                clipToCurrentFrame: fragment != null, followingContentHeight: followingContentHeight);
            advance = tab.LeadingAdvance;
            pendingBufferedTabField = field;
            pendingBufferedTabFollowingWidth = selectedWidth;
            pendingBufferedTabSpaceWidth = spaceWidth;
            pendingBufferedTabContentHeight = followingContentHeight;
            if (fragment != null) {
                pendingLeadingAdvance += advance - fragment.Advance;
                pendingSpaceFragments[0] = new PendingSpaceFragment(tab);
            } else {
                // Commit the collapsed tab without consuming its ordinary following space.
                lines[lines.Count - 1].Add(tab);
                RegisterRetainedTabLeaderMetrics(tab);
                lineWidth += advance;
                pendingTabSourceStyle = null;
                pendingTabSourceLine = -1;
            }
        }

        // Word measures a line by the characters on it. A break takes its own font only on a
        // line it leaves empty; after text it follows that text's metrics.
        void MarkCurrentLineHardBreak(RichSeg breakSegment) {
            List<RichSeg> line = lines[lines.Count - 1];
            RichSeg? text = line.LastOrDefault(IsLineTextSegment);
            line.Add(text == null ? breakSegment : CreateRichLineBreakSegment(currentTextRun!, text.Font, text.FontSize, text.NamedFont, text.Baseline));
            line[line.Count - 1].EndingSpaces = spacesBeforeBreak;
            spacesBeforeBreak = null;
        }

        // A line of pictures that already holds the paragraph mark's metrics: a break that ends it adds none of its own.
        bool IsMarkedPictureLine(List<RichSeg> line) =>
            line.Any(segment => segment.InlineElement is PdfInlineImage) &&
            line.Any(segment => segment.IsLineBoxStrut && !segment.ContributesLineBoxDescent) && !line.Any(IsLineTextSegment);

        // Numbering labels and their suffixes are not document text here: a break after a
        // list number still sets that line's height, as in Word. Raised or lowered text is
        // measured at its script size, smaller than the full-size line box Word gives it, so a
        // break after script-only text keeps sizing the line.
        static bool IsLineTextSegment(RichSeg segment) {
            return segment.Text.Length > 0 && segment.InlineElement == null && segment.ContributesLineBoxDescent &&
                segment.Baseline == OfficeTextBaseline.Normal && segment.BaselineShift == 0D;
        }

        List<RichSeg>? inspectedLine = null;
        int inspectedCount = 0;
        bool HasLineText(List<RichSeg> line) {
            if (!ReferenceEquals(inspectedLine, line)) {
                inspectedLine = line;
                inspectedCount = 0;
            }
            // Only the trailing separator can be replaced while a line grows.
            inspectedCount = Math.Min(inspectedCount, Math.Max(0, line.Count - 1));
            while (inspectedCount < line.Count) {
                if (IsLineTextSegment(line[inspectedCount])) return true;
                inspectedCount++;
            }
            return false;
        }

        for (int runIndex = 0; runIndex < effectiveRuns.Count; runIndex++) {
            PdfTextRun run = effectiveRuns[runIndex];
            RetainRunProvenance();
            currentTextRun = run;
            string text = (run.Text ?? string.Empty).Replace("\r\n", "\n").Replace('\r', '\n');
            bool bold = run.Bold;
            bool underline = run.Underline;
            bool strike = run.Strikethrough;
            var underlineStyle = run.UnderlineStyle;
            var strikethroughStyle = run.StrikethroughStyle;
            bool italic = run.Italic;
            var color = run.Color;
            var backgroundColor = run.BackgroundColor;
            currentRunDecorationColor = run.DecorationColor;
            currentRunFeatureSettings = run.FeatureSettings;
            currentRunHorizontalTextScaling = run.HorizontalTextScaling;
            currentRunCharacterSpacing = (run.CharacterSpacing.ToPoints());
            currentRunUnderlineStyle = underline && underlineStyle != OfficeIMO.OfficeTextDecorationStyle.Words ? (underlineStyle == OfficeIMO.OfficeTextDecorationStyle.None ? OfficeIMO.OfficeTextDecorationStyle.Single : underlineStyle) : OfficeIMO.OfficeTextDecorationStyle.None;
            currentRunUnderlineColor = run.DecorationColor ?? color;
            currentRunStrikethroughStyle = strike ? RunStrikethroughStyle(strikethroughStyle) : OfficeIMO.OfficeTextDecorationStyle.None;
            string? uri = run.LinkUri;
            string? destinationName = run.LinkDestinationName;
            string? contents = run.LinkContents;
            var baseline = run.Baseline;
            currentRunDecorationFontSize = EffectiveRichFontSize((run.FontSize?.ToPoints()) ?? fontSize, baseline);
            currentRunDecorationTextRise = TextRiseForBaseline((run.FontSize?.ToPoints()) ?? fontSize, baseline) + run.BaselineShift;
            var tabLeader = run.TabLeader;
            var tabAlignment = run.TabAlignment;
            var runBaseFont = run.StandardFont.HasValue ? ChooseNormal(run.StandardFont.Value) : baseFont;
            var fontForRun = (bold && italic) ? ChooseBoldItalic(runBaseFont) : bold ? ChooseBold(runBaseFont) : italic ? ChooseItalic(runBaseFont) : runBaseFont;
            currentRunFont = fontForRun;
            currentRunNamedFont = options != null &&
                                  options.TryResolveNamedFontFace(run.FontFamily, bold, italic, out PdfNamedFontFace resolvedNamedFont)
                ? resolvedNamedFont
                : null;
            double runFontSize = (run.FontSize?.ToPoints()) ?? fontSize;
            currentRunScriptLineBox = run.ScriptLineBox;
            currentRunHyphenation = run.Hyphenation;
            currentRunEffects = run.Effects;
            runStartLine = lines.Count - 1;
            runStartSegment = lines[runStartLine].Count;
            currentRunBreakRules = run.LineBreakRules;
            currentRunEmbedding = run.Embedding;
            currentRunIsLabel = run.IsLabel;
            currentRunAnchor = run.LayoutAnchor;
            double runLineBoxSize = CurrentRunLineBoxSize(runFontSize);
            bool whitespaceFootnote = run.InlineElement == null && run.FootnoteReference != null && text.All(character => character is ' ' or '\t' or '\n');
            if (whitespaceFootnote) {
                // Defer invisible associations until wrapping is complete so an anchor
                // never changes empty-line/leading-whitespace layout decisions.
                invisibleFootnoteAnchors ??= new List<(List<RichSeg> Line, RichSeg Anchor, RichSeg? SpaceStyle)>();
                invisibleFootnoteAnchors.Add((lines[lines.Count - 1], new RichSeg(string.Empty, bold, italic, underline, strike,
                    color, backgroundColor, uri, destinationName, contents, fontForRun, runFontSize, baseline, 0D,
                    namedFont: currentRunNamedFont, footnoteReference: run.FootnoteReference, baselineShift: run.BaselineShift, scriptLineBox: run.ScriptLineBox), null));
            }
            currentRunDecorationTextRise += ResolveFontLineAlignmentRise(fontForRun, currentRunNamedFont,
                currentRunDecorationFontSize, options, lineSpacing);
            currentRunContributesDescent = run.ContributesLineBoxDescent;
            currentRunShift = run.BaselineShift - run.ScriptLineBox.Rise;
            bool usesSourceTextMetrics = UsesInlineRunTextMetrics(run.InlineElement);
            currentRunIsInline = run.InlineElement != null && !usesSourceTextMetrics;
            GetRichRunLineMetrics(fontForRun, currentRunNamedFont, runLineBoxSize, baseline, options, lineSpacing,
                out currentRunAscent, out currentRunDescent, run.ScriptLineBox);
            if (!currentRunContributesDescent) currentRunDescent = 0D;
            currentRunTakesNoHeight = run.InlineElement == null && TakesNoLineHeight(text, lineSpacing);
            if (currentRunTakesNoHeight) currentRunAscent = currentRunDescent = 0D;
            if (run.IsLineBoxStrut) {
                // A tab after a picture that no stop on the line can take moves to the next line with the paragraph mark.
                if (pendingLeadingIsTab && lines[lines.Count - 1].Any(segment => segment.InlineElement is PdfInlineImage) &&
                    (pendingLeadingTabStop is { } stop ? stop.Position.ToPoints() - CurrentLineOriginOffset()
                        : lineWidth + CalculateDefaultTabAdvance(lineWidth, 0D, tabStopWidth, DefaultTabCursor())) > CurrentMaxWidth() + RichTextWidthTolerance) {
                    StartNewLine();
                    ResolvePendingLeadingTabForCurrentLine(0D, 0D, string.Empty, fontForRun, runFontSize, baseline);
                    currentRunContributesDescent = true;
                    GetRichRunLineMetrics(fontForRun, currentRunNamedFont, runLineBoxSize, baseline, options, lineSpacing,
                        out currentRunAscent, out currentRunDescent);
                }
                // The mark after a picture sizes the line only when no text shares it.
                if (!currentRunContributesDescent && currentLineBodyTextAscent > 0D &&
                    lines.Any(line => line.Any(segment => segment.InlineElement is PdfInlineImage))) continue;
                // An empty numbered paragraph still has its body-font paragraph
                // mark. It contributes metrics without adding ink or text advance.
                PrepareLineFrame(RunLineHeight(runLineBoxSize));
                lines[lines.Count - 1].Add(new RichSeg(string.Empty, bold, italic, false, false,
                    null, null, null, null, null, fontForRun, runFontSize, baseline, 0D,
                    namedFont: currentRunNamedFont, contributesLineBoxDescent: currentRunContributesDescent,
                    isLineBoxStrut: true, formField: run.FormField, layoutAnchor: run.LayoutAnchor, sourceText: run.SourceText, baselineShift: run.BaselineShift, scriptLineBox: run.ScriptLineBox));
                if (!currentRunContributesDescent && currentLineInlineAscent > 0D && currentLineBodyTextAscent == 0D)
                    currentLineInlineDescent = Math.Max(currentLineInlineDescent, currentLineInlineObjectDescent +
                        ResolvePictureLineMarkLeading(fontForRun, currentRunNamedFont, runFontSize, options, lineSpacing));
                RegisterLineHeight(runLineBoxSize);
                continue;
            }
            double spaceW = text.IndexOfAny(SoftLineSplitChars) >= 0
                ? run.LineBreakRules?.Punctuation.HasFlag(PdfPunctuationFit.WideSpaces) == true
                    ? currentRunCharacterSpacing + (run.LineBreakRules.Punctuation.HasFlag(PdfPunctuationFit.AverageSpaces) && options != null &&
                        AverageCharacterWidth(fontForRun, currentRunNamedFont, runFontSize, baseline, currentRunHorizontalTextScaling, options) is double average
                        ? average : EffectiveRichFontSize(runFontSize, baseline) * currentRunHorizontalTextScaling / 200D)
                    : MeasureRichText(" ", fontForRun, currentRunNamedFont, runFontSize, baseline, options, currentRunFeatureSettings, currentRunHorizontalTextScaling, currentRunCharacterSpacing)
                : 0D;
            currentRunSpaceFormat = new SpaceSeparatorFormat(fontForRun, currentRunNamedFont, runFontSize, baseline,
                currentRunFeatureSettings, currentRunHorizontalTextScaling, currentRunCharacterSpacing, currentTextRun?.BaselineShift ?? 0D);
            bool preserveSpaceStyle = preserveWhitespace;
            for (int spaceIndex = 0; !preserveSpaceStyle && spaceIndex < text.Length; spaceIndex++) {
                preserveSpaceStyle = text[spaceIndex] == '\t';
            }
            currentSpaceStyle = preserveSpaceStyle ? new RichSeg(string.Empty, bold, italic, underline, strike,
                color, backgroundColor, uri, destinationName, contents, fontForRun, runFontSize, baseline, 0,
                leadingSpace: true, leadingAdvance: spaceW, leadingSpaceIsExpandable: !preformattedWhitespace,
                namedFont: currentRunNamedFont, underlineStyle: underlineStyle, strikethroughStyle: strikethroughStyle,
                decorationColor: currentRunDecorationColor, featureSettings: currentRunFeatureSettings,
                textDirection: run.TextDirection, leadingUnderlineStyle: currentRunUnderlineStyle,
                leadingDecorationColor: currentRunUnderlineColor, leadingDecorationFontSize: currentRunDecorationFontSize,
                leadingDecorationTextRise: currentRunDecorationTextRise, leadingStrikethroughStyle: currentRunStrikethroughStyle,
                horizontalTextScaling: currentRunHorizontalTextScaling, characterSpacing: currentRunCharacterSpacing, contributesLineBoxDescent: currentRunContributesDescent, formField: currentTextRun?.FormField, layoutAnchor: currentTextRun?.LayoutAnchor, sourceText: currentTextRun?.SourceText, baselineShift: currentTextRun?.BaselineShift ?? 0D, scriptLineBox: currentTextRun?.ScriptLineBox ?? default,
                footnoteReference: whitespaceFootnote ? run.FootnoteReference : null, leadingIsOrdinarySpace: true) { LineBreakRules = currentRunBreakRules, Embedding = currentRunEmbedding }.WithEffects(run.Effects) : null;
            if (whitespaceFootnote && currentSpaceStyle != null) {
                int index = invisibleFootnoteAnchors!.Count - 1;
                var anchor = invisibleFootnoteAnchors[index];
                invisibleFootnoteAnchors[index] = (anchor.Line, anchor.Anchor, currentSpaceStyle);
            }
            if (run.InlineElement != null) {
                oversizedWordContinuation = false;
                PdfInlineElement inlineElement = run.InlineElement;
                // A gap after a list label that no line has room for moves the text to the next line, as a tab past the line end does.
                if (inlineElement is PdfInlineBox { IsTextSpacer: true } && lines[lines.Count - 1].Count > 0 && pendingLeadingAdvance <= 0D &&
                    lineWidth + inlineElement.Width.ToPoints() > CurrentMaxWidth() + 0.001D && inlineElement.Width.ToPoints() > maxWidthPts + 0.001D) {
                    StartNewLine();
                    continue;
                }
                // An inline drawing wider than the line is scaled down to it, as a block drawing is to the content width.
                if (inlineElement is PdfInlineImage drawingImage) inlineElement = drawingImage.FitDrawingToWidth(CurrentMaxWidth());
                double inlineHeight;
                if (usesSourceTextMetrics) {
                    if (inlineElement is PdfInlineFormWidget widget)
                        GetInlineFormWidgetLineMetrics(widget, baseFont,
                            fontSize, options, lineSpacing, out currentRunAscent, out currentRunDescent);
                    inlineHeight = RunLineHeight(runLineBoxSize);
                } else {
                    currentRunObjectDescent = ResolveInlineLineDescent(inlineElement, fontForRun, currentRunNamedFont, runFontSize,
                        underline, options, lineSpacing);
                    currentRunAscent = Math.Max(0D, ResolveInlineLineAscent(inlineElement, currentRunObjectDescent, lineSpacing));
                    currentRunDescent = inlineElement.LeadingBelow + currentRunObjectDescent;
                    inlineHeight = Math.Max(GetAscenderForOptions(baseFont, fontSize, options), inlineElement.LineAscent)
                        + Math.Max(GetDescenderForOptions(baseFont, fontSize, options), currentRunDescent);
                    if (lineSpacing?.FontLineBoxMultiplier != null)
                        inlineHeight = Math.Max(lineHeight, currentRunAscent + currentRunDescent);
                }
                PrepareLineFrame(inlineHeight, inlineElement.Width.ToPoints());

                RichTabFieldMeasurement? tabField = pendingLeadingIsTab && (AlignsCompleteTabField(pendingLeadingTabAlignment) || mayReselectNonLeftTabStop) ||
                    BufferedTabNeedsFieldMeasurement()
                        ? MeasureRichTabField(effectiveRuns, runIndex, 0, baseFont, fontSize, options, whitespaceMode)
                        : null;
                if (pendingLeadingIsTab) {
                    ResolvePendingLeadingTabForCurrentLine(inlineElement.Width.ToPoints(), spaceW, string.Empty, fontForRun, runFontSize, baseline, tabField);
                    RevalidateLeadingTabFrame(inlineHeight, inlineElement.Width.ToPoints(), spaceW, string.Empty, fontForRun, runFontSize, baseline, tabField);
                }

                ResolveBufferedTab(inlineElement.Width.ToPoints(), spaceW, string.Empty, fontForRun, runFontSize, baseline, tabField, inlineHeight);

                List<RichSeg> currentLine = lines[lines.Count - 1];
                double leadingAdvance = currentLine.Count > 0 || pendingLeadingIsTab || whitespaceMode == PdfTextWhitespaceMode.Preserve ? pendingLeadingAdvance : 0D;
                if ((currentLine.Count > 0 || whitespaceMode == PdfTextWhitespaceMode.Preserve && leadingAdvance > 0D)
                    && MinimumCandidateWidth(CreateRunKerningProbe(string.Empty, run, baseFont, fontSize, options), null,
                        lineWidth + leadingAdvance + inlineElement.Width.ToPoints() - ((inlineElement as PdfInlineImage)?.HangingSpace ?? 0D)) > CurrentMaxWidth() + 0.001D) {
                    bool endsAtSpace = pendingLeadingAdvance > 0D;
                    if (!pendingLeadingIsTab) {
                        List<RichSeg>? spaces = EndLineAtSpaces();
                        currentLine = lines[lines.Count - 1];
                        if (currentLine.Count == 0) SizeLineBySpaces();
                        if (spaces != null && currentLine.Count > 0) currentLine[currentLine.Count - 1].EndingSpaces = spaces;
                    }
                    if (endsAtSpace) {
                        MarkRichLineTextSeparator(currentLine);
                    }

                    StartNewLine(endingSpace: endsAtSpace ? PendingSeparatorStyle() : null);
                    PrepareLineFrame(inlineHeight, inlineElement.Width.ToPoints());
                    currentLine = lines[lines.Count - 1];
                    if (pendingLeadingIsTab) {
                        ResolvePendingLeadingTabForCurrentLine(inlineElement.Width.ToPoints(), spaceW, string.Empty, fontForRun, runFontSize, baseline, tabField);
                        RevalidateLeadingTabFrame(inlineHeight, inlineElement.Width.ToPoints(), spaceW, string.Empty, fontForRun, runFontSize, baseline, tabField);
                    }

                    leadingAdvance = pendingLeadingIsTab ? pendingLeadingAdvance : 0D;
                }

                if (inlineElement.Width.ToPoints() > CurrentMaxWidth() + 0.001D &&
                    inlineElement is not PdfInlineImage { AllowFrameOverflow: true }) {
                    throw new ArgumentException("Inline element width exceeds the available paragraph width.");
                }

                if (preserveWhitespace && !pendingLeadingIsTab && pendingSpaceFragments.Count > 0
                    && (leadingAdvance != 0D || pendingLeadingAdvance == 0D)) {
                    AppendRetainedSpaceFragments(ref leadingAdvance);
                    currentLine = lines[lines.Count - 1];
                    leadingAdvance = 0D;
                }
                // Flexible ink is resolved only after the actual frame, tab and
                // preserved-space placement are known. The source remains reusable.
                if (inlineElement is PdfInlineRule rule) {
                    double ruleFrameWidth = lines.Count == 1
                        ? firstLineInlineRuleWidth ?? inlineRuleWidth ?? CurrentMaxWidth()
                        : inlineRuleWidth ?? CurrentMaxWidth();
                    inlineElement = ResolveInlineRule(rule, Math.Min(CurrentMaxWidth(), ruleFrameWidth) - lineWidth - leadingAdvance, purpose);
                }
                double inlineAndLeadingWidth = leadingAdvance + inlineElement.Width.ToPoints();
                if (AppendPendingSourceTab(leadingAdvance)) leadingAdvance = 0D;
                currentLine.Add(new RichSeg(
                    string.Empty,
                    bold,
                    italic,
                    underline,
                    strike,
                    color,
                    backgroundColor,
                    uri,
                    destinationName,
                    contents,
                    fontForRun,
                    runFontSize,
                    baseline,
                    inlineElement.Width.ToPoints(),
                    leadingSpace: leadingAdvance != 0D,
                    leadingAdvance: leadingAdvance,
                    leadingSpaceIsExpandable: pendingLeadingIsExpandable,
                    leadingTabLeader: pendingLeadingTabLeader,
                    inlineElement: inlineElement,
                    namedFont: currentRunNamedFont,
                    underlineStyle: underlineStyle,
                    strikethroughStyle: strikethroughStyle,
                    decorationColor: currentRunDecorationColor,
                    featureSettings: currentRunFeatureSettings, horizontalTextScaling: currentRunHorizontalTextScaling, characterSpacing: currentRunCharacterSpacing, contributesLineBoxDescent: currentRunContributesDescent, formField: currentTextRun?.FormField, layoutAnchor: currentTextRun?.LayoutAnchor, sourceText: currentTextRun?.SourceText, baselineShift: currentTextRun?.BaselineShift ?? 0D, scriptLineBox: currentTextRun?.ScriptLineBox ?? default, footnoteReference: currentTextRun?.FootnoteReference,
                    leadingTabStop: pendingLeadingIsTab ? pendingLeadingTabStop : null,
                    leadingUnderlineStyle: leadingAdvance > 0D ? pendingLeadingUnderlineStyle : OfficeIMO.OfficeTextDecorationStyle.None,
                    leadingDecorationColor: pendingLeadingDecorationColor,
                    leadingDecorationFontSize: pendingLeadingDecorationFontSize,
                    leadingDecorationTextRise: pendingLeadingDecorationTextRise, leadingStrikethroughStyle: pendingLeadingStrikethroughStyle,
                    leadingIsTab: pendingLeadingIsTab, leadingTabAlignment: pendingLeadingTabAlignment, leadingSpaceCount: pendingLeadingSpaceCount, leadingIsOrdinarySpace: pendingLeadingIsOrdinarySpace).WithSourceTabRun(
                        pendingLeadingIsTab ? pendingTabSourceStyle?.SourceTabRun : null));
                lineWidth += inlineAndLeadingWidth;
                if (usesSourceTextMetrics) RegisterLineHeight(runLineBoxSize);
                else RegisterLineMetrics();
                ResetPendingLeading();
                continue;
            }

            int idx = 0;
            // Each space after another one ends an empty token, and all of those look alike.
            RichSeg? emptyTokenProbe = null;
            while (idx < text.Length) {
                int tokenStart = idx;
                string wordStart = resumedWordStart;
                resumedWordStart = string.Empty;
                int nextWs = FindWordSeparator(text, idx, runNeighbors?[runIndex]);
                bool hadNewline = false;
                string token;
                if (nextWs == -1) { token = text.Substring(idx); idx = text.Length; } else {
                    token = text.Substring(idx, nextWs - idx);
                    hadNewline = text[nextWs] == '\n';
                    idx = nextWs + 1;
                }
                double tokenW = MeasureRichText(token, fontForRun, currentRunNamedFont, runFontSize, baseline, options, currentRunFeatureSettings, currentRunHorizontalTextScaling, currentRunCharacterSpacing);
                var continuation = nextWs < 0 && runIndex + 1 < effectiveRuns.Count ? wordContinuations[runIndex + 1] : default;
                // Only kerning and word-space compression read the probe; boundaries need kern on both sides.
                // Text of a later run after a place where a word wider than the line can break, such as a hyphen or an
                // ideograph, is weighed as a word of its own.
                bool startsWordPart = followsWordLines && oversizedWordContinuation && !pendingLeadingSeparator && token.Length > 0 &&
                    StartsAtLineEndBreak(GetUnfinishedWord(lines[lines.Count - 1]), token, options, PrecedingBreakRules(), currentRunBreakRules, cancellationToken);
                if (startsWordPart) oversizedWordContinuation = false;
                startsWordPart |= pendingLeadingSeparator;
                RichSeg? tokenProbe = compressWordSpaces || continuation.HasKerning ||
                    run.FeatureSettings.TryGetValue("kern", out int tokenKern) && tokenKern > 0
                        ? token.Length > 0 ? CreateRunKerningProbe(token, run, baseFont, fontSize, options)
                            : emptyTokenProbe ??= CreateRunKerningProbe(token, run, baseFont, fontSize, options) : null;
                double wordWidth = tokenW + continuation.Width;
                if (!oversizedWordContinuation && continuation.HasKerning)
                    wordWidth += runKerning.MeasureWordAdjustment(tokenProbe!, continuation.Parts);
                double wordFontSize = Math.Max(runFontSize, continuation.FontSize);
                double minimumWordWidth = wordWidth;
                if (rowComposition != null) {
                    // An authored Unicode opportunity makes only its first source unit
                    // indivisible. The existing long-token planner owns the later units.
                    IReadOnlyList<int> opportunities = OfficeTextLineBreaks.GetBreakPositions(token,
                        allowCjkBreaks: true, cancellationToken);
                    if (opportunities.Count > 0)
                        minimumWordWidth = MeasureRichText(token.Substring(0, opportunities[0]), fontForRun,
                            currentRunNamedFont, runFontSize, baseline, options, currentRunFeatureSettings,
                            currentRunHorizontalTextScaling, currentRunCharacterSpacing);
                }
                if (token.Length > 0) PrepareLineFrame(RunLineHeight(wordFontSize),
                    (rowComposition != null || continuation.Width > 0D) && minimumWordWidth <= maxWidthPts ? minimumWordWidth : 0D);
                if (hadNewline && token.Length == 0) {
                    spacesBeforeBreak = EndLineAtSpaces();
                    if (whitespaceMode == PdfTextWhitespaceMode.Preserve && !pendingLeadingIsTab) ResetPendingLeading();
                }
                RichTabFieldMeasurement? tabField = token.Length > 0 &&
                    (pendingLeadingIsTab && (AlignsCompleteTabField(pendingLeadingTabAlignment) || mayReselectNonLeftTabStop) ||
                     BufferedTabNeedsFieldMeasurement())
                        ? MeasureRichTabField(effectiveRuns, runIndex, tokenStart, baseFont, fontSize, options, whitespaceMode)
                        : null;
                if (token.Length > 0) ResolveBufferedTab(wordWidth, spaceW, token, fontForRun, runFontSize, baseline, tabField, RunLineHeight(wordFontSize));
                // Pair kerning applies across a single word space, as in Word: the space
                // takes the pairs it forms with the last and the next glyph.
                if (token.Length > 0 && tokenProbe != null && !pendingLeadingSpaceKerned && pendingLeadingSeparator &&
                    pendingLeadingIsOrdinarySpace && !pendingLeadingIsTab && pendingLeadingSpaceCount == 1 &&
                    pendingSeparatorFormat is { } separatorFormat && separatorFormat.Matches(tokenProbe) &&
                    (!preserveWhitespace || pendingSpaceFragments.Count == 1 && pendingSpaceFragments[0].Count == 1 &&
                        !pendingSpaceFragments[0].Style.LeadingIsTab) &&
                    lines[lines.Count - 1].Count > 0) {
                    var previousLine = lines[lines.Count - 1];
                    double spaceKerning = runKerning.MeasureSpaceKerning(previousLine[previousLine.Count - 1], tokenProbe);
                    if (spaceKerning != 0D) {
                        pendingLeadingAdvance += spaceKerning;
                        if (preserveWhitespace) {
                            RichSeg space = pendingSpaceFragments[0].Style;
                            pendingSpaceFragments[0] = new PendingSpaceFragment(space.WithLeadingAdvance(space.LeadingAdvance + spaceKerning));
                        }
                    }
                    pendingLeadingSpaceKerned = true;
                }
                double candidateLeading = lines[lines.Count - 1].Count == 0 && !preserveWhitespace && !pendingLeadingIsTab
                    ? 0D : pendingLeadingAdvance;
                double candidateBoundary = !pendingLeadingSeparator && lines[lines.Count - 1].Count > 0
                    ? runKerning.MeasureBoundary(lines[lines.Count - 1], tokenProbe) : 0D;
                var trialLine = lines[lines.Count - 1];
                bool startsWord = pendingLeadingSeparator;
                double? completeWordCapacity = compressWordSpaces && token.Length > 0
                    ? CompressionCandidateCapacity(tokenProbe!, continuation.Parts) : null;
                double completeWordNaturalWidth = lineWidth + candidateLeading + wordWidth + candidateBoundary;
                // Feasibility uses the line's effective allowance; the expansion preference below keeps the spaces' own.
                bool completeWordFits = completeWordCapacity.HasValue &&
                    completeWordNaturalWidth - LineCompression(completeWordCapacity.Value) <= CurrentMaxWidth() + RichTextWidthTolerance;
                // Stateful frame callbacks cannot be replayed to compare alternatives. In a
                // fixed frame, keep selection separate from feasibility and source consumption.
                // A fixed squeeze allowance (WordPerfect justification) takes any word it fits rather than weighing expansion.
                bool preferEarlierWordBreak = (wordJustificationMode == PdfJustificationMode.Words || !WeighsExpansion()) && lineLayout == null && fixedCompression <= 0D &&
                    completeWordFits && pendingLeadingSeparator && pendingLeadingIsOrdinarySpace && !pendingLeadingIsTab &&
                    wordWidth <= maxWidthPts + RichTextWidthTolerance &&
                    (WeighsExpansion() ? PreferWordExpansionBreak(trialLine, completeWordCapacity!.Value, lineWidth, completeWordNaturalWidth, CurrentMaxWidth())
                        : lineWidth > CurrentMaxWidth() + RichTextWidthTolerance && HasLineText(trialLine));
                (int Consumed, double Width) FindOwnDash(double available) => FindDashBreakAcrossRuns(token, tokenW, continuation.Parts, available, string.Empty,
                    part => MeasureRichText(part, fontForRun, currentRunNamedFont, runFontSize, baseline, options, currentRunFeatureSettings, currentRunHorizontalTextScaling, currentRunCharacterSpacing),
                    options, currentRunBreakRules, cancellationToken);
                if (pendingLeadingSeparator) {
                    double ownRoom = CurrentMaxWidth() + RichTextWidthTolerance - lineWidth - candidateLeading;
                    charactersToLineEnd = completeWordFits && preserveWhitespace && currentRunHyphenation == null && wordWidth > ownRoom &&
                        wordJustificationMode == PdfJustificationMode.Words && WeighsExpansion() && lineLayout == null && fixedCompression <= 0D &&
                        pendingLeadingIsOrdinarySpace && !pendingLeadingIsTab && HasLineText(trialLine) &&
                        wordWidth <= maxWidthPts + RichTextWidthTolerance && options?.SplitWordsAtLineEnd != false
                            ? FindPreferredDash(tokenProbe!, ownRoom, wordWidth, completeWordCapacity!.Value, FindOwnDash) : null;
                }
                bool splitsAtDash = charactersToLineEnd > 0;
                if (charactersToLineEnd is { } remaining) {
                    completeWordFits = false;
                    preferEarlierWordBreak = remaining == 0;
                    charactersToLineEnd = remaining >= token.Length && remaining > 0 ? remaining - token.Length : null;
                }
                eastAsianLineEnd = startsWord ? null : eastAsianLineEnd;
                if (token.Length > 0) eastAsianLineEnd ??= PlanEastAsianLineEnd(token, continuation.Parts, candidateLeading, candidateBoundary, startsWord);
                int? plannedLineEnd = token.Length > 0 ? eastAsianLineEnd : null;
                bool plansWholeToken = plannedLineEnd >= token.Length;
                eastAsianLineEnd = plansWholeToken && continuation.Parts != null ? plannedLineEnd - token.Length : null;
                if (plannedLineEnd.HasValue) {
                    charactersToLineEnd = null;
                    completeWordFits = plannedLineEnd > 0;
                    preferEarlierWordBreak = plannedLineEnd == 0;
                }
                if (completeWordFits && !preferEarlierWordBreak && preserveWhitespace && !pendingLeadingIsTab && pendingSpaceFragments.Count > 0) {
                    // Trial the complete word before natural-width clipping can discard
                    // its authored separators. Commit their full natural advances only.
                    AppendRetainedSpaceFragments(ref pendingLeadingAdvance);
                    ResetPendingLeading();
                }
                // The spaces before a word that does not fit are clipped at the line end, which leaves it no more room.
                bool completeWordOverflows = completeWordCapacity.HasValue && !completeWordFits && (startsWord || splitsAtDash) && !pendingLeadingIsTab &&
                    preserveWhitespace && HasLineText(trialLine) &&
                    wordWidth <= maxWidthPts + RichTextWidthTolerance && !token.Any(IsEastAsianText);
                bool spacesEndedLine = false;
                if (preserveWhitespace && !pendingLeadingIsTab && pendingSpaceFragments.Count > 0 && (token.Length > 0 || hadNewline)) {
                    // Retain the originating runs, including clipped portions of literal
                    // spaces, so a later cell/column continuation can remeasure them.
                    if (pendingLeadingAdvance <= 0.001D) {
                        AppendRetainedSpaceFragments(ref pendingLeadingAdvance);
                    }
                    while (pendingLeadingAdvance > 0.001D) {
                        double available = CurrentMaxWidth() - lineWidth;
                        if (available <= 0.001D) {
                            // Imported indentation can clamp a measurement frame to
                            // effectively zero width. Flow spaces cannot create capacity.
                            if (!preformattedWhitespace && CurrentMaxWidth() <= 0.001D) break;
                            StartNewLine();
                            spacesEndedLine = true;
                            PrepareLineFrame(RunLineHeight(runLineBoxSize));
                            // Flow separators that overflow a completed line do
                            // not become indentation on its continuation.
                            if (!preformattedWhitespace) break;
                            available = CurrentMaxWidth();
                            if (available <= 0.001D) {
                                if (!preformattedWhitespace) break;
                                throw new InvalidOperationException("No width is available for preserved text spacing.");
                            }
                        }
                        double sourceAdvance = Math.Min(available, pendingLeadingAdvance);
                        double advance = sourceAdvance;
                        AppendRetainedSpaceFragments(ref advance, clipped: true);
                        // The word after these spaces sizes the line only when it joins the line itself.
                        if (!HasLineText(lines[lines.Count - 1])) RegisterLineHeight(runLineBoxSize);
                        pendingLeadingAdvance -= sourceAdvance;
                        // Spaces that run past the end of the line leave no room for the next word, however far the kept ones could give way.
                        if (compressWordSpaces && !preformattedWhitespace && pendingLeadingAdvance > 0.001D) preferEarlierWordBreak = true;
                        if (!preformattedWhitespace) break;
                    }
                    ResetPendingLeading();
                }
                var lastLine = lines[lines.Count - 1];
                double needed = lastLine.Count == 0 && !preserveWhitespace ? tokenW : pendingLeadingAdvance + tokenW;
                double currentMaxWidth = CurrentMaxWidth();
                if (plannedLineEnd == 0) {
                    // Spaces after a full line have ended it already.
                    if (!spacesEndedLine) {
                        lineWidth -= DropEndingAutomaticGap(lastLine, token[0]);
                        EndLineBeforeWord(lastLine);
                    }
                    ResetPendingLeading();
                    oversizedWordContinuation = false;
                    resumedWordStart = wordStart;
                    idx = tokenStart;
                    continue;
                }

                // A list prefix consumes part of the wider hanging first line.
                // Plan its first word against the remaining frame so a later
                // hyphen/CJK chunk can use the narrower continuation frame.
                // Imported text without East Asian line breaks moves the word to the next line instead.
                if (!completeWordFits && lastLine.Count > 0 && pendingLeadingAdvance == 0D &&
                    !(breaksIdeographsAsLetters && token.Any(IsEastAsianText)) && lineWidth + tokenW > currentMaxWidth &&
                    lastLine[lastLine.Count - 1].InlineElement is PdfInlineBox { IsTextSpacer: true } &&
                    TryAppendMultilingualLongToken(token, bold, italic, underline, strike, underlineStyle, strikethroughStyle,
                        color, backgroundColor, uri, destinationName, contents, fontForRun, runFontSize, baseline,
                        Math.Max(0D, currentMaxWidth - lineWidth))) {
                    if (hadNewline) {
                        oversizedWordContinuation = false;
                        MarkCurrentLineHardBreak(CreateRichLineBreakSegment(run, fontForRun, runFontSize, currentRunNamedFont));
                        StartNewLine(forceRow: true);
                        ResetPendingLeading();
                    } else if (nextWs != -1) {
                        SetPendingSeparator(text[nextWs] == '\t', spaceW, tabAlignment, tabLeader);
                    }
                    continue;
                }

                // Beside a floating exclusion a row's interval can be narrower than the line. A word with no
                // break opportunity that fits a whole line asks for a row with room for it, as Word moves it,
                // instead of breaking to fit the interval it happens to be in. Text with break opportunities
                // still breaks at them across the intervals.
                bool keepWordWhole = (rowComposition != null || lineLayout != null) && token.Length > 0 &&
                    OfficeTextLineBreaks.GetBreakPositions(token, allowCjkBreaks: true, cancellationToken).Count == 0;
                if (keepWordWhole && !completeWordFits && !oversizedWordContinuation && lastLine.Count == 0 &&
                    tokenW > currentMaxWidth + RichTextWidthTolerance && tokenW <= maxWidthPts + RichTextWidthTolerance) {
                    PrepareLineFrame(RunLineHeight(wordFontSize), tokenW);
                    lastLine = lines[lines.Count - 1];
                    currentMaxWidth = CurrentMaxWidth();
                }
                // A word after others on the row wraps to a row that asks for its width, so only a word
                // wider than a whole line is oversized there.
                double wordCapacity = keepWordWhole && lastLine.Count > 0 ? maxWidthPts : currentMaxWidth;
                bool continuesOversizedWord = !plannedLineEnd.HasValue && oversizedWordContinuation && !pendingLeadingSeparator && lastLine.Count > 0;
                oversizedWordContinuation |= !completeWordFits && wordWidth > Math.Min(wordCapacity, maxWidthPts) + RichTextWidthTolerance;
                double continuationBoundary = continuesOversizedWord ? runKerning.MeasureBoundary(lastLine, tokenProbe) : 0D;
                double MeasureToken(string part) => MeasureRichText(part, fontForRun, currentRunNamedFont, runFontSize, baseline, options, currentRunFeatureSettings, currentRunHorizontalTextScaling, currentRunCharacterSpacing);
                // The room text needs at the line end, where punctuation marks can give way.
                Func<string, double> MeasureAtLineEnd(string text) => FitsPunctuation(text) ? PunctuationFitMeasure(text, startsLine: false, MeasureToken) : MeasureToken;
                // East Asian text without spaces is one long word here. The line ends before a run when it may end there and
                // the text up to the next break, which can lie in a later run, does not fit.
                if (continuesOversizedWord && options?.BreaksBetweenIdeographs == true && token.Length > 0 &&
                    StartsBreakThatOverflows(GetUnfinishedWord(lastLine), token, tokenW, continuation.Parts,
                        currentMaxWidth + RichTextWidthTolerance - lineWidth - continuationBoundary,
                        MeasureAtLineEnd(token))) {
                    StartNewLine();
                    lastLine = lines[lines.Count - 1];
                    currentMaxWidth = CurrentMaxWidth();
                    continuesOversizedWord = false;
                    continuationBoundary = 0D;
                }
                // An imported word wider than the line, such as a web address, starts on the current line when a part of it
                // that ends in a hyphen fits there.
                bool startsHyphenated = (currentRunHyphenation != null || preserveWhitespace || currentRunBreakRules?.OnlyDashes == true) && !completeWordFits && tokenW > wordCapacity + RichTextWidthTolerance &&
                    lastLine.Count > 0 && !continuesOversizedWord && !pendingLeadingIsTab && (preserveWhitespace || continuation.Width <= 0D) &&
                    TrySplitTokenAtLineEnd(token, currentMaxWidth + RichTextWidthTolerance + HyphenationCompression(tokenProbe) - lineWidth -
                            (pendingLeadingSeparator ? pendingLeadingAdvance : runKerning.MeasureBoundary(lastLine, tokenProbe)), options,
                        whitespaceMode == PdfTextWhitespaceMode.Preserve,
                        part => MeasureRichText(part, fontForRun, currentRunNamedFont, runFontSize, baseline, options, currentRunFeatureSettings, currentRunHorizontalTextScaling, currentRunCharacterSpacing),
                        out _, out _, out _, out _, LineEndHyphenation(), wordStart, string.Empty, currentRunBreakRules, cancellationToken);
                bool breaksAtDashesOnly = (followsWordLines || currentRunBreakRules?.OnlyDashes == true) && token.Length > 0 && !HasUnspacedScript(token);
                if (!startsHyphenated && !completeWordFits && (tokenW > (continuesOversizedWord ? currentMaxWidth : wordCapacity) + RichTextWidthTolerance ||
                    continuesOversizedWord && lineWidth + tokenW + continuationBoundary > currentMaxWidth + RichTextWidthTolerance)) {
                    if (lastLine.Count > 0 && !continuesOversizedWord) { StartNewLine(); lastLine = lines[lines.Count - 1]; }
                    ResetPendingLeading();
                    if (TryAppendSoftLineBreakLongToken(token, bold, italic, underline, strike, underlineStyle, strikethroughStyle, color, backgroundColor, uri, destinationName, contents, fontForRun, runFontSize, baseline)) {
                        if (hadNewline) {
                        oversizedWordContinuation = false;
                            MarkCurrentLineHardBreak(CreateRichLineBreakSegment(run, fontForRun, runFontSize, currentRunNamedFont));
                            StartNewLine(forceRow: true);
                            ResetPendingLeading();
                        } else if (nextWs != -1) {
                            bool hadTab = text[nextWs] == '\t';
                            SetPendingSeparator(hadTab, spaceW, tabAlignment, tabLeader);
                        }
                        continue;
                    }

                    if (!breaksAtDashesOnly && TryAppendDelimitedLongToken(token, bold, italic, underline, strike, underlineStyle, strikethroughStyle, color, backgroundColor, uri, destinationName, contents, fontForRun, runFontSize, baseline)) {
                        if (hadNewline) {
                        oversizedWordContinuation = false;
                            MarkCurrentLineHardBreak(CreateRichLineBreakSegment(run, fontForRun, runFontSize, currentRunNamedFont));
                            StartNewLine(forceRow: true);
                            ResetPendingLeading();
                        } else if (nextWs != -1) {
                            bool hadTab = text[nextWs] == '\t';
                            SetPendingSeparator(hadTab, spaceW, tabAlignment, tabLeader);
                        }
                        continue;
                    }

                    if (TryAppendHyphenatedLongToken(token, bold, italic, underline, strike, underlineStyle, strikethroughStyle, color, backgroundColor, uri, destinationName, contents, fontForRun, runFontSize, baseline, wordStart, out int hyphenatedLength)) {
                        if (hyphenatedLength < token.Length) {
                            idx = ResumeWord(text, wordStart, tokenStart, hyphenatedLength);
                        } else if (hadNewline) {
                        oversizedWordContinuation = false;
                            MarkCurrentLineHardBreak(CreateRichLineBreakSegment(run, fontForRun, runFontSize, currentRunNamedFont));
                            StartNewLine(forceRow: true);
                            ResetPendingLeading();
                        } else if (nextWs != -1) {
                            bool hadTab = text[nextWs] == '\t';
                            SetPendingSeparator(hadTab, spaceW, tabAlignment, tabLeader);
                        }
                        continue;
                    }

                    if (!breaksAtDashesOnly && !(breaksIdeographsAsLetters && token.Any(IsEastAsianText)) && TryAppendMultilingualLongToken(token, bold, italic, underline, strike, underlineStyle, strikethroughStyle, color, backgroundColor, uri, destinationName, contents, fontForRun, runFontSize, baseline)) {
                        if (hadNewline) {
                        oversizedWordContinuation = false;
                            MarkCurrentLineHardBreak(CreateRichLineBreakSegment(run, fontForRun, runFontSize, currentRunNamedFont));
                            StartNewLine(forceRow: true);
                            ResetPendingLeading();
                        } else if (nextWs != -1) {
                            bool hadTab = text[nextWs] == '\t';
                            SetPendingSeparator(hadTab, spaceW, tabAlignment, tabLeader);
                        }
                        continue;
                    }

                    IReadOnlyList<int>? emergencyBoundaries = GetEmergencyWrapBoundaries(token);
                    int emergencyIndex = 0;
                    int pos = 0;
                    bool mayMeasureBoundary = currentRunFeatureSettings.TryGetValue("kern", out int chunkKerning) && chunkKerning > 0
                        && (options?.TextShapingProviderSnapshot == null || ReferenceEquals(options.TextShapingProviderSnapshot, OfficeManagedTextShapingProvider.Instance));
                    bool measureKernedChunks = mayMeasureBoundary && !OfficeManagedTextShaper.RequiresComplexLayout(token);
                    const int kernedChunkContext = 16;
                    // The document's limits are checked again on every line, so after a line that may not end in a hyphen the next one can.
                    bool resumesHyphenation = HyphenatesByLine() && GetValidHyphenationBreakpoints(token, options, currentRunHyphenation, wordStart).Length > 0;
                    bool brokeLine = false;
                    while (pos < token.Length && !(resumesHyphenation && brokeLine)) {
                        cancellationToken.ThrowIfCancellationRequested();
                        int take = 0;
                        double chunkW = 0, chunkTextWidth = 0D, chunkBoundary = 0D;
                        int firstEmergencyIndex = emergencyIndex;
                        PrepareLineFrame(RunLineHeight(runLineBoxSize));
                        currentMaxWidth = CurrentMaxWidth();
                        double availableChunkWidth = currentMaxWidth - lineWidth;
                        while (pos + take < token.Length) {
                            if (((pos + take) & 255) == 0) cancellationToken.ThrowIfCancellationRequested();
                            int scalarLength = emergencyBoundaries == null
                                ? 1 : emergencyBoundaries[emergencyIndex + 1] - (pos + take);
                            // Kerning and ligatures join a character with the few before it, so only those are measured again with it.
                            // The work then grows with the length of the word, however many of its characters a line holds.
                            int joined = !measureKernedChunks ? 0 : emergencyBoundaries == null ? Math.Min(take, kernedChunkContext)
                                : pos + take - emergencyBoundaries[Math.Max(firstEmergencyIndex, emergencyIndex - kernedChunkContext)];
                            double MeasureChunkPart(int length) => MeasureRichText(token.Substring(pos + take - joined, length), fontForRun, currentRunNamedFont, runFontSize, baseline, options, currentRunFeatureSettings, currentRunHorizontalTextScaling, currentRunCharacterSpacing);
                            double textWidth = chunkTextWidth + MeasureChunkPart(joined + scalarLength) - (joined > 0 ? MeasureChunkPart(joined) : 0D);
                            // A new line has no cross-run boundary, and only the start of the chunk meets the text before it.
                            if (lastLine.Count > 0 && mayMeasureBoundary && emergencyIndex - firstEmergencyIndex <= kernedChunkContext) {
                                chunkBoundary = runKerning.MeasureBoundary(lastLine,
                                    CreateRunKerningProbe(token.Substring(pos, take + scalarLength), run, baseFont, fontSize, options));
                            }
                            double candidateWidth = textWidth + chunkBoundary;
                            if ((take > 0 || lastLine.Count > 0) && candidateWidth > availableChunkWidth + RichTextWidthTolerance) {
                                break;
                            }

                            chunkW = candidateWidth;
                            chunkTextWidth = textWidth;
                            take += scalarLength;
                            emergencyIndex++;
                            if (chunkW >= availableChunkWidth) {
                                break;
                            }
                        }

                        // Wide spaces hang past the end of the line, also when a font of their own makes them a run of their own.
                        if (breaksAtDashesOnly && followsWordLines && (take > 0 || lastLine.Count > 0))
                            while (pos + take < token.Length && PdfTextLineBreakRules.IsWideSpace(token[pos + take]) &&
                                (emergencyBoundaries == null || emergencyBoundaries[emergencyIndex + 1] == pos + take + 1)) { take++; emergencyIndex++; }

                        // The dash itself can stand past the end of a spreadsheet's line.
                        if (currentRunBreakRules?.OnlyDashes == true && take > 0 && pos + take + 1 < token.Length && token[pos + take] == '-' &&
                            (emergencyBoundaries == null || emergencyBoundaries[emergencyIndex + 1] == pos + take + 1)) { take++; emergencyIndex++; }

                        // Imported text ends the line at the last dash that fits, and between any characters only without one.
                        if (breaksAtDashesOnly && take > 0 && DashInside(pos, take) is > 0 and var dashed) {
                            take = dashed;
                            chunkW = MeasureRichText(token.Substring(pos, take), fontForRun, currentRunNamedFont, runFontSize, baseline, options, currentRunFeatureSettings, currentRunHorizontalTextScaling, currentRunCharacterSpacing);
                            if (emergencyBoundaries != null)
                                while (emergencyIndex > 0 && emergencyBoundaries[emergencyIndex] > pos + take) emergencyIndex--;
                        }

                        if (take == 0) {
                            if (lastLine.Count > 0) {
                                StartNewLine(); lastLine = lines[lines.Count - 1];
                                continue;
                            }
                            take = emergencyBoundaries == null ? 1 : emergencyBoundaries[emergencyIndex + 1] - pos;
                            emergencyIndex++;
                            chunkW = MeasureRichText(token.Substring(pos, take), fontForRun, currentRunNamedFont, runFontSize, baseline, options, currentRunFeatureSettings, currentRunHorizontalTextScaling, currentRunCharacterSpacing);
                        }

                        string chunk = token.Substring(pos, take);
                        double measuredChunkWidth = MeasureRichText(chunk, fontForRun, currentRunNamedFont, runFontSize, baseline, options, currentRunFeatureSettings, currentRunHorizontalTextScaling, currentRunCharacterSpacing);
                        lastLine.Add(new RichSeg(chunk, bold, italic, underline, strike, color, backgroundColor, uri, destinationName, contents, fontForRun, runFontSize, baseline, measuredChunkWidth, namedFont: currentRunNamedFont, underlineStyle: underlineStyle, strikethroughStyle: strikethroughStyle, decorationColor: currentRunDecorationColor, featureSettings: currentRunFeatureSettings, horizontalTextScaling: currentRunHorizontalTextScaling, characterSpacing: currentRunCharacterSpacing, contributesLineBoxDescent: currentRunContributesDescent, formField: currentTextRun?.FormField, layoutAnchor: currentTextRun?.LayoutAnchor, sourceText: currentTextRun?.SourceText, baselineShift: currentTextRun?.BaselineShift ?? 0D, scriptLineBox: currentTextRun?.ScriptLineBox ?? default, footnoteReference: currentTextRun?.FootnoteReference));
                        RegisterLineHeight(runLineBoxSize);
                        lineWidth += chunkW;
                        pos += take;
                        if (pos < token.Length) { StartNewLine(); lastLine = lines[lines.Count - 1]; brokeLine = true; }
                    }
                    if (pos < token.Length) {
                        idx = ResumeWord(text, wordStart, tokenStart, pos);
                        continue;
                    }

                    // The length of the text up to the last dash before the line end, when the line cannot hold the word up to its next dash.
                    int DashInside(int start, int length) {
                        PdfTextLineBreakRules rules = currentRunBreakRules ?? GetDefaultLineBreakRules(options);
                        int end = start + length;
                        if (end == token.Length) {
                            if (continuation.Parts == null || rules.BreaksBetween(token[end - 1], continuation.Parts[0].Text, 0,
                                continuation.Parts[0].LineBreakRules ?? GetDefaultLineBreakRules(options))) return 0;
                            double room = CurrentMaxWidth() + RichTextWidthTolerance - lineWidth - chunkWidthOf(start, length);
                            if (FindDashBreakAcrossRuns(string.Empty, 0D, continuation.Parts, room, string.Empty, _ => 0D, options, null, cancellationToken).Consumed > 0 ||
                                continuation.Width <= room) return 0;
                        }
                        for (int index = Math.Min(end, token.Length - 1); index > start; index--)
                            if (rules.BreaksBetween(token[index - 1], token, index) && (token[index - 1] != PdfTextLineBreakRules.OptionalHyphen ||
                                chunkWidthOf(start, index - start) + chunkHyphenWidth() <= CurrentMaxWidth() + RichTextWidthTolerance - lineWidth)) return index - start;
                        return 0;
                    }

                    // A line that ends at an optional hyphen shows it.
                    double chunkHyphenWidth() =>
                        MeasureRichText("-", fontForRun, currentRunNamedFont, runFontSize, baseline, options, currentRunFeatureSettings, currentRunHorizontalTextScaling, currentRunCharacterSpacing);
                    double chunkWidthOf(int start, int length) =>
                        MeasureRichText(token.Substring(start, length), fontForRun, currentRunNamedFont, runFontSize, baseline, options, currentRunFeatureSettings, currentRunHorizontalTextScaling, currentRunCharacterSpacing);
                    if (hadNewline) {
                        oversizedWordContinuation = false;
                        MarkCurrentLineHardBreak(CreateRichLineBreakSegment(run, fontForRun, runFontSize, currentRunNamedFont));
                        StartNewLine(forceRow: true);
                        ResetPendingLeading();
                    } else if (nextWs != -1) {
                        bool hadTab = text[nextWs] == '\t';
                        SetPendingSeparator(hadTab, spaceW, tabAlignment, tabLeader);
                    }
                    continue;
                }
                if (token.Length > 0 && pendingLeadingIsTab) {
                    ResolvePendingLeadingTabForCurrentLine(wordWidth, spaceW, token, fontForRun, runFontSize, baseline, tabField);
                    RevalidateLeadingTabFrame(RunLineHeight(wordFontSize), wordWidth, spaceW, token, fontForRun, runFontSize, baseline, tabField);
                    lastLine = lines[lines.Count - 1];
                    currentMaxWidth = CurrentMaxWidth();
                }
                // Formatting boundaries do not introduce a word-break opportunity.
                // Reserve the rest of a word spanning runs when it fits a fresh line.
                // A word wider than the line starts on a line of its own as well, unless a part of it that can end a line fits.
                bool startsOversizedWord = followsWordLines && continuation.Width > 0D && lastLine.Count > 0 && !pendingLeadingIsTab &&
                    startsWordPart && !BreaksAfterInnerSpace(token);
                double wrappingWidth = completeWordFits || startsOversizedWord ||
                    !oversizedWordContinuation && wordWidth <= Math.Min(currentMaxWidth, maxWidthPts) + RichTextWidthTolerance ? wordWidth : tokenW;
                double boundaryAdvance = !pendingLeadingSeparator && lastLine.Count > 0
                    ? runKerning.MeasureBoundary(lastLine, tokenProbe) : 0D;
                // The line can also end at a hyphen or dash in a later run of the word: the text up to it stays on this line.
                string unfinishedWord = preserveWhitespace && !pendingLeadingSeparator ? GetUnfinishedWord(lastLine) : string.Empty;
                bool continuesWord = unfinishedWord.Length > 0 && !StartsAtLineEndBreak(unfinishedWord, token, options, PrecedingBreakRules(), currentRunBreakRules, cancellationToken);
                double partAvailable = currentMaxWidth + RichTextWidthTolerance - lineWidth - boundaryAdvance -
                    (pendingLeadingSeparator ? pendingLeadingAdvance : 0D);
                double MeasurePart(string part) => MeasureRichText(part, fontForRun, currentRunNamedFont, runFontSize, baseline, options, currentRunFeatureSettings, currentRunHorizontalTextScaling, currentRunCharacterSpacing);
                (int Consumed, double Width) FindRunsBreak(double available) => FindDashBreakAcrossRuns(token, tokenW, continuation.Parts, available,
                    unfinishedWord, MeasurePart, options, currentRunBreakRules, cancellationToken);
                int acrossRunsBreak = preserveWhitespace && continuation.Width > 0D && token.Length > 0 &&
                    (lastLine.Count > 0 || wordWidth > currentMaxWidth) && !pendingLeadingIsTab && !preferEarlierWordBreak && options?.SplitWordsAtLineEnd != false &&
                    (splitsAtDash || MinimumCandidateWidth(tokenProbe, continuation.Parts, lineWidth + pendingLeadingAdvance + wordWidth + boundaryAdvance) > currentMaxWidth + RichTextWidthTolerance)
                        ? FindRunsBreak(partAvailable + DashBreakCompression(tokenProbe, partAvailable, continuesWord, FindRunsBreak)).Consumed
                        : 0;
                if (acrossRunsBreak >= token.Length)
                    wrappingWidth = acrossRunsBreak > 0 && acrossRunsBreak == token.Length && PdfTextLineBreakRules.IsWideSpace(token[token.Length - 1])
                        ? MeasurePart(PdfTextLineBreakRules.WithoutEndingWideSpaces(token)) : tokenW;
                needed = lastLine.Count == 0
                    ? (pendingLeadingIsTab || preserveWhitespace ? pendingLeadingAdvance + wrappingWidth : wrappingWidth)
                    : pendingLeadingAdvance + wrappingWidth;
                void AppendWordPart(string part, double partWidth, bool addsHyphen) {
                    List<RichSeg> line = lines[lines.Count - 1];
                    bool splitLeadingSpace = pendingLeadingSeparator && lineWidth != 0D;
                    double splitLeadingAdvance = splitLeadingSpace ? pendingLeadingAdvance : 0D;
                    line.Add(new RichSeg(part, bold, italic, underline, strike, color, backgroundColor, uri, destinationName, contents, fontForRun, runFontSize, baseline, partWidth, splitLeadingSpace, splitLeadingAdvance, pendingLeadingIsExpandable, PdfTabLeaderStyle.None, namedFont: currentRunNamedFont, underlineStyle: underlineStyle, strikethroughStyle: strikethroughStyle, decorationColor: currentRunDecorationColor, featureSettings: currentRunFeatureSettings, horizontalTextScaling: currentRunHorizontalTextScaling, characterSpacing: currentRunCharacterSpacing, contributesLineBoxDescent: currentRunContributesDescent, formField: currentTextRun?.FormField, layoutAnchor: currentTextRun?.LayoutAnchor, sourceText: currentTextRun?.SourceText, baselineShift: currentTextRun?.BaselineShift ?? 0D, scriptLineBox: currentTextRun?.ScriptLineBox ?? default, footnoteReference: currentTextRun?.FootnoteReference, leadingUnderlineStyle: splitLeadingSpace ? pendingLeadingUnderlineStyle : OfficeIMO.OfficeTextDecorationStyle.None, leadingDecorationColor: pendingLeadingDecorationColor, leadingDecorationFontSize: pendingLeadingDecorationFontSize, leadingDecorationTextRise: pendingLeadingDecorationTextRise, leadingStrikethroughStyle: pendingLeadingStrikethroughStyle, leadingSpaceCount: pendingLeadingSpaceCount, leadingIsOrdinarySpace: splitLeadingSpace && pendingLeadingIsOrdinarySpace));
                    line[line.Count - 1].EndsWithAddedHyphen = addsHyphen;
                    RegisterLineHeight(runLineBoxSize);
                    lineWidth += partWidth + splitLeadingAdvance;
                    ResetPendingLeading();
                }
                if (plannedLineEnd is { } planned && planned < token.Length) {
                    AppendWordPart(token.Substring(0, planned), MeasurePart(token.Substring(0, planned)), addsHyphen: false);
                    StartNewLine();
                    idx = ResumeWord(text, wordStart, tokenStart, planned);
                    continue;
                }
                bool fitsPunctuation = !plannedLineEnd.HasValue && FitsPunctuation(token);
                Func<string, double> measureAtEnd = fitsPunctuation ? MeasureAtLineEnd(token) : MeasurePart;
                // The marks of the line make room for all of the text.
                bool fitsWithMarks = plansWholeToken || fitsPunctuation && continuation.Width <= 0D && !pendingLeadingIsTab && measureAtEnd(token) <= partAvailable;
                (int Consumed, double Width) FindTokenBreak(double available) => TrySplitTokenAtLineEnd(token, available, options,
                    whitespaceMode == PdfTextWhitespaceMode.Preserve, measureAtEnd, out _, out double width, out int consumed, out _,
                    null, wordStart, unfinishedWord, currentRunBreakRules, cancellationToken) ? (consumed, width) : (0, 0D);
                // A word that overflows the line end wraps at its last fitting Unicode line-break
                // opportunity (hyphen, solidus, CJK boundary) or opt-in hyphenation point, unless the
                // options keep a word that fits a fresh line whole.
                completeWordOverflows &= ReferenceEquals(lastLine, trialLine);
                if (!fitsWithMarks && (completeWordOverflows || acrossRunsBreak > 0 || MinimumCandidateWidth(tokenProbe, continuation.Parts, lineWidth + needed + boundaryAdvance) > currentMaxWidth + RichTextWidthTolerance) &&
                    (lastLine.Count > 0 || acrossRunsBreak > 0)
                    && token.Length > 1 && acrossRunsBreak < token.Length && (continuation.Width <= 0D || acrossRunsBreak > 0) && !pendingLeadingIsTab
                    && (options?.SplitWordsAtLineEnd != false || wrappingWidth > maxWidthPts + RichTextWidthTolerance)
                    && TrySplitTokenAtLineEnd(token, partAvailable + DashBreakCompression(tokenProbe, partAvailable, continuesWord, FindTokenBreak), options,
                        whitespaceMode == PdfTextWhitespaceMode.Preserve, measureAtEnd,
                        out string splitHead, out double splitHeadWidth, out int splitConsumed, out bool splitAddsHyphen, LineEndHyphenation(), wordStart, unfinishedWord, currentRunBreakRules, cancellationToken)) {
                    if (fitsPunctuation) splitHeadWidth = MeasurePart(splitHead);
                    AppendWordPart(splitHead, splitHeadWidth, splitAddsHyphen);
                    StartNewLine();
                    // The rest of a word that goes on in the next run is weighed again with that run.
                    if (startsHyphenated || preserveWhitespace && continuation.Width > 0D) {
                        idx = ResumeWord(text, wordStart, tokenStart, splitConsumed);
                        continue;
                    }
                    token = token.Substring(splitConsumed);
                    tokenW = MeasureRichText(token, fontForRun, currentRunNamedFont, runFontSize, baseline, options, currentRunFeatureSettings, currentRunHorizontalTextScaling, currentRunCharacterSpacing);
                    PrepareLineFrame(RunLineHeight(runLineBoxSize), tokenW);
                    lastLine = lines[lines.Count - 1];
                    needed = tokenW;
                    currentMaxWidth = CurrentMaxWidth();
                }
                if (!fitsWithMarks && ((preferEarlierWordBreak || completeWordOverflows && acrossRunsBreak < token.Length) && ReferenceEquals(lastLine, trialLine) ||
                     MinimumCandidateWidth(tokenProbe, continuation.Parts, lineWidth + needed + boundaryAdvance) > currentMaxWidth + RichTextWidthTolerance) && lastLine.Count > 0
                    && (token.Length > 0 || whitespaceMode != PdfTextWhitespaceMode.Preserve)) {
                    EndLineBeforeWord(lastLine);
                    // The next line can enter a narrower floating frame. A pending word
                    // that fit the previous frame must obtain enough space again.
                    PrepareLineFrame(RunLineHeight(wordFontSize), Math.Min(wrappingWidth, maxWidthPts));
                    // A word wider than the new line that goes on in the next run can end this line at one of its dashes too.
                    // In the only room beside a drawing in Word 2010 layout, a word is broken when it does not fit.
                    if (!pendingLeadingIsTab && (preserveWhitespace && continuation.Width > 0D && wordWidth > CurrentMaxWidth() + RichTextWidthTolerance ||
                        (rowComposition != null || lineLayout != null) && wrappingWidth <= maxWidthPts + RichTextWidthTolerance && wrappingWidth > CurrentMaxWidth() + RichTextWidthTolerance)) {
                        ResetPendingLeading();
                        oversizedWordContinuation = false;
                        resumedWordStart = wordStart;
                        idx = tokenStart;
                        continue;
                    }
                    if (token.Length > 0 && pendingLeadingIsTab) {
                        ResolvePendingLeadingTabForCurrentLine(wordWidth, spaceW, token, fontForRun, runFontSize, baseline, tabField);
                        RevalidateLeadingTabFrame(RunLineHeight(wordFontSize), wordWidth, spaceW, token, fontForRun, runFontSize, baseline, tabField);
                    }
                }
                if (token.Length > 0) {
                    bool needsLeadingSpace = pendingLeadingSeparator && (lineWidth != 0D || pendingLeadingIsTab || preserveWhitespace);
                    double leadingAdvance = needsLeadingSpace ? pendingLeadingAdvance : 0;
                    var currentLine = lines[lines.Count - 1];
                    double segmentWidth = tokenW + leadingAdvance + (!pendingLeadingSeparator && currentLine.Count > 0
                        ? runKerning.MeasureBoundary(currentLine, tokenProbe) : 0D);
                    var segmentLeader = needsLeadingSpace ? pendingLeadingTabLeader : PdfTabLeaderStyle.None;
                    if (AppendPendingSourceTab(leadingAdvance)) {
                        needsLeadingSpace = false;
                        leadingAdvance = 0D;
                        segmentLeader = PdfTabLeaderStyle.None;
                    }
                    lines[lines.Count - 1].Add(new RichSeg(token, bold, italic, underline, strike, color, backgroundColor, uri, destinationName, contents, fontForRun, runFontSize, baseline, tokenW, needsLeadingSpace, leadingAdvance, pendingLeadingIsExpandable, segmentLeader, namedFont: currentRunNamedFont, underlineStyle: underlineStyle, strikethroughStyle: strikethroughStyle, decorationColor: currentRunDecorationColor, featureSettings: currentRunFeatureSettings, horizontalTextScaling: currentRunHorizontalTextScaling, characterSpacing: currentRunCharacterSpacing, contributesLineBoxDescent: currentRunContributesDescent, formField: currentTextRun?.FormField, layoutAnchor: currentTextRun?.LayoutAnchor, sourceText: currentTextRun?.SourceText, baselineShift: currentTextRun?.BaselineShift ?? 0D, scriptLineBox: currentTextRun?.ScriptLineBox ?? default, footnoteReference: currentTextRun?.FootnoteReference, leadingTabStop: pendingLeadingIsTab ? pendingLeadingTabStop : null, leadingUnderlineStyle: needsLeadingSpace ? pendingLeadingUnderlineStyle : OfficeIMO.OfficeTextDecorationStyle.None, leadingDecorationColor: pendingLeadingDecorationColor, leadingDecorationFontSize: pendingLeadingDecorationFontSize, leadingDecorationTextRise: pendingLeadingDecorationTextRise, leadingStrikethroughStyle: pendingLeadingStrikethroughStyle, leadingIsTab: pendingLeadingIsTab, leadingTabAlignment: pendingLeadingTabAlignment, leadingSpaceCount: pendingLeadingSpaceCount, leadingIsOrdinarySpace: pendingLeadingIsOrdinarySpace).WithSourceTabRun(
                        pendingLeadingIsTab ? pendingTabSourceStyle?.SourceTabRun : null));
                    RegisterLineHeight(runLineBoxSize);
                    lineWidth += segmentWidth;
                    ResetPendingLeading();
                }
                if (hadNewline) {
                    oversizedWordContinuation = false;
                    // The break's own font sizes and frames only a line it leaves empty.
                    bool endsPictureLine = IsMarkedPictureLine(lines[lines.Count - 1]);
                    if (!endsPictureLine && !HasLineText(lines[lines.Count - 1])) {
                        PrepareLineFrame(RunLineHeight(runLineBoxSize));
                        RegisterLineHeight(runLineBoxSize);
                    }
                    MarkCurrentLineHardBreak(CreateRichLineBreakSegment(run, fontForRun, runFontSize, currentRunNamedFont,
                        contributesLineBoxDescent: !endsPictureLine));
                    rowComposition?.StartRowBelowFloats(run.FloatClearance);
                    StartNewLine(forceRow: true);
                    ResetPendingLeading();
                } else if (nextWs != -1) {
                    bool hadTab = text[nextWs] == '\t';
                    SetPendingSeparator(hadTab, spaceW, tabAlignment, tabLeader);
                    // Behind a space every further one only adds to the pending spaces. The last goes the usual way.
                    if (token.Length == 0 && text[nextWs] == ' ' && whitespaceMode == PdfTextWhitespaceMode.Preserve) {
                        for (; idx + 1 < text.Length && text[idx] == ' ' && text[idx + 1] == ' '; idx++)
                            SetPendingSeparator(hadTab: false, spaceW, tabAlignment, tabLeader);
                    }
                }
            }
        }
        List<RichSeg>? paragraphEndSpaces = EndLineAtSpaces();
        RetainRunProvenance();
        if (invisibleFootnoteAnchors != null) {
            // Wrapping can discard a trailing space after it consumed the buffered
            // reference. Only surviving fragments establish actual line ownership.
            var survivingOrigins = new HashSet<RichSeg>(lines.SelectMany(line => line)
                .Where(segment => segment.FootnoteReference != null && segment.FootnoteReferenceOrigin != null)
                .Select(segment => segment.FootnoteReferenceOrigin!));
            foreach (var anchor in invisibleFootnoteAnchors) {
                if (anchor.SpaceStyle != null && survivingOrigins.Contains(anchor.SpaceStyle)) continue;
                int index = anchor.Line.Count;
                if (index > 0 && (anchor.Line[index - 1].EndsWithHardBreak || anchor.Line[index - 1].EndsWithTextSeparator)) index--;
                anchor.Line.Insert(index, anchor.Anchor);
            }
        }
        if (paragraphEndSpaces != null && lines[lines.Count - 1] is { Count: > 0 } endingLine) endingLine[endingLine.Count - 1].EndingSpaces = paragraphEndSpaces;
        if (lines.Count > 0) BindRichLineBarTabs((RichLine)lines[lines.Count - 1], barTabStops,
            CurrentLineOriginOffset(), currentLineHeight - (currentFrame?.Gap ?? 0D));
        // A bar-only paragraph still owns one natural empty line. A trailing
        // newline retains the existing policy and does not invent another line.
        if (lines.Count > 0 && lines[lines.Count - 1].Count == 0 && (barTabStops == null || lines.Count > 1)) { lines.RemoveAt(lines.Count - 1); }
        if (heights.Count < lines.Count) heights.Add(currentLineHeight);
        if (admittedLineWidths.Count < lines.Count) admittedLineWidths.Add(CurrentMaxWidth());
        for (int lineIndex = 0; lineIndex < lines.Count; lineIndex++) {
            var line = (RichLine)lines[lineIndex];
            runKerning.Apply(line);
            if (followsWordLines) HangEndingWideSpaces(line, admittedLineWidths[lineIndex], stretched: false, options);
            if (compressWordSpaces || FitsPunctuationOnLine(line)) BindWordCompressionPlan(line, admittedLineWidths[lineIndex], options, fixedCompression, compressWordSpaces);
            RefreshRichLinePlacementMetrics(line, baseFont, fontSize, options, lineSpacing);
        }
        if (rowComposition != null)
            (lines, heights) = rowComposition.Complete(lines, heights, baseFont, fontSize, options, lineSpacing);
        if (lines.Count > 0 && lines[0] is RichLine firstParagraphBarLine) firstParagraphBarLine.IsFirstParagraphLine = true;
        if (lines.Count > 0 && lines[lines.Count - 1] is RichLine lastParagraphBarLine) lastParagraphBarLine.IsLastParagraphLine = true;
        return (lines, heights);

        double MeasureLongTokenBoundary(string part) => runKerning.MeasureBoundary(lines[lines.Count - 1],
            CreateRunKerningProbe(part, currentTextRun!, baseFont, fontSize, options));

        List<PdfTextTokenChunk>? PlanLongTokenChunks(string token, int[] breakpoints,
            Func<string, double> measure, bool allowFinalOverflow = false, bool appendHyphen = false,
            double? firstChunkWidth = null, Func<string, double>? measureAfterLine = null) {
            double available = firstChunkWidth ?? Math.Max(0D, CurrentMaxWidth() - lineWidth);
            Func<string, double>? firstChunkBoundary = lines[lines.Count - 1].Count == 0 ? null
                : measureAfterLine == null ? MeasureLongTokenBoundary : part => MeasureLongTokenBoundary(part) + measureAfterLine(part) - measure(part);
            var chunks = TryBuildTokenChunks(token, breakpoints, measure, available, maxWidthPts,
                allowFinalOverflow, firstChunkBoundary, appendHyphen, allowSingleChunk: true,
                cancellationToken: cancellationToken);
            if (chunks == null && lines[lines.Count - 1].Count > 0) {
                chunks = TryBuildTokenChunks(token, breakpoints, measure, maxWidthPts, maxWidthPts,
                    allowFinalOverflow, appendHyphen: appendHyphen, allowSingleChunk: true,
                    cancellationToken: cancellationToken);
                if (chunks != null) StartNewLine();
            }
            return chunks;
        }

        // True when the line may end before the token and the text from there to the next break does not fit.
        bool StartsBreakThatOverflows(string unfinished, string token, double tokenWidth, IReadOnlyList<RichSeg>? parts, double available,
            Func<string, double> measure) {
            if (unfinished.Length == 0 || token.Length > 4096 - unfinished.Length) return false;
            int room = 4096 - unfinished.Length - token.Length;
            if (parts != null)
                foreach (RichSeg part in parts.Take(8))
                    if ((room -= part.Text.Length) < 0) return false;
            // A break this far away belongs to a word wider than the line.
            string following = parts == null ? string.Empty : string.Concat(parts.Take(8).Select(part => part.Text));
            string word = unfinished + token + following;
            int start = unfinished.Length, end = word.Length;
            if (!StartsAtLineEndBreak(unfinished, token, options, PrecedingBreakRules(), currentRunBreakRules, cancellationToken)) return false;
            PdfTextLineBreakRules rules = GetDefaultLineBreakRules(options);
            double hyphen = 0D;
            foreach (KeyValuePair<int, bool> candidate in GetLineEndBreakPositions(word, "", dashBreaksOnly: true, ideographicBreaks: true, rules, cancellationToken, RulesAt))
                if (candidate.Key > start) {
                    end = candidate.Key;
                    if (candidate.Value && end < word.Length) hyphen = measure("-");
                    break;
                }
            // Wide spaces hang past the end of the line.
            while (end > start && PdfTextLineBreakRules.IsWideSpace(word[end - 1])) end--;
            if (end == start) return false;
            // Each run of the word decides for its own characters.
            PdfTextLineBreakRules RulesAt(int index) {
                index -= start;
                if (index < 0) return PrecedingBreakRules() ?? rules;
                if (index < token.Length) return currentRunBreakRules ?? rules;
                index -= token.Length;
                int part = 0;
                while (index >= parts![part].Text.Length) index -= parts[part++].Text.Length;
                return parts[part].LineBreakRules ?? rules;
            }
            if (end - start < token.Length) return measure(token.Substring(0, end - start)) + hyphen > available;
            double width = tokenWidth + hyphen;
            int next = start + token.Length;
            for (int index = 0; index < 8 && next < end; index++) {
                RichSeg part = parts![index];
                string text = part.Text.Length > end - next ? part.Text.Substring(0, end - next) : part.Text;
                width += MeasureRichText(text, part.Font, part.NamedFont, part.FontSize, part.Baseline, options,
                    part.FeatureSettings, part.HorizontalTextScaling, part.CharacterSpacing, part.TextDirection);
                next += text.Length;
            }
            return width > available;
        }

        bool TryAppendSoftLineBreakLongToken(
            string token,
            bool bold,
            bool italic,
            bool underline,
            bool strike,
            OfficeIMO.OfficeTextDecorationStyle underlineStyle,
            OfficeIMO.OfficeTextDecorationStyle strikethroughStyle,
            global::OfficeIMO.OfficeColor? color,
            global::OfficeIMO.OfficeColor? backgroundColor,
            string? uri,
            string? destinationName,
            string? contents,
            PdfStandardFont font,
            double runFontSize,
            OfficeTextBaseline baseline) {
            var chunks = PlanLongTokenChunks(token, GetValidSoftLineBreakpoints(token, options),
                part => MeasureRichText(part, font, currentRunNamedFont, runFontSize, baseline, options,
                    currentRunFeatureSettings, currentRunHorizontalTextScaling, currentRunCharacterSpacing), allowFinalOverflow: true);

            if (chunks == null) {
                return false;
            }

            for (int chunkIndex = 0; chunkIndex < chunks.Count; chunkIndex++) {
                PdfTextTokenChunk chunk = chunks[chunkIndex];
                PrepareLineFrame(RunLineHeight(CurrentRunLineBoxSize(runFontSize)), chunk.Width);
                double boundaryAdvance = MeasureLongTokenBoundary(chunk.Text);
                lines[lines.Count - 1].Add(new RichSeg(chunk.Text, bold, italic, underline, strike, color, backgroundColor, uri, destinationName, contents, font, runFontSize, baseline, chunk.Width, namedFont: currentRunNamedFont, underlineStyle: underlineStyle, strikethroughStyle: strikethroughStyle, decorationColor: currentRunDecorationColor, featureSettings: currentRunFeatureSettings, horizontalTextScaling: currentRunHorizontalTextScaling, characterSpacing: currentRunCharacterSpacing, contributesLineBoxDescent: currentRunContributesDescent, formField: currentTextRun?.FormField, layoutAnchor: currentTextRun?.LayoutAnchor, sourceText: currentTextRun?.SourceText, baselineShift: currentTextRun?.BaselineShift ?? 0D, scriptLineBox: currentTextRun?.ScriptLineBox ?? default, footnoteReference: currentTextRun?.FootnoteReference));
                RegisterLineHeight(CurrentRunLineBoxSize(runFontSize));
                lineWidth += chunk.Width + boundaryAdvance;
                if (chunkIndex + 1 < chunks.Count) {
                    StartNewLine();

                }
            }

            return true;
        }

        bool TryAppendHyphenatedLongToken(
            string token,
            bool bold,
            bool italic,
            bool underline,
            bool strike,
            OfficeIMO.OfficeTextDecorationStyle underlineStyle,
            OfficeIMO.OfficeTextDecorationStyle strikethroughStyle,
            global::OfficeIMO.OfficeColor? color,
            global::OfficeIMO.OfficeColor? backgroundColor,
            string? uri,
            string? destinationName,
            string? contents,
            PdfStandardFont font,
            double runFontSize,
            OfficeTextBaseline baseline,
            string wordStart,
            out int consumed) {
            consumed = token.Length;
            Func<string, double> measure = part => MeasureRichText(part, font, currentRunNamedFont, runFontSize, baseline, options,
                currentRunFeatureSettings, currentRunHorizontalTextScaling, currentRunCharacterSpacing);
            List<PdfTextTokenChunk>? plannedChunks;
            if (HyphenatesByLine()) {
                int[] breakpoints = GetValidHyphenationBreakpoints(token, options, LineEndHyphenation(), wordStart);
                int position = 0, nextBreakpoint = 0;
                long work = Math.Max(4096L, 64L * token.Length);
                if (breakpoints.Length == 0 || !TrySelectTokenChunk(token, breakpoints, measure, Math.Max(0D, CurrentMaxWidth() - lineWidth),
                        lines[lines.Count - 1].Count > 0 ? MeasureLongTokenBoundary : null, appendHyphen: true, allowFinalOverflow: false,
                        ref position, ref nextBreakpoint, ref work, cancellationToken, out PdfTextTokenChunk chunk)) return false;
                plannedChunks = new List<PdfTextTokenChunk> { chunk };
                consumed = position;
            } else {
                plannedChunks = PlanLongTokenChunks(token, GetValidHyphenationBreakpoints(token, options), measure, appendHyphen: true);
            }
            if (plannedChunks == null) return false;
            bool continues = consumed < token.Length;

            for (int chunkIndex = 0; chunkIndex < plannedChunks.Count; chunkIndex++) {
                PdfTextTokenChunk planned = plannedChunks[chunkIndex];
                string selectedText = planned.Text;
                double measuredWidth = MeasureRichText(selectedText, font, currentRunNamedFont, runFontSize, baseline, options, currentRunFeatureSettings, currentRunHorizontalTextScaling, currentRunCharacterSpacing);
                PrepareLineFrame(RunLineHeight(CurrentRunLineBoxSize(runFontSize)), measuredWidth);
                double boundaryAdvance = MeasureLongTokenBoundary(selectedText);
                lines[lines.Count - 1].Add(new RichSeg(selectedText, bold, italic, underline, strike, color, backgroundColor, uri, destinationName, contents, font, runFontSize, baseline, measuredWidth, namedFont: currentRunNamedFont, underlineStyle: underlineStyle, strikethroughStyle: strikethroughStyle, decorationColor: currentRunDecorationColor, featureSettings: currentRunFeatureSettings, horizontalTextScaling: currentRunHorizontalTextScaling, characterSpacing: currentRunCharacterSpacing, contributesLineBoxDescent: currentRunContributesDescent, formField: currentTextRun?.FormField, layoutAnchor: currentTextRun?.LayoutAnchor, sourceText: currentTextRun?.SourceText, baselineShift: currentTextRun?.BaselineShift ?? 0D, scriptLineBox: currentTextRun?.ScriptLineBox ?? default, footnoteReference: currentTextRun?.FootnoteReference));
                lines[lines.Count - 1][lines[lines.Count - 1].Count - 1].EndsWithAddedHyphen = continues || chunkIndex < plannedChunks.Count - 1;
                RegisterLineHeight(CurrentRunLineBoxSize(runFontSize));
                lineWidth += measuredWidth + boundaryAdvance;
                if (continues || chunkIndex < plannedChunks.Count - 1) {
                    StartNewLine();
                }
            }

            return true;
        }

        bool TryAppendDelimitedLongToken(
            string token,
            bool bold,
            bool italic,
            bool underline,
            bool strike,
            OfficeIMO.OfficeTextDecorationStyle underlineStyle,
            OfficeIMO.OfficeTextDecorationStyle strikethroughStyle,
            global::OfficeIMO.OfficeColor? color,
            global::OfficeIMO.OfficeColor? backgroundColor,
            string? uri,
            string? destinationName,
            string? contents,
            PdfStandardFont font,
            double runFontSize,
            OfficeTextBaseline baseline) {
            int[]? boundaries = GetEmergencyWrapBoundaries(token)?.ToArray();
            int[] breakpoints = GetValidLongTokenDelimiterBreakpoints(token, boundaries);
            if (breakpoints.Length == 0) {
                return false;
            }

            int position = 0;
            // The first breakpoint after position, so a long token is not searched again for every line.
            int nextBreakpoint = 0;
            bool startOnFreshLine = false;
            double firstAvailable = Math.Max(0D, CurrentMaxWidth() - lineWidth);
            var plannedChunks = new System.Collections.Generic.List<(string Text, double Width)>();
            while (position < token.Length) {
                int selectedBreak = -1;
                string selectedText = string.Empty;
                double selectedWidth = 0D;
                double maxWidthForChunk = plannedChunks.Count == 0 && !startOnFreshLine ? firstAvailable : maxWidthPts;
                if (TryPlanDelimiterBoundedWordGroup(maxWidthForChunk, out selectedText, out selectedWidth)) {
                    selectedBreak = position + selectedText.Length;
                    plannedChunks.Add((selectedText, selectedWidth));
                    position = selectedBreak;
                    continue;
                }

                while (nextBreakpoint < breakpoints.Length && breakpoints[nextBreakpoint] <= position) nextBreakpoint++;
                for (int index = nextBreakpoint; index <= breakpoints.Length; index++) {
                    int candidate = index < breakpoints.Length ? breakpoints[index] : token.Length;
                    // Every later candidate is longer still.
                    if (IsFarTooWide(candidate - position, maxWidthForChunk)) break;
                    string chunkText = token.Substring(position, candidate - position);
                    if (chunkText.Length == 0) {
                        continue;
                    }

                    double chunkWidth = MeasurePlannedChunk(chunkText);
                    if (chunkWidth <= maxWidthForChunk || selectedBreak < 0) {
                        if (chunkWidth <= maxWidthForChunk) {
                            selectedBreak = candidate;
                            selectedText = chunkText;
                            selectedWidth = chunkWidth;
                        }
                    }

                    if (chunkWidth > maxWidthForChunk && selectedBreak >= 0) {
                        break;
                    }
                }

                if (selectedBreak > position &&
                    selectedBreak < token.Length &&
                    CanExtendDelimitedIdentifierChunk(token, selectedBreak)) {
                    TryExtendIdentifierChunkToAvailableWidth(maxWidthForChunk, ref selectedText, ref selectedWidth, ref selectedBreak);
                }

                if (selectedBreak <= position || selectedText.Length == 0) {
                    if (!TryPlanCharacterChunkToNextDelimiter(maxWidthForChunk, out selectedText, out selectedWidth)) {
                        if (position == 0 && lineWidth > 0D && !startOnFreshLine) {
                            startOnFreshLine = true;
                            continue;
                        }
                        return false;
                    }

                    selectedBreak = position + selectedText.Length;
                }

                plannedChunks.Add((selectedText, selectedWidth));
                position = selectedBreak;
            }

            if (startOnFreshLine) StartNewLine();
            for (int chunkIndex = 0; chunkIndex < plannedChunks.Count; chunkIndex++) {
                (string selectedText, double selectedWidth) = plannedChunks[chunkIndex];
                double measuredWidth = MeasureRichText(selectedText, font, currentRunNamedFont, runFontSize, baseline, options, currentRunFeatureSettings, currentRunHorizontalTextScaling, currentRunCharacterSpacing);
                PrepareLineFrame(RunLineHeight(CurrentRunLineBoxSize(runFontSize)), measuredWidth);
                double boundaryAdvance = MeasureLongTokenBoundary(selectedText);
                lines[lines.Count - 1].Add(new RichSeg(selectedText, bold, italic, underline, strike, color, backgroundColor, uri, destinationName, contents, font, runFontSize, baseline, measuredWidth, namedFont: currentRunNamedFont, underlineStyle: underlineStyle, strikethroughStyle: strikethroughStyle, decorationColor: currentRunDecorationColor, featureSettings: currentRunFeatureSettings, horizontalTextScaling: currentRunHorizontalTextScaling, characterSpacing: currentRunCharacterSpacing, contributesLineBoxDescent: currentRunContributesDescent, formField: currentTextRun?.FormField, layoutAnchor: currentTextRun?.LayoutAnchor, sourceText: currentTextRun?.SourceText, baselineShift: currentTextRun?.BaselineShift ?? 0D, scriptLineBox: currentTextRun?.ScriptLineBox ?? default, footnoteReference: currentTextRun?.FootnoteReference));
                RegisterLineHeight(CurrentRunLineBoxSize(runFontSize));
                lineWidth += measuredWidth + boundaryAdvance;
                if (chunkIndex < plannedChunks.Count - 1) {
                    StartNewLine();
                }
            }

            return true;

            double MeasurePlannedChunk(string text) =>
                MeasureRichText(text, font, currentRunNamedFont, runFontSize, baseline, options,
                    currentRunFeatureSettings, currentRunHorizontalTextScaling, currentRunCharacterSpacing)
                + (position == 0 && !startOnFreshLine ? MeasureLongTokenBoundary(text) : 0D);

            // Measuring all the remaining text for every line takes too long in a long token. A start of it that is much
            // wider than the line tells that it doesn't fit.
            bool IsFarTooWide(int length, double availableWidth) {
                // Negative spacing or tracking can make longer text narrower again, so that text is measured whole.
                // Kerning, ligatures and contextual forms change the width of glyphs already counted by less than the
                // margin below: another line and the font size.
                if (currentRunCharacterSpacing < 0D || FontHasTracking()) return false;
                for (int probe = 256; probe < length; probe *= 2) {
                    int end = position + probe;
                    if (char.IsHighSurrogate(token[end - 1])) end--;
                    if (MeasurePlannedChunk(token.Substring(position, end - position)) > availableWidth * 2D + runFontSize) return true;
                }
                return false;
            }

            bool FontHasTracking() => options != null &&
                (options.TryGetEmbeddedStandardFontProgram(font, out PdfTrueTypeFontProgram? standard) && standard?.HasTracking == true ||
                currentRunNamedFont.HasValue && options.TryGetNamedFontProgram(currentRunNamedFont.Value, out PdfTrueTypeFontProgram? named) && named?.HasTracking == true);

            bool TryPlanDelimiterBoundedWordGroup(double maxWidthForChunk, out string selectedText, out double selectedWidth) {
                selectedText = string.Empty;
                selectedWidth = 0D;
                if (position >= token.Length || !IsLongTokenDelimiterBreakChar(token[position])) {
                    return false;
                }

                int nextDelimiterIndex = -1;
                for (int index = position + 1; index < token.Length; index++) {
                    if (IsLongTokenDelimiterBreakChar(token[index])) {
                        nextDelimiterIndex = index;
                        break;
                    }
                }

                if (nextDelimiterIndex <= position + 1 ||
                    nextDelimiterIndex + 1 < token.Length && Array.BinarySearch(breakpoints, nextDelimiterIndex + 1) < 0) {
                    return false;
                }

                string candidate = token.Substring(position, nextDelimiterIndex - position + 1);
                if (!IsDelimiterBoundedWordGroup(candidate)) {
                    return false;
                }

                double candidateWidth = MeasurePlannedChunk(candidate);
                if (candidateWidth <= maxWidthForChunk) {
                    selectedText = candidate;
                    selectedWidth = candidateWidth;
                    return true;
                }

                return false;
            }

            bool TryPlanCharacterChunkToNextDelimiter(double maxWidthForChunk, out string selectedText, out double selectedWidth) {
                selectedText = string.Empty;
                selectedWidth = 0D;
                int segmentEnd = nextBreakpoint < breakpoints.Length ? breakpoints[nextBreakpoint] : token.Length;

                if (segmentEnd < token.Length && segmentEnd > position + 1 && IsLongTokenDelimiterBreakChar(token[segmentEnd - 1]) &&
                    IsValidTokenBreakIndex(token, segmentEnd - 1, boundaries) && !IsFarTooWide(segmentEnd - position - 1, maxWidthForChunk)) {
                    string textWithoutTrailingDelimiter = token.Substring(position, segmentEnd - position - 1);
                    if (textWithoutTrailingDelimiter.Length > 0) {
                        double widthWithoutTrailingDelimiter = MeasurePlannedChunk(textWithoutTrailingDelimiter);
                        if (widthWithoutTrailingDelimiter <= maxWidthForChunk) {
                            selectedText = textWithoutTrailingDelimiter;
                            selectedWidth = widthWithoutTrailingDelimiter;
                            return true;
                        }
                    }
                }

                int take = 0;
                double chunkWidth = 0D;
                while (position + take < segmentEnd) {
                    int scalarLength = GetDelimitedGraphemeLength(position + take);
                    double candidateWidth = MeasurePlannedChunk(token.Substring(position, take + scalarLength));
                    if ((take > 0 || position == 0 && lineWidth > 0D && !startOnFreshLine) && candidateWidth > maxWidthForChunk) {
                        break;
                    }

                    chunkWidth = candidateWidth;
                    take += scalarLength;
                    if (chunkWidth >= maxWidthForChunk) {
                        break;
                    }
                }

                if (take == 0) {
                    return false;
                }

                selectedText = token.Substring(position, take);
                selectedWidth = chunkWidth;
                return true;
            }

            void TryExtendIdentifierChunkToAvailableWidth(double maxWidthForChunk, ref string selectedText, ref double selectedWidth, ref int selectedBreak) {
                int extendedBreak = selectedBreak;
                string extendedText = selectedText;
                double extendedWidth = selectedWidth;
                while (extendedBreak < token.Length && IsIdentifierContinuationChar(token[extendedBreak])) {
                    int scalarLength = GetDelimitedGraphemeLength(extendedBreak);
                    string candidateText = token.Substring(position, extendedBreak + scalarLength - position);
                    double candidateWidth = MeasurePlannedChunk(candidateText);
                    if (candidateWidth > maxWidthForChunk) {
                        break;
                    }

                    extendedBreak += scalarLength;
                    extendedText = candidateText;
                    extendedWidth = candidateWidth;
                }

                if (extendedBreak > selectedBreak) {
                    selectedBreak = extendedBreak;
                    selectedText = extendedText;
                    selectedWidth = extendedWidth;
                }
            }

            static bool IsDelimiterBoundedWordGroup(string text) {
                if (text.Length < 4 ||
                    !IsLongTokenDelimiterBreakChar(text[0]) ||
                    !IsLongTokenDelimiterBreakChar(text[text.Length - 1])) {
                    return false;
                }

                for (int index = 1; index < text.Length - 1; index++) {
                    if (!char.IsLetter(text[index])) {
                        return false;
                    }
                }

                return true;
            }

            static bool CanExtendDelimitedIdentifierChunk(string token, int breakIndex) {
                char delimiter = token[breakIndex - 1];
                if (breakIndex >= token.Length) {
                    return false;
                }

                return (delimiter == '_' || delimiter == '/' || delimiter == '\\') &&
                    IsIdentifierContinuationChar(token[breakIndex]);
            }

            int GetDelimitedGraphemeLength(int start) => boundaries == null
                ? 1 : boundaries[Array.BinarySearch(boundaries, start) + 1] - start;

            static bool IsIdentifierContinuationChar(char value) => char.IsLetterOrDigit(value);
        }

        bool TryAppendMultilingualLongToken(
            string token,
            bool bold,
            bool italic,
            bool underline,
            bool strike,
            OfficeIMO.OfficeTextDecorationStyle underlineStyle,
            OfficeIMO.OfficeTextDecorationStyle strikethroughStyle,
            global::OfficeIMO.OfficeColor? color,
            global::OfficeIMO.OfficeColor? backgroundColor,
            string? uri,
            string? destinationName,
            string? contents,
            PdfStandardFont font,
            double runFontSize,
            OfficeTextBaseline baseline,
            double? firstChunkWidth = null) {
            int[] opportunities = OfficeTextLineBreaks.GetBreakPositions(token,
                allowCjkBreaks: true, cancellationToken).ToArray();
            double MeasurePart(string part) => MeasureRichText(part, font, currentRunNamedFont, runFontSize, baseline,
                options, currentRunFeatureSettings, currentRunHorizontalTextScaling, currentRunCharacterSpacing);
            bool fitsPunctuation = FitsPunctuation(token);
            Func<string, double> measureAtEnd = fitsPunctuation ? PunctuationFitMeasure(token, startsLine: true, MeasurePart) : MeasurePart;
            var chunks = PlanLongTokenChunks(token, opportunities, measureAtEnd, firstChunkWidth: firstChunkWidth,
                measureAfterLine: fitsPunctuation && lines[lines.Count - 1].Count > 0 ? PunctuationFitMeasure(token, startsLine: false, MeasurePart) : null);

            if (chunks == null) {
                return false;
            }

            // A chunk was chosen for the room it needs; the line holds its own width.
            if (fitsPunctuation) chunks = chunks.ConvertAll(planned => new PdfTextTokenChunk(planned.Text, MeasurePart(planned.Text)));

            int consumed = 0;
            int nextBreakpoint = 0;
            long continuationWork = Math.Max(4096L, 64L * token.Length);
            PdfTextTokenChunk chunk = chunks[0];
            for (int chunkIndex = 0; consumed < token.Length; chunkIndex++) {
                PrepareLineFrame(RunLineHeight(CurrentRunLineBoxSize(runFontSize)), chunk.Width);
                double boundaryAdvance = MeasureLongTokenBoundary(chunk.Text);
                lines[lines.Count - 1].Add(new RichSeg(chunk.Text, bold, italic, underline, strike, color, backgroundColor, uri, destinationName, contents, font, runFontSize, baseline, chunk.Width, namedFont: currentRunNamedFont, underlineStyle: underlineStyle, strikethroughStyle: strikethroughStyle, decorationColor: currentRunDecorationColor, featureSettings: currentRunFeatureSettings, horizontalTextScaling: currentRunHorizontalTextScaling, characterSpacing: currentRunCharacterSpacing, contributesLineBoxDescent: currentRunContributesDescent, formField: currentTextRun?.FormField, layoutAnchor: currentTextRun?.LayoutAnchor, sourceText: currentTextRun?.SourceText, baselineShift: currentTextRun?.BaselineShift ?? 0D, scriptLineBox: currentTextRun?.ScriptLineBox ?? default, footnoteReference: currentTextRun?.FootnoteReference));
                RegisterLineHeight(CurrentRunLineBoxSize(runFontSize));
                lineWidth += chunk.Width + boundaryAdvance;
                consumed += chunk.Text.Length;
                if (consumed == token.Length) break;
                StartNewLine();
                if (rowComposition == null) {
                    chunk = chunks[chunkIndex + 1];
                    continue;
                }

                // Later intervals can have a different capacity. Only plan the next
                // chunk using the original opportunities and one continuation budget.
                cancellationToken.ThrowIfCancellationRequested();
                while (nextBreakpoint < opportunities.Length && opportunities[nextBreakpoint] <= consumed) nextBreakpoint++;
                int firstEnd = nextBreakpoint < opportunities.Length ? opportunities[nextBreakpoint] : token.Length;
                int length = firstEnd - consumed;
                continuationWork -= length;
                if (continuationWork < 0)
                    throw new System.IO.InvalidDataException("PDF text layout exceeds the Unicode token work limit.");
                string firstUnit = token.Substring(consumed, length);
                double firstUnitWidth = MeasurePart(firstUnit);
                PrepareLineFrame(RunLineHeight(CurrentRunLineBoxSize(runFontSize)), firstUnitWidth);
                if (nextBreakpoint == opportunities.Length) {
                    chunk = new PdfTextTokenChunk(firstUnit, firstUnitWidth);
                    continue;
                }
                int measuredEnd = consumed;
                Func<string, double>? boundary = lines[lines.Count - 1].Count > 0 ? MeasureLongTokenBoundary : null;
                if (!TrySelectTokenChunk(token, opportunities, measureAtEnd, Math.Max(0D, CurrentMaxWidth() - lineWidth),
                    boundary, appendHyphen: false, allowFinalOverflow: false,
                    ref measuredEnd, ref nextBreakpoint, ref continuationWork, cancellationToken, out chunk))
                    throw new System.IO.InvalidDataException("A Unicode token could not continue within its resolved text interval or work budget.");
                if (fitsPunctuation) chunk = new PdfTextTokenChunk(chunk.Text, MeasurePart(chunk.Text));
            }

            return true;
        }
    }
}
