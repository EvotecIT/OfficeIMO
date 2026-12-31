using OfficeIMO.Drawing;
using System.Text;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private static string ResolveLogicalText(IEnumerable<HtmlRenderVisual> visuals, string fallback) {
        IReadOnlyList<HtmlRenderVisual> materialized = visuals as IReadOnlyList<HtmlRenderVisual> ?? visuals.ToArray();
        if (HtmlRenderLogicalText.TryResolveReorderedText(materialized, out string reorderedText)) return reorderedText;
        var text = new StringBuilder();
        foreach (HtmlRenderVisual visual in materialized.OrderBy(item => item.PaintOrder)) {
            if (visual is HtmlRenderSemanticGroup { Role: HtmlRenderSemanticGroupRole.Artifact }) continue;
            if (visual is HtmlRenderText renderedText) text.Append(renderedText.Text);
            else if (visual is HtmlRenderLogicalTextGroup logicalText) text.Append(logicalText.Text);
            else if (visual is HtmlRenderClipGroup clip) text.Append(ResolveLogicalText(clip.Visuals, string.Empty));
            else if (visual is HtmlRenderPathClipGroup pathClip) text.Append(ResolveLogicalText(pathClip.Visuals, string.Empty));
            else if (visual is HtmlRenderEffectGroup effect) text.Append(ResolveLogicalText(effect.Visuals, string.Empty));
            else if (visual is HtmlRenderSemanticGroup semantic) text.Append(ResolveLogicalText(semantic.Visuals, string.Empty));
            else if (visual is HtmlRenderLayoutRegion region) text.Append(ResolveLogicalText(region.Visuals, string.Empty));
        }
        return text.Length == 0 ? fallback : text.ToString();
    }

    private IReadOnlyList<InlinePaintSegment> ResolveInlinePaintSegments(InlineSegment segment, double x) {
        if (segment.PreparedShaping != null) {
            return new[] { new InlinePaintSegment(segment.PreparedShaping.Text, x, Math.Max(0.01D, segment.Width),
                segment.Width, 0, bidiResolved: true, preparedShaping: segment.PreparedShaping) };
        }
        bool ordinaryDirection = !OfficeTextElements.ContainsRightToLeft(segment.Text)
            && !OfficeTextElements.ContainsBidiControl(segment.Text)
            && segment.ResolvedDirection != OfficeTextDirection.RightToLeft;
        // Discretionary hyphenation measures the painted suffix while retaining
        // the authored word separately for extraction. Shape that same paint;
        // resolved bidi slices already carry their logical directional source.
        string providerPaintText = !segment.BidiResolved && ordinaryDirection ? segment.Text : segment.LogicalText;
        // Justification that spreads characters places each one, so a single retained glyph run cannot carry it.
        bool spreadCharacters = segment.ClusterJustification is { Length: > 1 } && segment.JustificationAdvance > 0D;
        if (!spreadCharacters && !segment.Run.PreserveContextualFallback && (segment.BidiResolved || ordinaryDirection)
            && (_options.TextShapingProvider != null || !segment.Run.Style.TextFeatureSettings.IsDefault
                || segment.BidiResolved && segment.ResolvedDirection.HasValue && segment.Run.Style.UnicodeBidi != "normal"
                || RequiresConfiguredTextShaping(providerPaintText, segment.Run.Style.TextFeatureSettings))
            && TryPrepareDirectionalProviderText(providerPaintText, segment.Run.Style,
                segment.ResolvedDirection ?? OfficeTextDirection.LeftToRight, segment.Width, out OfficePreparedTextShaping? retained)) {
            return new[] { new InlinePaintSegment(retained!.Text, x, Math.Max(0.01D, segment.Width),
                segment.Width, 0, bidiResolved: true, preparedShaping: retained) };
        }
        if (!segment.BidiResolved
            && (Math.Abs(segment.Run.Style.LetterSpacing) > 0.0001D || Math.Abs(segment.Run.Style.WordSpacing) > 0.0001D)) {
            if (!OfficeTextElements.ContainsRightToLeft(segment.Text) && !OfficeTextElements.ContainsBidiControl(segment.Text)
                && segment.ResolvedDirection != OfficeTextDirection.RightToLeft) {
                return ResolveSpacedPaintSegments(segment, x);
            }
        }
        if (segment.BidiResolved
            && (Math.Abs(segment.Run.Style.LetterSpacing) > 0.0001D || Math.Abs(segment.Run.Style.WordSpacing) > 0.0001D)) {
            return ResolveSpacedPaintSegments(segment, x);
        }
        if (segment.BidiResolved ||
            !OfficeTextElements.ContainsRightToLeft(segment.Text) && !OfficeTextElements.ContainsBidiControl(segment.Text)
                && segment.ResolvedDirection != OfficeTextDirection.RightToLeft) {
            ReportUnretainedProviderPaint(segment.Run, providerPaintText,
                spreadCharacters ? "justified-provider-glyph-context-not-retained" : "directional-glyph-context-not-retained");
            return new[] { new InlinePaintSegment(segment.Text, x, Math.Max(0.01D, segment.Width), segment.Width, 0) };
        }

        var result = new List<InlinePaintSegment>();
        IReadOnlyList<InlineDirectionalGroup> groups = ResolveDirectionalGroups(segment);
        double cursor = x;
        foreach (InlineDirectionalGroup group in groups) {
            double groupX = cursor;
            if (group.RightToLeft) {
                if (!segment.Run.PreserveContextualFallback && TryPrepareDirectionalProviderText(group.Text, segment.Run.Style,
                    OfficeTextDirection.RightToLeft, group.Width, out OfficePreparedTextShaping? prepared)) {
                    result.Add(new InlinePaintSegment(
                        prepared!.Text,
                        groupX,
                        Math.Max(0.01D, group.Width),
                        group.Width,
                        group.LogicalOrder, bidiResolved: true, preparedShaping: prepared));
                } else if (!segment.Run.PreserveContextualFallback && TryMeasureWithConfiguredProvider(group.Text, segment.Run.Style, out _)) {
                    if (!segment.Run.Style.TextFeatureSettings.IsDefault || !OfficeTextElements.ContainsRightToLeft(group.Text)
                        || RequiresConfiguredTextShaping(group.Text, segment.Run.Style.TextFeatureSettings))
                        ReportProviderContextLoss(segment.Run, OfficeTextElements.ContainsRightToLeft(group.Text)
                            ? "directional-glyph-context-not-retained" : "neutral-directional-glyph-context-not-retained");
                    // A result for a fresh paragraph is not a result for this
                    // already resolved directional slice. Preserve its physical
                    // scalar order when the complete glyph context was declined.
                    AppendRightToLeftPaintSegments(result, group, groupX, segment.Run.Style);
                } else {
                    AppendRightToLeftPaintSegments(result, group, groupX, segment.Run.Style);
                }
            } else if (!segment.Run.PreserveContextualFallback && TryPrepareDirectionalProviderText(group.Text, segment.Run.Style,
                OfficeTextDirection.LeftToRight, group.Width, out OfficePreparedTextShaping? leftToRight)) {
                result.Add(new InlinePaintSegment(leftToRight!.Text, groupX, Math.Max(0.01D, group.Width),
                    group.Width, group.LogicalOrder, bidiResolved: true, preparedShaping: leftToRight));
            } else if (Math.Abs(segment.Run.Style.LetterSpacing) > 0.0001D || Math.Abs(segment.Run.Style.WordSpacing) > 0.0001D) {
                result.AddRange(ResolveSpacedPaintSegments(
                    new InlineSegment(group.Text, group.Width, segment.Run, group.Text),
                    groupX,
                    group.LogicalOrder,
                    bidiResolved: true));
            } else {
                ReportUnretainedProviderPaint(segment.Run, group.Text);
                result.Add(new InlinePaintSegment(group.Text, groupX, Math.Max(0.01D, group.Width), group.Width,
                    group.LogicalOrder, bidiResolved: true));
            }
            cursor += group.Width;
        }
        return result.OrderBy(static item => item.LogicalOrder).ToArray();
    }

    // Selected OpenType features, such as font small caps, change glyph advances. The line measured
    // the shaped run, so each spaced piece is placed with the same shaped width.
    private double MeasureSpacedPaintText(string text, HtmlRenderBoxStyle style, OfficeFontInfo font) =>
        !style.TextFeatureSettings.IsDefault && TryMeasureWithConfiguredProvider(text, style, out double shaped)
            ? shaped
            : MeasureText(text, font, style.FontDescriptor);

    // Advances of text elements in their context: each element's own width plus the pair adjustment with
    // the next one, such as kerning, so characters sit where line layout measured them. One measurement of
    // the whole text settles the last advance, so they sum to its width. The work is linear in the text.
    private double[] MeasureContextualAdvances(IReadOnlyList<string> elements, HtmlRenderBoxStyle style, OfficeFontInfo font) {
        var advances = new double[elements.Count];
        if (elements.Count == 0) return advances;
        var widths = new Dictionary<string, double>(StringComparer.Ordinal);
        var pairs = new Dictionary<string, double>(StringComparer.Ordinal);
        double Width(string element) {
            if (!widths.TryGetValue(element, out double width)) widths[element] = width = MeasureSpacedPaintText(element, style, font);
            return width;
        }
        double sum = 0D;
        for (int index = 0; index < elements.Count; index++) {
            double advance = Width(elements[index]);
            if (index + 1 < elements.Count) {
                string pair = elements[index] + elements[index + 1];
                if (!pairs.TryGetValue(pair, out double adjustment)) {
                    pairs[pair] = adjustment = MeasureSpacedPaintText(pair, style, font) - advance - Width(elements[index + 1]);
                }
                advance += adjustment;
            }
            advances[index] = advance;
            sum += advance;
        }
        if (elements.Count > 1) advances[elements.Count - 1] += MeasureSpacedPaintText(string.Concat(elements), style, font) - sum;
        return advances;
    }

    private IReadOnlyList<InlinePaintSegment> ResolveSpacedPaintSegments(InlineSegment segment, double x,
        int? logicalOrder = null, bool bidiResolved = false) {
        var result = new List<InlinePaintSegment>();
        if (RequiresConfiguredTextShaping(segment.LogicalText, segment.Run.Style.TextFeatureSettings))
            ReportProviderContextLoss(segment.Run, "spaced-provider-glyph-context-not-retained");
        double cursor = x;
        IReadOnlyList<string> elements = OfficeTextElements.Split(segment.Text);
        OfficeFontInfo effectiveFont = GetEffectiveTextFont(segment.Run.Style);
        if (Math.Abs(segment.Run.Style.LetterSpacing) > 0.0001D) {
            double[] contextual = MeasureContextualAdvances(elements, segment.Run.Style, effectiveFont);
            for (int index = 0; index < elements.Count; index++) {
                string element = elements[index];
                double glyphWidth = contextual[index];
                double advance = glyphWidth
                    + segment.Run.Style.LetterSpacing
                    + (IsWordSpacingSeparator(element) ? segment.Run.Style.WordSpacing : 0D);
                result.Add(new InlinePaintSegment(element, cursor, Math.Max(0.01D, glyphWidth), advance,
                    logicalOrder ?? index, bidiResolved));
                cursor += advance;
            }
            return result;
        }

        int start = 0;
        while (start < elements.Count) {
            bool whitespace = IsWordSpacingSeparator(elements[start]);
            int end = start + 1;
            while (end < elements.Count && IsWordSpacingSeparator(elements[end]) == whitespace) end++;
            string text = string.Concat(elements.Skip(start).Take(end - start));
            double glyphWidth = MeasureSpacedPaintText(text, segment.Run.Style, effectiveFont);
            double advance = glyphWidth + (whitespace ? segment.Run.Style.WordSpacing * (end - start) : 0D);
            result.Add(new InlinePaintSegment(text, cursor, Math.Max(0.01D, glyphWidth), advance,
                logicalOrder ?? start, bidiResolved));
            cursor += advance;
            start = end;
        }
        return result;
    }

    private IReadOnlyList<InlineDirectionalGroup> ResolveDirectionalGroups(InlineSegment segment) {
        if (segment.ResolvedDirection.HasValue) {
            return new[] { new InlineDirectionalGroup(segment.Text,
                segment.ResolvedDirection == OfficeTextDirection.RightToLeft, segment.Width, 0,
                segment.ContextualFallbackPaint) };
        }
        var groups = new List<InlineDirectionalGroup>();
        OfficeTextDirection baseDirection = string.Equals(segment.Run.Style.Direction, "rtl", StringComparison.Ordinal)
            ? OfficeTextDirection.RightToLeft
            : OfficeTextDirection.LeftToRight;
        foreach (OfficeBidiTextRun run in OfficeBidiTextResolver.ResolveVisualRuns(segment.Text, baseDirection)) {
            groups.Add(new InlineDirectionalGroup(
                run.Text,
                run.Direction == OfficeTextDirection.RightToLeft,
                MeasureInlineText(run.Text, segment.Run.Style, segment.Run.PreserveContextualFallback),
                run.LogicalOrder));
        }
        return groups;
    }

    private IReadOnlyList<IReadOnlyList<InlineSegment>>? ResolveInlineParagraphSegments(
        IReadOnlyList<IReadOnlyList<InlineSegment>> lines,
        string paragraphDirection,
        Func<int, bool> endsInForcedBreak) {
        if (lines.SelectMany(static line => line).Any(static segment =>
                segment.Run.AtomicBlock != null ||
                segment.Run.IsEmptyInlineBox ||
                segment.Run.LeaderPattern != null ||
                segment.Run.RunningStringElement != null ||
                segment.Run.RunningElementAssignment != null ||
                segment.Run.PositionedMarkerElement != null)) {
            return null;
        }

        static string DirectionalText(IEnumerable<IReadOnlyList<InlineSegment>> source) => string.Concat(source.SelectMany(static line => line)
            .Select(static segment => segment.Text.Length == 0 && segment.LogicalText == "\t" ? "\t" : segment.Text));
        string directionalText = DirectionalText(lines);
        // Ordinary RTL words participate in one paragraph even when inline styles or
        // font fallback split them into separate source runs without bidi controls.
        bool hasControls = OfficeTextElements.ContainsBidiControl(directionalText);
        bool hasDirectionalText = hasControls || OfficeTextElements.ContainsRightToLeft(directionalText);
        // Punctuation and numbers beside left-to-right words still follow a right-to-left paragraph,
        // so the full stop of a Latin sentence ends up on its left.
        bool followsParagraph = !hasDirectionalText && string.Equals(paragraphDirection, "rtl", StringComparison.Ordinal)
            && directionalText.Any(static character => !char.IsLetter(character) && !char.IsWhiteSpace(character));
        if (!followsParagraph && (!hasDirectionalText || lines.Count == 1 && lines[0].Count < 2)) return null;

        var visibleLines = new List<IReadOnlyList<InlineBidiElement>>(lines.Count);
        foreach (IReadOnlyList<InlineSegment> line in lines) {
            visibleLines.Add(BuildInlineBidiElements(line));
        }

        OfficeTextDirection baseDirection = string.Equals(paragraphDirection, "rtl", StringComparison.Ordinal)
            ? OfficeTextDirection.RightToLeft
            : OfficeTextDirection.LeftToRight;
        var orderedLines = new List<IReadOnlyList<InlineBidiElement>>(lines.Count);
        for (int start = 0, end; start < lines.Count; start = end) {
            // Text after a line break starts afresh, unless a direction control opened before the break is still open.
            end = start + 1;
            var openControls = new Stack<bool>();
            int openIsolates = 0;
            if (hasControls) TrackBidiControls(lines[start], openControls, ref openIsolates);
            while (end < lines.Count && (openControls.Count > 0 || !endsInForcedBreak(end - 1))) {
                if (hasControls) TrackBidiControls(lines[end], openControls, ref openIsolates);
                end++;
            }
            bool whole = start == 0 && end == lines.Count;
            orderedLines.AddRange(OfficeBidiTextResolver.ToVisualLineOrder(
                whole ? directionalText : DirectionalText(lines.Skip(start).Take(end - start)),
                whole ? visibleLines : visibleLines.GetRange(start, end - start),
                baseDirection,
                _cancellationToken,
                static element => element.WithText(OfficeBidiTextResolver.MirrorText(element.Text))));
        }
        if (orderedLines.Count != lines.Count) return null;

        var result = new List<IReadOnlyList<InlineSegment>>(lines.Count);
        for (int lineIndex = 0; lineIndex < lines.Count; lineIndex++) {
            result.Add(KeepControlOnlyBoxes(lines[lineIndex], BuildResolvedInlineSegments(lines[lineIndex], orderedLines[lineIndex]),
                baseDirection == OfficeTextDirection.RightToLeft));
        }
        return result.AsReadOnly();
    }

    /// <summary>Follows the direction controls a line opens and closes; an entry is true for an isolate.</summary>
    private static void TrackBidiControls(IReadOnlyList<InlineSegment> line, Stack<bool> open, ref int openIsolates) {
        foreach (InlineSegment segment in line) {
            foreach (char character in segment.Text) {
                switch (character) {
                    case '\u202A' or '\u202B' or '\u202D' or '\u202E':
                        open.Push(false);
                        break;
                    case '\u2066' or '\u2067' or '\u2068':
                        open.Push(true);
                        openIsolates++;
                        break;
                    // It closes an embedding, but never the isolate around it.
                    case '\u202C' when open.Count > 0 && !open.Peek():
                        open.Pop();
                        break;
                    // It closes the isolate with every embedding still open inside.
                    case '\u2069' when openIsolates > 0:
                        while (!open.Pop()) { }
                        openIsolates--;
                        break;
                }
            }
        }
    }

    private List<InlineBidiElement> BuildInlineBidiElements(IReadOnlyList<InlineSegment> segments) {
        var visibleElements = new List<InlineBidiElement>();
        for (int segmentIndex = 0; segmentIndex < segments.Count; segmentIndex++) {
            CheckCancellation();
            InlineSegment segment = segments[segmentIndex];
            if (segment.Text.Length == 0 && segment.LogicalText == "\t") {
                // A preserved tab is a width-bearing source segment even though it paints no glyph.
                visibleElements.Add(new InlineBidiElement(string.Empty, "\t", segmentIndex, 0, segment.Width));
                continue;
            }
            IReadOnlyList<string> paintElements = OfficeTextElements.Split(segment.Text);
            IReadOnlyList<string> logicalElements = OfficeTextElements.Split(segment.LogicalText);
            bool hasPreparedWidths = TryPartitionPreparedBidiWidths(segment, paintElements, logicalElements,
                out IReadOnlyList<double> preparedWidths);
            OfficeFontInfo effectiveFont = GetEffectiveTextFont(segment.Run.Style);
            IReadOnlyList<double> contextualWidths = Array.Empty<double>();
            bool hasContextualWidths = !hasPreparedWidths && _fonts.TryMeasureTextElements(
                segment.Text,
                paintElements,
                effectiveFont.Size,
                effectiveFont.FamilyName,
                effectiveFont.Style,
                out contextualWidths);
            var widths = new double[paintElements.Count];
            double visibleWidth = 0D;
            for (int elementIndex = 0; elementIndex < paintElements.Count; elementIndex++) {
                string paintText = paintElements[elementIndex];
                if (OfficeTextElements.ContainsBidiControl(paintText)) continue;
                double elementWidth = hasPreparedWidths ? preparedWidths[elementIndex] : hasContextualWidths
                    ? contextualWidths[elementIndex]
                    : MeasureText(paintText, effectiveFont, segment.Run.Style.FontDescriptor);
                widths[elementIndex] = elementWidth;
                visibleWidth += elementWidth;
            }

            double widthScale = !hasPreparedWidths && visibleWidth > 0D ? segment.Width / visibleWidth : 1D;
            for (int elementIndex = 0; elementIndex < paintElements.Count; elementIndex++) {
                string paintText = paintElements[elementIndex];
                if (OfficeTextElements.ContainsBidiControl(paintText)) continue;
                string logicalText = elementIndex < logicalElements.Count
                    ? logicalElements[elementIndex]
                    : OfficeArabicTextShaper.ToLogicalText(paintText);
                visibleElements.Add(new InlineBidiElement(
                    paintText,
                    logicalText,
                    segmentIndex,
                    elementIndex,
                    hasPreparedWidths ? widths[elementIndex] : Math.Max(0.01D, widths[elementIndex] * widthScale)));
            }
        }
        return visibleElements;
    }

    // A box that only holds direction controls shows no text, but its padding, borders and margins still take room
    // beside the text before it in the source.
    private static IReadOnlyList<InlineSegment> KeepControlOnlyBoxes(IReadOnlyList<InlineSegment> sources,
        IReadOnlyList<InlineSegment> ordered, bool rightToLeft) {
        List<InlineSegment>? result = null;
        HtmlInlineRun? previous = null;
        foreach (InlineSegment source in sources) {
            if (source.Run.InlineEdgeScopes.Count > 0 && source.Text.Length > 0
                && source.Run.InlineEdgeScopes.Any(scope => !(result ?? ordered).Any(segment => segment.Run.InlineEdgeScopes.Contains(scope)))
                && source.Text.All(static character => OfficeTextElements.ContainsBidiControl(character.ToString()))) {
                result ??= ordered.ToList();
                int beside = previous == null ? -1 : rightToLeft
                    ? result.FindIndex(segment => ReferenceEquals(segment.Run, previous))
                    : result.FindLastIndex(segment => ReferenceEquals(segment.Run, previous));
                result.Insert(beside >= 0 ? rightToLeft ? beside : beside + 1 : rightToLeft ? result.Count : 0,
                    new InlineSegment(string.Empty, 0D, source.Run, string.Empty, bidiResolved: true, prepareFromRun: false));
            }
            previous = source.Run;
        }
        return result ?? ordered;
    }

    private IReadOnlyList<InlineSegment> BuildResolvedInlineSegments(
        IReadOnlyList<InlineSegment> sources,
        IReadOnlyList<InlineBidiElement> ordered) {
        var result = new List<InlineSegment>();
        var lastGroups = new InlineSegment?[sources.Count];
        var groupElements = new List<(InlineSegment Group, InlineBidiElement[] Elements)>();
        // A source boundary inside an isolated number must not change its
        // glyph origins. Keep measured digit and separator positions across
        // direction changes without splitting words or shaped clusters.
        bool mixedNumbers = _options.TextShapingProvider == null
            && ordered.Any(item => item.Text.Length == 1 && char.IsDigit(item.Text[0]))
            && ordered.Any(item => OfficeTextElements.ContainsRightToLeft(item.Text));
        static bool NumericBoundary(string value) => value.Length == 1
            && (char.IsDigit(value[0]) || char.IsPunctuation(value[0]));
        int start = 0;
        while (start < ordered.Count) {
            int sourceIndex = ordered[start].SourceSegmentIndex;
            HtmlRenderBoxStyle style = sources[sourceIndex].Run.Style;
            bool providerContext = mixedNumbers && style.UnicodeBidi != "normal" || _options.TextShapingProvider != null || !style.TextFeatureSettings.IsDefault
                || OfficeManagedTextShaper.RequiresComplexLayout(sources[sourceIndex].LogicalText);
            int end = start + 1;
            bool separate = mixedNumbers && style.UnicodeBidi != "normal" && style.TextFeatureSettings.IsDefault;
            while (end < ordered.Count && ordered[end].SourceSegmentIndex == sourceIndex
                && (!separate || !NumericBoundary(ordered[start].Text) && !NumericBoundary(ordered[end].Text))
                && (!providerContext || ordered[end].RightToLeft == ordered[start].RightToLeft)) end++;
            string text = string.Concat(ordered.Skip(start).Take(end - start).Select(static element => element.Text));
            InlineBidiElement[] logicalOrder = ordered
                .Skip(start)
                .Take(end - start)
                .OrderBy(static element => element.SourceElementIndex)
                .ToArray();
            string logicalText = string.Concat(logicalOrder.Select(static element => element.LogicalText));
            double segmentWidth = ordered.Skip(start).Take(end - start).Sum(static element => element.Width);
            OfficePreparedTextShaping? retainedSlice = SlicePreparedBidiGroup(sources[sourceIndex], logicalOrder, logicalText);
            // Preserve prepared contextual paint when no provider owns this script.
            // Marks and required ligatures add fidelity loss without discarding those forms.
            // Unsupported script input and configured shapers still need logical source.
            bool needsShapingInput = providerContext && ordered[start].RightToLeft
                || RequiresConfiguredTextShaping(logicalText, style.TextFeatureSettings)
                || OfficeTextElements.ContainsShapingRequiredScript(logicalText)
                || OfficeTextElements.ContainsVariationSelector(logicalText)
                || OfficeTextElements.ContainsJoiningScript(logicalText)
                    && !OfficeArabicTextShaper.CanShapeAllJoiningCharacters(logicalText)
                || OfficeTextElements.ContainsZeroWidthJoinerSequence(logicalText)
                || OfficeTextElements.ContainsRightToLeft(logicalText)
                    && (_options.TextShapingProvider != null || !style.TextFeatureSettings.IsDefault);
            string? contextualFallback = needsShapingInput && retainedSlice == null
                && OfficeTextElements.ContainsJoiningScript(logicalText)
                ? string.Concat(logicalOrder.Select(static element => element.Text)) : null;
            var group = new InlineSegment(
                retainedSlice != null || needsShapingInput ? logicalText : text,
                segmentWidth,
                sources[sourceIndex].Run,
                logicalText,
                bidiResolved: retainedSlice != null || !needsShapingInput,
                logicalEndProgress: sources[sourceIndex].LogicalEndProgress,
                resolvedDirection: !providerContext ? null
                    : ordered[start].RightToLeft ? OfficeTextDirection.RightToLeft : OfficeTextDirection.LeftToRight,
                contextualFallbackPaint: contextualFallback,
                preparedShaping: retainedSlice,
                prepareFromRun: false);
            result.Add(group);
            groupElements.Add((group, ordered.Skip(start).Take(end - start).ToArray()));
            lastGroups[sourceIndex] = group;
            start = end;
        }
        for (int sourceIndex = 0; sourceIndex < sources.Count; sourceIndex++) {
            if (lastGroups[sourceIndex] is not InlineSegment last) continue;
            if (TransferClusterJustification(sources[sourceIndex], sourceIndex, groupElements)) continue;
            last.JustificationAdvance += sources[sourceIndex].JustificationAdvance;
            // Reordered text keeps the added space at the end of its last visual group.
            if (last.JustificationAdvance > 0D) last.ClusterJustification = new[] { last.JustificationAdvance };
        }
        return result.AsReadOnly();
    }

    // Groups whose characters keep their source order take the space justification gave each of
    // them; reordered groups cannot, and fall back to adding it at the end.
    private static bool TransferClusterJustification(InlineSegment source, int sourceIndex,
        List<(InlineSegment Group, InlineBidiElement[] Elements)> groupElements) {
        double[]? spacing = source.ClusterJustification;
        if (spacing == null || spacing.Length < 2) return false;
        var groups = groupElements.Where(item => item.Elements[0].SourceSegmentIndex == sourceIndex).ToList();
        foreach ((InlineSegment _, InlineBidiElement[] elements) in groups) {
            for (int index = 0; index < elements.Length; index++) {
                if (elements[index].SourceElementIndex >= spacing.Length
                    || index > 0 && elements[index].SourceElementIndex <= elements[index - 1].SourceElementIndex) return false;
            }
        }
        // Bidi controls are not carried by any group; space after one would be lost, so the caller adds it at the end.
        var carried = new HashSet<int>(groups.SelectMany(item => item.Elements).Select(element => element.SourceElementIndex));
        for (int index = 0; index < spacing.Length; index++) {
            if (spacing[index] > 0D && !carried.Contains(index)) return false;
        }
        foreach ((InlineSegment group, InlineBidiElement[] elements) in groups) {
            double[] groupSpacing = elements.Select(element => spacing[element.SourceElementIndex]).ToArray();
            group.ClusterJustification = groupSpacing;
            group.JustificationAdvance += groupSpacing.Sum();
        }
        return true;
    }

    private bool CanOwnRootInlineLineLogicalText(
        IReadOnlyList<InlineSegment> segments,
        AngleSharp.Dom.IElement? formattingContainer) {
        ChargeLayoutOperations(1L + (segments.Count + 31L) / 32L, "inline logical line ownership");
        foreach (InlineSegment segment in segments) {
            CheckCancellation();
            HtmlInlineRun run = segment.Run;
            // A text replacement must not absorb another source/semantic owner
            // or prevent an out-of-flow descendant interleaving in DOM order.
            if (run.AtomicBlock != null || run.FloatingBlock != null || run.PositionedMarkerElement != null
                || run.RunningStringElement != null || run.RunningElementAssignment != null
                || run.LeaderPattern != null || run.IsEmptyInlineBox || run.InlineSemanticGroupRole.HasValue
                || FindNearestInlineStackingElement(run.OwnerElement, formattingContainer) != null) return false;
        }
        return true;
    }

    private string ResolveRootInlineLineLogicalText(
        IReadOnlyList<InlineSegment> segments,
        AngleSharp.Dom.IElement? formattingContainer) {
        var text = new StringBuilder();
        foreach (InlineSegment segment in segments) {
            if (!segment.Run.Style.PaintVisible
                || FindNearestInlineStackingElement(segment.Run.OwnerElement, formattingContainer) != null) continue;
            foreach (string element in OfficeTextElements.Enumerate(segment.LogicalText)) {
                if (!OfficeTextElements.ContainsBidiControl(element)) text.Append(element);
            }
        }
        return text.ToString();
    }

    private void AppendRightToLeftPaintSegments(List<InlinePaintSegment> result, InlineDirectionalGroup group, double x, HtmlRenderBoxStyle style) {
        string paint = group.ContextualFallbackPaint ?? group.Text;
        IReadOnlyList<string> elements = OfficeTextElements.Enumerate(paint).ToList();
        OfficeFontInfo effectiveFont = GetEffectiveTextFont(style);
        bool hasContextualWidths = _fonts.TryMeasureTextElements(
            paint,
            elements,
            effectiveFont.Size,
            effectiveFont.FamilyName,
            effectiveFont.Style,
            out IReadOnlyList<double> contextualWidths);
        double right = x + group.Width;
        for (int index = 0; index < elements.Count; index++) {
            CheckCancellation();
            string element = elements[index];
            double advance = (hasContextualWidths ? contextualWidths[index] : MeasureText(element, effectiveFont, style.FontDescriptor))
                + style.LetterSpacing
                + (IsWordSpacingSeparator(element) ? style.WordSpacing : 0D);
            right -= advance;
            double glyphWidth = hasContextualWidths ? contextualWidths[index] : MeasureText(element, effectiveFont, style.FontDescriptor);
            result.Add(new InlinePaintSegment(
                OfficeBidiTextResolver.MirrorText(element),
                right,
                Math.Max(0.01D, glyphWidth),
                advance,
                group.LogicalOrder,
                bidiResolved: true));
        }
    }

    private readonly struct InlinePaintSegment {
        internal InlinePaintSegment(string text, double x, double width, double advance, int logicalOrder,
            bool bidiResolved = false, OfficePreparedTextShaping? preparedShaping = null) {
            Text = text;
            X = x;
            Width = width;
            Advance = advance;
            LogicalOrder = logicalOrder;
            BidiResolved = bidiResolved;
            PreparedShaping = preparedShaping;
        }

        internal bool BidiResolved { get; }
        internal OfficePreparedTextShaping? PreparedShaping { get; }
        internal string Text { get; }
        internal double X { get; }
        internal double Width { get; }
        internal double Advance { get; }
        internal int LogicalOrder { get; }
    }

    private readonly struct InlineDirectionalGroup {
        internal InlineDirectionalGroup(string text, bool rightToLeft, double width, int logicalOrder,
            string? contextualFallbackPaint = null) {
            Text = text;
            RightToLeft = rightToLeft;
            Width = width;
            LogicalOrder = logicalOrder;
            ContextualFallbackPaint = contextualFallbackPaint;
        }

        internal string Text { get; }
        internal bool RightToLeft { get; }
        internal double Width { get; }
        internal int LogicalOrder { get; }
        internal string? ContextualFallbackPaint { get; }
    }

    private readonly struct InlineBidiElement {
        internal InlineBidiElement(
            string text,
            string logicalText,
            int sourceSegmentIndex,
            int sourceElementIndex,
            double width, bool rightToLeft = false) {
            Text = text;
            LogicalText = logicalText;
            SourceSegmentIndex = sourceSegmentIndex;
            SourceElementIndex = sourceElementIndex;
            Width = width;
            RightToLeft = rightToLeft;
        }

        internal string Text { get; }
        internal string LogicalText { get; }
        internal int SourceSegmentIndex { get; }
        internal int SourceElementIndex { get; }
        internal double Width { get; }
        internal bool RightToLeft { get; }

        internal InlineBidiElement WithText(string text) =>
            new InlineBidiElement(text, LogicalText, SourceSegmentIndex, SourceElementIndex, Width, rightToLeft: true);
    }
}
