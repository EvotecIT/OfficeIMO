using AngleSharp.Dom;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private bool? _mayHaveFloatingElements;

    private void AddFloatingRun(
        IElement element,
        double containingWidth,
        HtmlRenderBoxStyle parentStyle,
        int depth,
        HtmlRenderBoxStyle style,
        string? link,
        ICollection<HtmlInlineRun> runs) {
        style = ResolveIntrinsicWidths(element, style, containingWidth, depth);
        HtmlRenderBoxStyle floatStyle = style.Clone();
        double? outerWidth = null;
        double layoutWidth = Math.Max(1D, containingWidth);
        if (style.Display == "table") {
            // Only table layout knows the used width; as an inline-level table it reports that instead of the available width.
            floatStyle.Display = "inline-table";
        } else {
            double measured = IsReplacedImageElement(element)
                ? style.MarginLeft + ResolveReplacedImageBoxWidth(element, style) + style.MarginRight
                : ResolveShrinkToFitOuterWidth(element, style, containingWidth, null, null, depth);
            // The painted box is never narrower than its minimum width, padding and borders.
            double minimum = IsReplacedImageElement(element) ? double.NegativeInfinity
                : style.MarginLeft + ResolveBoxWidth(1D, style, allowZeroWidth: style.ExplicitWidth == 0D) + style.MarginRight;
            outerWidth = style.ExplicitWidth.HasValue ? Math.Max(measured, minimum) : Math.Min(Math.Max(layoutWidth, minimum), measured);
            layoutWidth = Math.Min(layoutWidth, Math.Max(1D, measured));
            if (!floatStyle.ExplicitWidth.HasValue) SetPositionedExplicitWidth(floatStyle, outerWidth.Value);
        }
        // The margins of the content stay inside a float, which lays out its own flow.
        if (floatStyle.Display == "block") floatStyle.Display = "flow-root";
        floatStyle.FloatSide = "none";
        floatStyle.ClearSide = "none";
        floatStyle.UnsupportedFloat = string.Empty;
        floatStyle.UnsupportedClear = string.Empty;
        // The page places a float as a unit, so nothing inside it belongs to the ordinary flow of the page.
        using OrdinaryPageSourceScope pageSource = EnterOrdinaryPageSource(style);
        HtmlRenderFlowBlock block = LayoutElementWithoutEditableRegionMarker(
            element, layoutWidth, floatStyle, parentStyle, depth + 1);
        block = DivideColumnFloat(element, floatStyle, block, (used, boundary) => LayoutElementWithoutEditableRegionMarker(
            element, layoutWidth, used, parentStyle, depth + 1, pageBoundary: boundary), out IReadOnlyList<HtmlRenderBreakRange>? gaps);
        block = WrapEditableLayoutRegion(block, element, style, HtmlRenderLayoutRegionKind.Floating);
        runs.Add(new HtmlInlineRun(
            block,
            style,
            link,
            HtmlRenderStyleResolver.DescribeSource(element),
            style.FloatSide,
            style.ClearSide,
            element) { FloatOuterWidth = outerWidth, FloatGaps = gaps });
    }

    /// <summary>Rejects a used-style walk only when the immutable element snapshot proves floats absent.</summary>
    private bool MayHaveFloatingElements() {
        if (_mayHaveFloatingElements.HasValue) return _mayHaveFloatingElements.Value;
        foreach (KeyValuePair<IElement, HtmlComputedStyle> item in _computedStyles.Elements) {
            CheckCancellation();
            if (IsFloatValue(item.Value.GetValue("float")) || HtmlRenderStyleResolver.ResolveLegacyFloatSide(item.Key) != null
                || _computedStyles.TryGetPseudoStyle(item.Key, HtmlPseudoElementKind.FirstLetter, out HtmlComputedStyle letter)
                    && FloatsFirstLetter(letter)) {
                _mayHaveFloatingElements = true;
                return true;
            }
        }
        _mayHaveFloatingElements = false;
        return false;
    }

    private static bool IsFloatValue(string value) {
        value = value.Trim();
        return value.Length != 0 && !value.Equals("none", StringComparison.OrdinalIgnoreCase);
    }

    private bool ContainsFloatingDescendant(IElement element, double containingWidth, HtmlRenderBoxStyle parentStyle, int depth) {
        EnsureDepth(depth, element);
        if (!MayHaveFloatingElements()) return false;
        if (_containsInFlowFloatCache.TryGetValue(element, out bool cached)) return cached;
        foreach (IElement child in element.Children) {
            if (IsOutsideContentFlow(child)) continue;
            HtmlRenderBoxStyle style = _styleResolver.Resolve(child, containingWidth, parentStyle);
            if (style.Display == "none" || ShouldExtractOutOfFlow(style)) continue;
            if (style.FloatSide != "none" || HasFloatedFirstLetter(child, style)
                || ContainsFloatingDescendant(child, containingWidth, style, depth + 1)) {
                _containsInFlowFloatCache[element] = true;
                return true;
            }
        }
        _containsInFlowFloatCache[element] = false;
        return false;
    }

    private void ReportUnsupportedFloatValues(IElement element, HtmlRenderBoxStyle style) {
        if (style.UnsupportedFloat.Length == 0 && style.UnsupportedClear.Length == 0) return;
        if (!_reportedFloatValueFallbacks.Add(element)) return;
        var details = new List<string>(2);
        if (style.UnsupportedFloat.Length > 0) details.Add("float=" + style.UnsupportedFloat);
        if (style.UnsupportedClear.Length > 0) details.Add("clear=" + style.UnsupportedClear);
        _diagnostics.Add(
            ComponentName,
            HtmlRenderDiagnosticCodes.FloatValueUnsupported,
            "A float or clear property value used the normal-flow fallback.",
            OfficeDiagnosticSeverity.Warning,
            HtmlRenderStyleResolver.DescribeSource(element),
            string.Join(";", details));
    }

    private HtmlInlineLayout LayoutInlineRunsWithFloats(
        IReadOnlyList<HtmlInlineRun> runs,
        double width,
        HtmlRenderBoxStyle paragraphStyle,
        IElement? formattingContainer,
        PagedFloatBoundary? pageBoundary = null,
        HtmlFloatExclusionHistory? inheritedFloats = null,
        InlinePaintCapture? paintCapture = null,
        InlineFloatContext? sharedContext = null) {
        var context = sharedContext ?? new InlineFloatContext(width,
            count => ChargeLayoutOperations(count, "inline float placement scans"), inheritedFloats);
        context.FirstLineIndent = paragraphStyle.TextIndent?.Resolve(width) ?? 0D;
        context.IndentAtRight = paragraphStyle.Direction == "rtl";
        var placements = new List<InlineFloatPlacement>();
        context.BeginLines(placements, pageBoundary);
        var lines = new List<InlineLine>();
        double y = 0D;
        // Fit float bands with the same normal selected-face height that commits
        // the line. Specialized leader and short-line routes retain their basis.
        double defaultLineHeight = runs.Any(run => run.LeaderPattern != null)
            ? paragraphStyle.LineHeight : ResolveTextLineMetrics(string.Empty, paragraphStyle).Height;
        InlineLine line = CreateFloatLine(context, ref y, defaultLineHeight, paragraphStyle);
        bool previousWasCollapsibleSpace = false;
        int noWrapRangeStart = -1;
        int noWrapStrutStart = 0;
        bool noWrapRangeStartedAfterContent = false;
        InlineWordFitting wordFitting = CreateInlineWordFitting(runs, paragraphStyle,
            lines: lines);

        bool secondLineStarted = false;
        for (int runIndex = 0; runIndex < runs.Count; runIndex++) {
            HtmlInlineRun run = runs[runIndex];
            if (ProcessInlineEdgeBoundary(run, line)) continue;
            if (run.FloatingBlock != null) {
                if (noWrapRangeStart >= 0) {
                    previousWasCollapsibleSpace = FinalizeFloatNoWrapRange(
                        lines,
                        ref line,
                        ref y,
                        context,
                        defaultLineHeight,
                        noWrapRangeStart,
                        noWrapStrutStart,
                        noWrapRangeStartedAfterContent);
                    noWrapRangeStart = -1;
                    noWrapRangeStartedAfterContent = false;
                }
                // A float that does not fit beside the content of its line, or that has to stand lower,
                // waits until that line is complete, and so do the floats after it.
                if (context.HasWaitingFloats || line.HasFlowContent && !FitsCurrentLine(run, line, y, context)) {
                    context.WaitForLineEnd(run);
                    continue;
                }
                // An empty line may already have moved below earlier floats, which a float with negative margins need not do.
                double floatY = line.HasFlowContent ? y : context.LineStart;
                if (!PlaceFlowFloat(run, floatY, context)) continue;
                InlineFloatBand band;
                if (line.HasFlowContent) {
                    band = context.ResolveBand(y, defaultLineHeight);
                } else {
                    // Another float only takes room away, so an empty line never returns above the place it had.
                    y = context.EmptyLineTop;
                    band = context.ResolveUsableBand(ref y, defaultLineHeight);
                    context.EmptyLineTop = y;
                }
                line.Place(band.Left, y, band.Width);
                continue;
            }
            bool runPreventsWrapping = !paragraphStyle.PreventTextWrapping && run.Style.PreventTextWrapping;
            if (!runPreventsWrapping && noWrapRangeStart >= 0) {
                previousWasCollapsibleSpace = FinalizeFloatNoWrapRange(
                    lines,
                    ref line,
                    ref y,
                    context,
                    defaultLineHeight,
                    noWrapRangeStart,
                    noWrapStrutStart,
                    noWrapRangeStartedAfterContent);
                noWrapRangeStart = -1;
                noWrapRangeStartedAfterContent = false;
            } else if (runPreventsWrapping && noWrapRangeStart < 0) {
                noWrapRangeStart = line.Segments.Count;
                noWrapStrutStart = line.EmptyInlineStrutStyles.Count;
                noWrapRangeStartedAfterContent = line.HasFlowContent;
            }
            if (run.IsInlineStrutMarker) {
                line.RecordEmptyInlineStruts(run.InlineStrutStyles);
                continue;
            }
            if (run.IsBidiBoundary) {
                line.Add(new InlineSegment(run.Text, 0D, run));
                continue;
            }
            if (run.RunningStringElement != null) {
                line.Add(new InlineSegment(string.Empty, 0D, run));
                continue;
            }
            if (run.RunningElementAssignment != null) {
                line.Add(new InlineSegment(string.Empty, 0D, run));
                continue;
            }
            if (run.PositionedMarkerElement != null) {
                line.Add(new InlineSegment(string.Empty, 0D, run));
                previousWasCollapsibleSpace = false;
                continue;
            }
            if (run.LeaderPattern != null) {
                line.Add(new InlineSegment(string.Empty, 0D, run, string.Empty));
                previousWasCollapsibleSpace = false;
                continue;
            }
            if (run.AtomicBlock != null) {
                previousWasCollapsibleSpace = false;
                double atomicWidth = run.AtomicBlock.Width;
                if (!paragraphStyle.PreventTextWrapping
                    && !runPreventsWrapping
                    && line.HasFlowContent
                    && line.PreviewAdvance(run, atomicWidth) > line.AvailableWidth) {
                    CommitFloatLine(lines, ref line, ref y, context, defaultLineHeight);
                }
                if (!line.HasFlowContent && line.PreviewAdvance(run, atomicWidth) > line.AvailableWidth + 0.0001D) {
                    IReadOnlyList<HtmlRenderBoxStyle> noWrapStruts = paragraphStyle.PreventTextWrapping
                        ? line.TakeEmptyInlineStruts(0)
                        : runPreventsWrapping ? line.TakeEmptyInlineStruts(noWrapStrutStart)
                            : Array.Empty<HtmlRenderBoxStyle>();
                    MoveFloatLineBelowObstruction(ref line, ref y, context, defaultLineHeight, line.PreviewAdvance(run, atomicWidth));
                    line.RecordEmptyInlineStruts(noWrapStruts);
                }
                line.Add(new InlineSegment(string.Empty, atomicWidth, run));
                continue;
            }

            int logicalOffset = 0;
            int sourceOffset = 0;
            bool preserveWhitespace = run.Style.PreserveWhitespace;
            IReadOnlyList<string> tokens = Tokenize(run.Text, preserveWhitespace, run.Style.BreakSpaces);
            for (int tokenIndex = 0; tokenIndex < tokens.Count; tokenIndex++) {
                string token = tokens[tokenIndex];
                int sourceStartOffset = sourceOffset;
                sourceOffset += preserveWhitespace && token == "\n" && run.Text[sourceOffset] == '\r'
                    && sourceOffset + 1 < run.Text.Length && run.Text[sourceOffset + 1] == '\n' ? 2 : token.Length;
                run.InlineTokenEndsRun = tokenIndex == tokens.Count - 1;
                string logicalToken = SliceLogicalToken(run, token, ref logicalOffset);
                if (token == "\u2028" || preserveWhitespace && (token == "\n" || token == "\r\n")) {
                    line.HasForcedBreak = true;
                    if (noWrapRangeStart >= 0) {
                        FinalizeFloatNoWrapRange(
                            lines,
                            ref line,
                            ref y,
                            context,
                            defaultLineHeight,
                            noWrapRangeStart,
                            noWrapStrutStart,
                            noWrapRangeStartedAfterContent);
                    }
                    // Finalization can move a nowrap suffix; attach the break's
                    // struts to the line that is actually being committed.
                    line.Add(new InlineSegment(string.Empty, 0D, run, string.Empty));
                    CommitFloatLine(lines, ref line, ref y, context, defaultLineHeight, includeEmpty: true);
                    double clearance = context.Clearance(run.BreakClearSide);
                    // The empty line after the break may already stand below the floats, and it is dropped at the end.
                    lines[lines.Count - 1].ClearedBottom = clearance;
                    if (clearance > line.Y) {
                        y = clearance;
                        line = CreateFloatLine(context, ref y, defaultLineHeight, paragraphStyle);
                    }
                    previousWasCollapsibleSpace = false;
                    noWrapRangeStart = runPreventsWrapping ? 0 : -1;
                    noWrapStrutStart = 0;
                    noWrapRangeStartedAfterContent = false;
                    continue;
                }

                bool whitespace = IsWhitespaceToken(token);
                string normalizedToken = !preserveWhitespace && whitespace ? " " : token;
                bool followsCollapsibleSpace = !whitespace && !preserveWhitespace && previousWasCollapsibleSpace;
                if (!preserveWhitespace && whitespace) {
                    if (!line.HasFlowContent || previousWasCollapsibleSpace) continue;
                    previousWasCollapsibleSpace = true;
                } else {
                    previousWasCollapsibleSpace = false;
                }

                bool startsSecondLine = run.StartsSecondLine && !whitespace && !secondLineStarted;
                // Font fallback can split the word that starts the second line; its later parts stay with it.
                secondLineStarted |= startsSecondLine;
                if (startsSecondLine && lines.Count == 0 && line.HasFlowContent) {
                    CommitFloatLine(lines, ref line, ref y, context, defaultLineHeight);
                }

                bool hasTabs = preserveWhitespace && normalizedToken.IndexOf('\t') >= 0;
                double tabExpandedWidth = hasTabs ? MeasureTabExpandedText(normalizedToken, run.Style, line.PreviewContentStart(run)) : 0D;
                string expandedToken = hasTabs ? normalizedToken.Replace("\t", string.Empty) : normalizedToken;
                string normalizedLogicalToken = !preserveWhitespace && whitespace ? " " : logicalToken;
                HyphenationToken hyphenation = run.PreparedHyphenation.HasValue
                    ? run.PreparedHyphenation.Value.SliceSource(logicalOffset - token.Length, normalizedLogicalToken.Length)
                    : PrepareHyphenationToken(expandedToken, normalizedLogicalToken, run.Style);
                string paintToken = hyphenation.PaintText;
                double measured = hasTabs ? tabExpandedWidth : MeasureInlineText(paintToken, run.Style, run);
                if (run.EndsFirstLine && tokenIndex == tokens.Count - 1) {
                    paintToken += run.FirstLineHyphen;
                    double prefixWidth = MeasureInlineText(paintToken, run.Style, run);
                    if (line.HasFlowContent && line.PreviewAdvance(run, prefixWidth) > line.AvailableWidth + 0.0001D)
                        CommitFloatLine(lines, ref line, ref y, context, defaultLineHeight);
                    if (!line.HasFlowContent && line.PreviewAdvance(run, prefixWidth) > line.AvailableWidth + 0.0001D)
                        MoveFloatLineBelowObstruction(ref line, ref y, context, defaultLineHeight, line.PreviewAdvance(run, prefixWidth));
                    line.Add(new InlineSegment(paintToken, prefixWidth, run, hyphenation.LogicalText));
                    line.EndsWithHyphenation = run.FirstLineHyphen.Length > 0;
                    CommitFloatLine(lines, ref line, ref y, context, defaultLineHeight);
                    continue;
                }
                bool preventTokenWrapping = paragraphStyle.PreventTextWrapping || runPreventsWrapping;
                bool canBreakBefore = whitespace || wordFitting.CanBreakBefore(run, sourceStartOffset);
                bool previewContinuation = !preventTokenWrapping && !whitespace
                    && !AllowsEmergencyTokenBreak(run.Style)
                    && (canBreakBefore || hyphenation.HasBreaks
                        || wordFitting.HasBreakInside(run, sourceStartOffset, sourceOffset));
                double previewAdvance = previewContinuation
                    ? wordFitting.PreviewWithContinuation(line, run, sourceOffset, measured)
                    : line.PreviewAdvance(run, measured);
                if (!preventTokenWrapping
                    && !whitespace
                    && run.Style.WordBreak != "break-all"
                    && previewAdvance > line.AvailableWidth
                    && TryAddHyphenatedFloatToken(
                        lines,
                        ref line,
                        ref y,
                        context,
                        defaultLineHeight,
                        run,
                        hyphenation,
                        !HasRemainingInlineFlowContent(runs, runIndex, tokens, tokenIndex),
                        wordFitting, sourceStartOffset, sourceOffset, previewContinuation)) {
                    continue;
                }
                if (!preventTokenWrapping
                    && !whitespace
                    && previewAdvance > line.AvailableWidth
                    && TryAddPreferredFloatBreakToken(
                        lines,
                        ref line,
                        ref y,
                        context,
                        defaultLineHeight,
                        run,
                        hyphenation.PaintText,
                        hyphenation.LogicalText,
                        followsCollapsibleSpace,
                        wordFitting, sourceStartOffset, sourceOffset, hyphenation.SourceBoundaries)) {
                    continue;
                }
                bool breakAllIntoRemainingSpace = run.Style.WordBreak == "break-all"
                    && line.HasFlowContent
                    && measured > Math.Max(0D, line.AvailableWidth - line.PreviewAdvance(run, 0D));
                bool continuationNeedsEmergencyBreak = !canBreakBefore && line.HasFlowContent
                    && line.PreviewAdvance(run, measured) > line.AvailableWidth;
                if (!preventTokenWrapping
                    && !whitespace
                    && AllowsEmergencyTokenBreak(run.Style)
                    && (InlineLine.PreviewEmptyLineAdvance(run, measured) > line.AvailableWidth
                        || breakAllIntoRemainingSpace || continuationNeedsEmergencyBreak)) {
                    if ((followsCollapsibleSpace || canBreakBefore) && line.HasFlowContent && run.Style.WordBreak != "break-all") {
                        CommitFloatLine(lines, ref line, ref y, context, defaultLineHeight);
                    }
                    AddBrokenFloatToken(lines, ref line, ref y, context, defaultLineHeight, run, paintToken);
                    continue;
                }
                if (!preventTokenWrapping && canBreakBefore && line.HasFlowContent && previewAdvance > line.AvailableWidth) {
                    line.EndsAtSpace |= whitespace && !preserveWhitespace;
                    CommitFloatLine(lines, ref line, ref y, context, defaultLineHeight);
                    if (whitespace && !preserveWhitespace) continue;
                }
                if (!preventTokenWrapping && !whitespace && canBreakBefore && !line.HasFlowContent) {
                    double emptyAdvance = previewContinuation
                        ? wordFitting.PreviewWithContinuation(line, run, sourceOffset, measured)
                        : line.PreviewAdvance(run, measured);
                    if (emptyAdvance > line.AvailableWidth) {
                        MoveFloatLineBelowObstruction(ref line, ref y, context, defaultLineHeight, emptyAdvance);
                    }
                }
                if (hasTabs) {
                    AddTabExpandedSegments(line, normalizedToken, normalizedToken, run);
                    continue;
                }
                line.Add(new InlineSegment(paintToken, measured, run, hyphenation.LogicalText));
            }
        }

        if (noWrapRangeStart >= 0) {
            FinalizeFloatNoWrapRange(
                lines,
                ref line,
                ref y,
                context,
                defaultLineHeight,
                noWrapRangeStart,
                noWrapStrutStart,
                noWrapRangeStartedAfterContent);
        }

        TrimTrailingWhitespace(line);
        if (context.HasWaitingFloats) CommitFloatLine(lines, ref line, ref y, context, defaultLineHeight);
        else if (line.Segments.Count > 0) lines.Add(line);
        ExpandLeaderSegments(lines, width);
        if (lines.Count > 1 && HoldsOnlyClosingMarks(lines, lines[lines.Count - 1])) lines.RemoveAt(lines.Count - 1);
        if (paragraphStyle.LineClamp.HasValue && lines.Count > paragraphStyle.LineClamp.Value) {
            lines.RemoveRange(paragraphStyle.LineClamp.Value, lines.Count - paragraphStyle.LineClamp.Value);
            ApplyEndEllipsis(lines[lines.Count - 1], width, completeLogicalProgress: 0);
        } else if (paragraphStyle.TextOverflow == "ellipsis"
            && paragraphStyle.PreventTextWrapping
            && paragraphStyle.OverflowX != "visible"
            && lines.Count > 0
            && lines[0].Width > lines[0].AvailableWidth + 0.0001D) {
            ApplyEndEllipsis(lines[0], width, completeLogicalProgress: 0);
        }
        MoveLinesPastPageEnds(lines, context, defaultLineHeight);
        return RenderInlineLines(lines, width, paragraphStyle, formattingContainer, placements, sharedContext == null ? context.Bottom : 0D,
            paintCapture: paintCapture, flowExclusions: context.OriginatingPageExclusions,
            localFloatPageHeight: sharedContext == null && _options.Mode == HtmlRenderMode.Paged
                ? pageBoundary?.PageHeight ?? _activePageGeometry.ContentHeight : 0D);
    }

    private bool FinalizeFloatNoWrapRange(
        ICollection<InlineLine> lines,
        ref InlineLine line,
        ref double y,
        InlineFloatContext context,
        double lineHeight,
        int rangeStart,
        int strutRangeStart,
        bool startedAfterContent) {
        if (rangeStart < line.Segments.Count && line.Width > line.AvailableWidth + 0.0001D) {
            var range = line.Segments.Skip(rangeStart).ToArray();
            double rangeWidth = range.Sum(static segment => segment.Advance);
            bool canClearObstruction = context.NextBottomAfter(y) > y + 0.0001D;
            if (startedAfterContent || canClearObstruction) {
                IReadOnlyList<HtmlRenderBoxStyle> rangeStruts = line.TakeEmptyInlineStruts(strutRangeStart);
                line.RemoveRange(rangeStart, line.Segments.Count - rangeStart);
                CommitFloatLine(lines, ref line, ref y, context, lineHeight);
                if (rangeWidth > line.AvailableWidth + 0.0001D) {
                    MoveFloatLineBelowObstruction(ref line, ref y, context, lineHeight, rangeWidth);
                }
                line.RecordEmptyInlineStruts(rangeStruts);
                foreach (InlineSegment segment in range) {
                    if (!line.HasFlowContent
                        && segment.Run.RunningStringElement == null
                        && segment.Run.RunningElementAssignment == null
                        && IsWhitespaceToken(segment.Text)
                        && !segment.Run.Style.PreserveWhitespace) {
                        continue;
                    }
                    line.Add(segment);
                }
            }
        }

        for (int index = line.Segments.Count - 1; index >= 0; index--) {
            InlineSegment segment = line.Segments[index];
            if (segment.Run.RunningStringElement != null || segment.Run.RunningElementAssignment != null || segment.Run.IsBidiBoundary) continue;
            return IsWhitespaceToken(segment.Text) && !segment.Run.Style.PreserveWhitespace;
        }
        return false;
    }

    private void AddBrokenFloatToken(
        ICollection<InlineLine> lines,
        ref InlineLine line,
        ref double y,
        InlineFloatContext context,
        double lineHeight,
        HtmlInlineRun run,
        string token,
        bool completesToken = true) {
        int consumed = 0;
        foreach (string value in OfficeTextElements.Enumerate(token)) {
            consumed += value.Length;
            double elementWidth = MeasureInlineText(value, run.Style, run);
            if (line.HasFlowContent && line.PreviewAdvance(run, elementWidth, completesToken && consumed == token.Length) > line.AvailableWidth) {
                CommitFloatLine(lines, ref line, ref y, context, lineHeight);
            }
            line.Add(new InlineSegment(value, elementWidth, run));
        }
    }

    private void CommitFloatLine(
        ICollection<InlineLine> lines,
        ref InlineLine line,
        ref double y,
        InlineFloatContext context,
        double defaultLineHeight,
        bool includeEmpty = false) {
        TrimTrailingWhitespace(line);
        if (line.Segments.Count > 0 || includeEmpty) {
            lines.Add(line);
            double height = line.ResolveLineHeight(defaultLineHeight);
            if (line.ParagraphStyle != null
                && !TryResolveEmptyInlineBlockLineMetrics(line, line.ParagraphStyle, ref height, out _)) {
                if (UsesNormalImageLineMetrics(line, line.ParagraphStyle)) ResolveInlineSharedBaseline(line, line.ParagraphStyle, ref height);
                else TryResolveTextOnlyLineMetrics(line, line.ParagraphStyle, ref height, out _, out _);
            }
            // Vertically shifted inline boxes size the line as paint will; the next line starts below it.
            if (line.ParagraphStyle != null && ResolveAlignedInlineLine(line, line.ParagraphStyle) is AlignedInlineLine aligned) {
                line.AlignedMetrics = aligned;
                height = aligned.Height;
            }
            y = line.Y + height;
            if (line.HasFlowContent || includeEmpty) context.FirstLineIndent = 0D;
        }
        foreach (HtmlInlineRun waiting in context.TakeWaitingFloats()) PlaceFlowFloat(waiting, y, context);
        line = CreateFloatLine(context, ref y, defaultLineHeight, line.ParagraphStyle);
    }

    private static bool FitsCurrentLine(HtmlInlineRun run, InlineLine line, double y, InlineFloatContext context) =>
        line.Width + InlineFloatContext.OuterWidth(run) <= line.AvailableWidth + 0.0001D
        && context.Locate(run, y).Y <= y + 0.0001D;

    /// <summary>Places a float at or below a position. Returns false when it moved to the next page, which leaves the lines as they are.</summary>
    private bool PlaceFlowFloat(HtmlInlineRun run, double y, InlineFloatContext context) {
        HtmlRenderFlowBlock block = run.FloatingBlock!;
        if (context.PageBoundary.HasValue) y = context.Locate(run, y).Y;
        if (context.PageBoundary is not { } page || !DefersFloat(run, y, page, out bool startsHere)) {
            context.Place(run, y);
            return true;
        }
        if (startsHere) {
            context.Place(run, y);
            _pagedFloatStartedInRelayout = true;
            return true;
        }
        InlineFloatPlacement deferred = context.Place(run, page.RemainingHeight);
        double available = page.RemainingHeight - y;
        if (!block.AvoidBreakInside
            && block.AvoidBreakRanges.Any(range =>
                (range.Scope & HtmlFragmentationScope.Page) != 0
                && range.Start < available - 0.0001D && range.End > available + 0.0001D)
            && FindFragmentEnd(block, 0D, available, fullPageHeight: page.PageHeight) <= 0.01D + 0.0001D) {
            context.ReserveOriginatingPageExclusion(deferred, y, page.RemainingHeight);
        }
        _pagedFloatDeferredInRelayout = true;
        return false;
    }

    /// <summary>Whether a float does not fit on the rest of its page. A long one can still start here.</summary>
    private bool DefersFloat(HtmlInlineRun run, double y, PagedFloatBoundary page, out bool startsHere) {
        HtmlRenderFlowBlock block = run.FloatingBlock!;
        // Columns inside this float are already laid out for the rest of this page and the next ones.
        if (HoldsPagedColumns(block)) {
            startsHere = false;
            return false;
        }
        // A first letter stays with its own first line: the page break moves both, never the letter alone.
        bool defers = !run.IsFirstLetter && page.ShouldDefer(y, block.Height);
        startsHere = defers && StartsOnRemainingPage(block, page.RemainingHeight - y, page.PageHeight);
        return defers;
    }

    /// <summary>
    /// Moves lines that would cross the end of a page to the next one. Columns in a float beside them end exactly there,
    /// so no other place is left to break the page.
    /// </summary>
    private void MoveLinesPastPageEnds(IReadOnlyList<InlineLine> lines, InlineFloatContext context, double defaultLineHeight) {
        if (_pagedColumnHolders.Count == 0 || context.PageBoundary is not { PageHeight: > 0.0001D } page) return;
        double shift = 0D;
        foreach (InlineLine line in lines) {
            double top = line.Y + shift;
            double height = line.ResolveLineHeight(defaultLineHeight);
            double end = page.RemainingHeight;
            if (end <= top + 0.0001D) end += (Math.Floor((top + 0.0001D - end) / page.PageHeight) + 1D) * page.PageHeight;
            if (top + height > end + 0.0001D && height <= page.PageHeight && context.HasFloatAcross(end, HoldsPagedColumns)) {
                shift += end - top;
                top = end;
            }
            if (shift > 0D) line.Place(line.X, top, line.AvailableWidth);
        }
    }

    // A small float moves to the next page as a whole. A long column starts here and continues there,
    // because moving it would leave most of this page empty.
    private bool StartsOnRemainingPage(HtmlRenderFlowBlock block, double available, double pageHeight) =>
        !block.AvoidBreakInside && block.Height > pageHeight / 2D
        && FindFragmentEnd(block, 0D, available, fullPageHeight: pageHeight) > available / 2D;

    private static InlineLine CreateFloatLine(InlineFloatContext context, ref double y, double lineHeight, HtmlRenderBoxStyle? paragraphStyle = null) {
        context.LineStart = y;
        InlineFloatBand band = context.ResolveUsableBand(ref y, lineHeight);
        context.EmptyLineTop = y;
        var line = new InlineLine { ParagraphStyle = paragraphStyle };
        line.Place(band.Left, y, band.Width);
        line.Indent(context.FirstLineIndent, context.IndentAtRight);
        return line;
    }

    private static void MoveFloatLineBelowObstruction(
        ref InlineLine line,
        ref double y,
        InlineFloatContext context,
        double lineHeight,
        double requiredWidth) {
        HtmlRenderBoxStyle? paragraphStyle = line.ParagraphStyle;
        InlineSegment[] markers = line.Segments
            .Where(segment => segment.Run.RunningStringElement != null || segment.Run.RunningElementAssignment != null || segment.Run.IsBidiBoundary)
            .ToArray();
        double next = context.NextBottomAfter(y);
        while (next > y + 0.0001D) {
            y = next;
            InlineFloatBand band = context.ResolveUsableBand(ref y, lineHeight);
            line = new InlineLine { ParagraphStyle = paragraphStyle };
            line.Place(band.Left, y, band.Width);
            line.Indent(context.FirstLineIndent, context.IndentAtRight);
            foreach (InlineSegment marker in markers) line.Add(marker);
            if (requiredWidth <= line.AvailableWidth + 0.0001D) return;
            next = context.NextBottomAfter(y);
        }
    }

    private HtmlRenderVisual CreateLeaderVisual(
        HtmlInlineRun run,
        double x,
        double y,
        double width,
        double lineHeight,
        int paintOrder) {
        HtmlRenderVisual paint;
        if (run.LeaderPattern == "." || run.LeaderPattern == "_") {
            double lineY = Math.Min(Math.Max(0.5D, lineHeight * 0.72D), Math.Max(0.5D, lineHeight - 0.5D));
            OfficeShape shape = OfficeShape.Line(0D, 0D, Math.Max(0.01D, width), 0D);
            shape.FillColor = null;
            shape.StrokeColor = run.Style.Color;
            shape.StrokeWidth = Math.Max(0.75D, run.Style.Font.Size / 16D);
            shape.Height = shape.StrokeWidth;
            shape.StrokeDashStyle = run.LeaderPattern == "." ? OfficeStrokeDashStyle.Dot : OfficeStrokeDashStyle.Solid;
            paint = new HtmlRenderShape(shape, x, y + lineY, paintOrder, run.LinkUri, run.Source);
        } else {
            string leaderPattern = run.LeaderPattern!;
            double unitWidth = Math.Max(0.01D, MeasureInlineText(leaderPattern, run.Style, run));
            double requiredCount = Math.Max(1D, Math.Ceiling(width / unitWidth));
            if (double.IsNaN(requiredCount) || double.IsInfinity(requiredCount)
                || requiredCount * leaderPattern.Length > _options.MaxLeaderCharacters) {
                throw HtmlDomLimit.Exceeded(
                    HtmlRenderDiagnosticCodes.LayoutOperationLimitExceeded,
                    "Generated leader text exceeded the configured character limit.",
                    nameof(HtmlRenderOptions.MaxLeaderCharacters),
                    (long)Math.Min(long.MaxValue, requiredCount * leaderPattern.Length),
                    _options.MaxLeaderCharacters);
            }
            int count = (int)requiredCount;
            ChargeLayoutOperations((long)count * leaderPattern.Length, "leader text expansion");
            string repeated = string.Concat(Enumerable.Repeat(leaderPattern, count));
            paint = CaptureTextMetricProvenance(new HtmlRenderText(
                repeated,
                x,
                y,
                Math.Max(0.01D, width),
                Math.Max(0.01D, lineHeight),
                run.Style.Font,
                run.Style.Color,
                OfficeAlignment.Left,
                lineHeight,
                paintOrder,
                run.LinkUri,
                run.Source,
                semanticRole: null,
                layoutY: null,
                semanticNodeId: null,
                textAdvanceWidth: Math.Max(0.01D, count * unitWidth),
                textPaintWidth: Math.Max(0.01D, count * unitWidth),
                featureSettings: run.Style.TextFeatureSettings,
                fontPalette: run.Style.FontPalette,
                fontDescriptor: run.Style.FontDescriptor).SetUnsynthesizedStyles(run.Style.UnsynthesizedStyles));
        }

        return new HtmlRenderSemanticGroup(
            HtmlRenderSemanticGroupRole.Artifact,
            x,
            y,
            Math.Max(0.01D, width),
            Math.Max(0.01D, lineHeight),
            new[] { paint },
            paintOrder,
            run.Source);
    }

    private readonly struct PagedFloatBoundary {
        internal PagedFloatBoundary(double remainingHeight, double pageHeight, double fragmentStart = 0D) {
            RemainingHeight = remainingHeight;
            PageHeight = pageHeight;
            FragmentStart = fragmentStart;
        }

        internal double RemainingHeight { get; }
        internal double PageHeight { get; }
        internal double FragmentStart { get; }

        internal PagedFloatBoundary Shift(double offset) => new PagedFloatBoundary(RemainingHeight - offset, PageHeight, FragmentStart - offset);

        internal bool ShouldDefer(double y, double floatHeight) =>
            RemainingHeight > 0.0001D
            && y < RemainingHeight - 0.0001D
            && y + floatHeight > RemainingHeight + 0.0001D
            && floatHeight <= PageHeight + 0.0001D;
    }

    private sealed class InlineFloatPlacement {
        internal InlineFloatPlacement(HtmlInlineRun run, double x, double y, double width, double height) {
            Run = run;
            X = x;
            Y = y;
            Width = width;
            Height = height;
        }

        internal HtmlInlineRun Run { get; }
        internal double X { get; }
        internal double Y { get; }
        internal double Width { get; }
        internal double Height { get; }
        internal double Right => X + Width;
        internal double Bottom => Y + Height;
    }

    private readonly struct InlineFloatBand {
        internal InlineFloatBand(double left, double right) {
            Left = left;
            Right = Math.Max(left, right);
        }

        internal double Left { get; }
        internal double Right { get; }
        internal double Width => Math.Max(0.01D, Right - Left);
    }
}
