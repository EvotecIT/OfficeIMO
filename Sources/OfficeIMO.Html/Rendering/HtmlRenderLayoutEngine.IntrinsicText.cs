using System.Text;
using System.Globalization;
using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    /// <summary>Measures existing intrinsic breaks, optionally sharing the caller's font measurement and work accounting.</summary>
    private double MeasureMinContentRuns(IReadOnlyList<IntrinsicTextRun> runs,
        Func<string, IntrinsicTextRun, double>? measure = null, double minimumWidth = 1D) {
        double Measure(string value, IntrinsicTextRun run) => measure != null
            ? measure(value, run) : MeasureInlineText(value, run.Style, run);
        double maximum = minimumWidth;
        double current = 0D;
        // Indentation contributes to required width without shifting the
        // content-relative tab stops used by ordinary inline layout.
        double firstLineIndent = 0D;
        bool hasContent = false;
        bool pendingAtomicBreak = false;
        UnicodeCategory? precedingCategory = null;
        List<(HtmlRenderBoxStyle Style, double Start, double End)>? cloned = null;
        Dictionary<HtmlRenderBoxStyle, double>? ends = null;
        foreach (IntrinsicTextRun edge in runs.Where(run => run.IsInlineInset && run.IsInlineInsetEnd)) {
            (ends ??= new())[edge.Style] = edge.ReplacedWidth;
        }
        void AddAdvance(double advance) {
            current += advance;
            hasContent = true;
        }
        void FinishSegment() {
            if (hasContent) maximum = Math.Max(maximum, firstLineIndent + current + (cloned?.Sum(edge => edge.End) ?? 0D));
            current = cloned?.Sum(edge => edge.Start) ?? 0D;
            firstLineIndent = 0D;
            hasContent = false;
            pendingAtomicBreak = false;
        }
        foreach (IntrinsicTextRun run in runs) {
            if (run.IsParagraphStart) {
                FinishSegment();
                precedingCategory = null;
                firstLineIndent = run.Style.TextIndent?.ResolveIntrinsicContribution() ?? 0D;
                continue;
            }
            if (run.IsInlineInset) {
                if (!run.IsInlineInsetEnd && pendingAtomicBreak) FinishSegment();
                AddAdvance(run.ReplacedMinWidth);
                if (run.Style.BoxDecorationBreak == "clone") {
                    if (run.IsInlineInsetEnd) {
                        cloned?.RemoveAll(edge => ReferenceEquals(edge.Style, run.Style));
                    } else {
                        double trailing = 0D;
                        ends?.TryGetValue(run.Style, out trailing);
                        (cloned ??= new()).Add((run.Style, run.ReplacedWidth, trailing));
                    }
                }
                continue;
            }
            if (run.IsForcedBreak) {
                FinishSegment();
                precedingCategory = null;
                continue;
            }
            if (run.IsFloat) {
                // A float can always drop below its neighbours, so only its own width is required.
                maximum = Math.Max(maximum, run.ReplacedMinWidth);
                continue;
            }
            if (pendingAtomicBreak) FinishSegment();
            if (run.IsReplaced) {
                precedingCategory = null;
                AddAdvance(run.ReplacedMinWidth);
                pendingAtomicBreak = !run.Style.PreventTextWrapping;
                continue;
            }
            UnicodeCategory? runPrecedingCategory = precedingCategory;
            if (run.Text.Length > 0) precedingCategory = GetPrecedingTextCategory(run.Text, run.Text.Length);
            if (run.Style.PreventTextWrapping) {
                AddAdvance(run.Text.IndexOf('\t') >= 0
                    ? MeasureTabExpandedText(run.Text, run.Style, current)
                    : Measure(run.Text, run));
                continue;
            }
            int start = 0;
            for (int index = 0; index <= run.Text.Length; index++) {
                bool atEnd = index == run.Text.Length;
                if (!atEnd && !IsCollapsibleCssWhitespace(run.Text[index])) continue;
                if (index > start) {
                    string token = run.Text.Substring(start, index - start);
                    bool breakEverywhere = run.Style.WordBreak == "break-all" || run.Style.OverflowWrap == "anywhere";
                    if (breakEverywhere) {
                        IReadOnlyList<string> elements = OfficeTextElements.Split(token);
                        for (int part = 0; part < elements.Count; part++) {
                            AddAdvance(Measure(elements[part], run));
                            if (part < elements.Count - 1) FinishSegment();
                        }
                    } else {
                        HyphenationToken hyphenation = PrepareHyphenationToken(token, token, run.Style);
                        string paintToken = hyphenation.PaintText;
                        IReadOnlyList<int> preferredBreaks = GetHtmlPreferredBreakPositions(paintToken,
                            run.Style.WordBreak != "keep-all", start == 0 ? runPrecedingCategory : GetPrecedingTextCategory(run.Text, start));
                        if (preferredBreaks.Count == 0 && hyphenation.PrimaryBreaks.Count == 0 && hyphenation.SecondaryBreaks.Count == 0) {
                            if (paintToken.Length > 0) AddAdvance(Measure(paintToken, run));
                        } else {
                            var hyphenationBreaks = new HashSet<int>(hyphenation.PrimaryBreaks.Concat(hyphenation.SecondaryBreaks));
                            int segmentStart = 0;
                            foreach (int end in preferredBreaks.Concat(hyphenationBreaks).Distinct().OrderBy(point => point)) {
                                if (end <= segmentStart || end > paintToken.Length) continue;
                                string segment = paintToken.Substring(segmentStart, end - segmentStart);
                                if (hyphenationBreaks.Contains(end)) segment += run.Style.HyphenateCharacter;
                                AddAdvance(Measure(segment, run));
                                FinishSegment();
                                segmentStart = end;
                            }
                            if (segmentStart < paintToken.Length) AddAdvance(Measure(paintToken.Substring(segmentStart), run));
                        }
                    }
                }
                if (!atEnd) {
                    if (run.Style.BreakSpaces) AddAdvance(Measure(run.Text[index].ToString(), run));
                    FinishSegment();
                    start = index + 1;
                }
            }
        }
        FinishSegment();
        return maximum;
    }

    private double MeasureMaxContentRuns(IReadOnlyList<IntrinsicTextRun> runs, double minimumWidth = 1D) {
        double maximum = minimumWidth;
        double current = 0D;
        double firstLineIndent = 0D;
        // The floats of a line stand beside its text; clear moves a float below the earlier ones on that side.
        double leftFloats = 0D, rightFloats = 0D;
        bool hasContent = false;
        void FinishLine() {
            if (hasContent) maximum = Math.Max(maximum, firstLineIndent + current + leftFloats + rightFloats);
            current = leftFloats = rightFloats = 0D;
            firstLineIndent = 0D;
            hasContent = false;
        }
        foreach (IntrinsicTextRun run in runs) {
            if (run.IsParagraphStart) {
                FinishLine();
                firstLineIndent = run.Style.TextIndent?.ResolveIntrinsicContribution() ?? 0D;
                continue;
            }
            if (run.IsForcedBreak) {
                FinishLine();
                continue;
            }
            hasContent = true;
            if (run.IsFloat) {
                if (run.Style.ClearSide != "none") {
                    maximum = Math.Max(maximum, firstLineIndent + current + leftFloats + rightFloats);
                    if (run.Style.ClearSide != "right") leftFloats = 0D;
                    if (run.Style.ClearSide != "left") rightFloats = 0D;
                }
                if (run.Style.FloatSide == "right") rightFloats += run.ReplacedWidth;
                else leftFloats += run.ReplacedWidth;
                continue;
            }
            current += run.IsReplaced
                ? run.ReplacedWidth
                : run.Text.IndexOf('\t') >= 0
                    ? MeasureTabExpandedText(run.Text, run.Style, current)
                    : MeasureMaxContentTextRun(run);
        }
        FinishLine();
        return maximum;
    }

    private double MeasureMaxContentTextRun(IntrinsicTextRun run) {
        double fullWidth = MeasureInlineText(run.Text, run.Style, run);
        if (!run.Text.Any(IsCollapsibleCssWhitespace)) return fullWidth;

        // Inline layout measures separate words and spaces. Some font shapers
        // return a slightly smaller width for the whole string, which can make
        // an auto-sized flex/grid item wrap despite using its max-content width.
        double inlineWidth = 0D;
        foreach (string token in Tokenize(run.Text, run.Style.PreserveWhitespace, run.Style.BreakSpaces)) {
            inlineWidth += MeasureInlineText(!run.Style.PreserveWhitespace && IsWhitespaceToken(token) ? " " : token, run.Style, run);
        }
        return Math.Max(fullWidth, inlineWidth);
    }

    private IReadOnlyList<IntrinsicTextRun> ResolveInFlowIntrinsicTextRuns(FlexItem item, double availableSize, int depth = 1, bool includeDescendantInsets = false) {
        var rawRuns = new List<IntrinsicTextRun>();
        if (item.Element == null) {
            if (item.Style.Font.Size > 0D) {
                rawRuns.Add(IntrinsicTextRun.ParagraphStart(item.Style));
                rawRuns.Add(new IntrinsicTextRun(item.TextContent, item.Style));
            }
        } else {
            AppendInFlowIntrinsicTextRuns(item.Element, item.Style, availableSize, depth, rawRuns, includeDescendantInsets);
        }
        return NormalizeIntrinsicTextRuns(rawRuns);
    }

    private IReadOnlyList<IntrinsicTextRun> NormalizeIntrinsicTextRuns(IReadOnlyList<IntrinsicTextRun> rawRuns) {
        rawRuns = PrepareIntrinsicFirstLetterRuns(rawRuns);
        rawRuns = ExpandIntrinsicPreservedLineBreaks(rawRuns);
        var normalized = new List<IntrinsicTextRun>();
        HtmlRenderBoxStyle? pendingWhitespaceStyle = null;
        bool hasLineContent = false;
        bool hasAnyContent = false;
        foreach (IntrinsicTextRun run in rawRuns) {
            if (run.IsParagraphStart) {
                pendingWhitespaceStyle = null;
                hasLineContent = false;
                normalized.Add(run);
                continue;
            }
            if (run.IsForcedBreak) {
                pendingWhitespaceStyle = null;
                hasLineContent = false;
                if (normalized.Count > 0 && !normalized[normalized.Count - 1].IsForcedBreak) {
                    normalized.Add(run);
                }
                continue;
            }
            if (run.IsFloat) {
                // Text beside a float still opens its own line, and a space before the float waits for the text after it.
                normalized.Add(run);
                hasAnyContent = true;
                continue;
            }
            if (run.IsReplaced) {
                if (pendingWhitespaceStyle != null) {
                    AppendNormalizedIntrinsicText(normalized, " ", pendingWhitespaceStyle);
                    pendingWhitespaceStyle = null;
                }
                normalized.Add(run);
                // Inline edges contribute width, but do not make leading
                // collapsible whitespace into content on the formatted line.
                if (!run.IsInlineInset) hasLineContent = true;
                hasAnyContent = true;
                continue;
            }
            // Selection sees source text even when the inherited font is zero;
            // only an effective positive-font fragment contributes to sizing.
            if (run.Style.Font.Size <= 0D) {
                // A suppressed collapsed space still separates intrinsic words.
                // Its source style measures the space with zero advance, while
                // the existing whitespace rules decide whether it permits a break.
                if (!run.Style.PreserveWhitespace && hasLineContent && run.Text.Any(IsCollapsibleCssWhitespace)) {
                    pendingWhitespaceStyle ??= run.Style;
                }
                continue;
            }
            string transformed = run.Text;
            if (run.Style.PreserveWhitespace) {
                if (pendingWhitespaceStyle != null) {
                    AppendNormalizedIntrinsicText(normalized, " ", pendingWhitespaceStyle);
                    pendingWhitespaceStyle = null;
                }

                int segmentStart = 0;
                for (int index = 0; index <= transformed.Length; index++) {
                    bool atEnd = index == transformed.Length;
                    bool atLineBreak = !atEnd && (transformed[index] == '\r' || transformed[index] == '\n');
                    if (!atEnd && !atLineBreak) continue;
                    if (index > segmentStart) {
                        AppendNormalizedIntrinsicText(normalized, transformed.Substring(segmentStart, index - segmentStart), run.Style);
                        hasLineContent = hasAnyContent = true;
                    }
                    if (atLineBreak) {
                        if (transformed[index] == '\r' && index + 1 < transformed.Length && transformed[index + 1] == '\n') index++;
                        if (normalized.Count > 0 && !normalized[normalized.Count - 1].IsForcedBreak) {
                            normalized.Add(IntrinsicTextRun.ForcedBreak(run.Style));
                        }
                        hasLineContent = false;
                        segmentStart = index + 1;
                    }
                }
                continue;
            }

            var text = new StringBuilder();
            foreach (char current in transformed) {
                if (IsCollapsibleCssWhitespace(current)) {
                    if (pendingWhitespaceStyle == null
                        && (hasLineContent || text.Length > 0)) {
                        pendingWhitespaceStyle = run.Style;
                    }
                    continue;
                }
                if (pendingWhitespaceStyle != null) {
                    if (ReferenceEquals(pendingWhitespaceStyle, run.Style)) {
                        text.Append(' ');
                    } else {
                        AppendNormalizedIntrinsicText(normalized, text.ToString(), run.Style);
                        text.Clear();
                        AppendNormalizedIntrinsicText(normalized, " ", pendingWhitespaceStyle);
                    }
                    pendingWhitespaceStyle = null;
                }
                text.Append(current);
            }
            if (text.Length == 0) continue;
            AppendNormalizedIntrinsicText(normalized, text.ToString(), run.Style);
            hasLineContent = hasAnyContent = true;
        }
        return hasAnyContent ? PrepareArabicJoiningIntrinsicRuns(normalized) : Array.Empty<IntrinsicTextRun>();
    }

    private static bool IsCollapsibleCssWhitespace(char value) => value is ' ' or '\t' or '\n' or '\f' or '\r';

    private static void AppendNormalizedIntrinsicText(List<IntrinsicTextRun> runs, string text, HtmlRenderBoxStyle style) {
        if (text.Length == 0) return;
        if (runs.Count > 0 && !runs[runs.Count - 1].IsForcedBreak
            && !runs[runs.Count - 1].IsParagraphStart
            && !runs[runs.Count - 1].IsReplaced && ReferenceEquals(runs[runs.Count - 1].Style, style)) {
            IntrinsicTextRun previous = runs[runs.Count - 1];
            runs[runs.Count - 1] = new IntrinsicTextRun(previous.Text + text, style);
        } else {
            runs.Add(new IntrinsicTextRun(text, style));
        }
    }

    // The widths of the elements that span all columns of the multi-column box being measured.
    private List<(double Minimum, double Maximum)>? _columnSpannerWidths;

    private void AppendInFlowIntrinsicTextRuns(
        IElement parent, HtmlRenderBoxStyle parentStyle, double availableSize, int depth, ICollection<IntrinsicTextRun> result,
        bool includeDescendantInsets, bool startsParagraph = true, IEnumerable<INode>? sourceNodes = null, bool flattenInternalTableBoxes = false) {
        List<(double Minimum, double Maximum)>? spanners = _columnSpannerWidths;
        // Only the flow of the columns themselves holds their spanners.
        if (spanners != null && !CanTraverseColumnSpannerSource(parent, parentStyle)) _columnSpannerWidths = null;
        AppendInFlowIntrinsicTextRunsCore(parent, parentStyle, availableSize, depth, result, includeDescendantInsets,
            startsParagraph, sourceNodes, flattenInternalTableBoxes);
        _columnSpannerWidths = spanners;
    }

    private void AppendInFlowIntrinsicTextRunsCore(
        IElement parent,
        HtmlRenderBoxStyle parentStyle,
        double availableSize,
        int depth,
        ICollection<IntrinsicTextRun> result,
        bool includeDescendantInsets,
        bool startsParagraph, IEnumerable<INode>? sourceNodes, bool flattenInternalTableBoxes) {
        if (parent.LocalName == "table") flattenInternalTableBoxes = parentStyle.Display == "inline";
        // A container for size queries is measured as if it was empty.
        if (parentStyle.ContainerType != "normal") return;
        if (sourceNodes == null && parentStyle.ColumnCount is > 1 && !parentStyle.ColumnWidth.HasValue
            && !IsFlexOrGridDisplay(parentStyle.Display) && parentStyle.Display is not ("table" or "inline-table")) {
            // Every column is as wide as the content asks for.
            int columns = parentStyle.ColumnCount.Value;
            HtmlRenderBoxStyle column = parentStyle.Clone();
            column.ColumnCount = null;
            var rawColumnRuns = new List<IntrinsicTextRun>();
            List<(double Minimum, double Maximum)>? outerSpanners = _columnSpannerWidths;
            var spannerWidths = _columnSpannerWidths = new List<(double Minimum, double Maximum)>();
            IElement? outerLegend = _legendAboveColumns;
            _legendAboveColumns = parent.LocalName == "fieldset" ? FindRenderedLegend(parent) : null;
            AppendInFlowIntrinsicTextRunsCore(parent, column, availableSize, depth, rawColumnRuns, includeDescendantInsets,
                startsParagraph: true, sourceNodes: null, flattenInternalTableBoxes);
            bool hasLegend = _legendAboveColumns != null;
            _legendAboveColumns = outerLegend;
            _columnSpannerWidths = outerSpanners;
            IReadOnlyList<IntrinsicTextRun> columnRuns = NormalizeIntrinsicTextRuns(rawColumnRuns);
            if (columnRuns.Count == 0 && spannerWidths.Count == 0 && !hasLegend) return;
            double gaps = (columns - 1) * (parentStyle.ColumnGapWasSpecified ? parentStyle.ColumnGap : parentStyle.Font.Size);
            double minimumColumns = columns * MeasureMinContentRuns(columnRuns) + gaps;
            double maximumColumns = columns * MeasureMaxContentRuns(columnRuns) + gaps;
            foreach ((double least, double most) in spannerWidths) {
                minimumColumns = Math.Max(minimumColumns, least);
                maximumColumns = Math.Max(maximumColumns, most);
            }
            (minimumColumns, maximumColumns) = IncludeLegendWidth(parent, parentStyle, availableSize, depth, minimumColumns, maximumColumns);
            result.Add(IntrinsicTextRun.Replaced(minimumColumns, maximumColumns, parentStyle));
            return;
        }
        if (parentStyle.Display is "flex" or "inline-flex"
            && TryCollectFlexItems(parent, availableSize, parentStyle, depth, captureRunningElements: false,
                out List<FlexItem> items, out _, registerOutOfFlowElements: false)) {
            (double minimumWidth, double width) = ResolveNestedWidths(NestedMeasurementKind.FlexContentWidths, parent, availableSize,
                parentStyle, depth, 0, (Engine: this, items, parentStyle, availableSize, depth),
                static call => call.Engine.ResolveFlexContentWidths(call.items, call.parentStyle, call.availableSize, call.depth));
            (minimumWidth, width) = IncludeLegendWidth(parent, parentStyle, availableSize, depth, minimumWidth, width);
            result.Add(IntrinsicTextRun.Replaced(minimumWidth, width, parentStyle));
            return;
        }
        // Subgrid axes are sized in their parent's inherited track context.
        // Only standalone grids can use the independent intrinsic-width owner.
        if (parentStyle.Display is "grid" or "inline-grid"
            && !IsSubgridTrackList(parentStyle.GridTemplateColumns) && !IsSubgridTrackList(parentStyle.GridTemplateRows)) {
            (double minimum, double maximum) = ResolveIntrinsicGridWidths(parent, availableSize, parentStyle, depth + 1, clampToAvailable: false);
            double insets = parentStyle.HorizontalInsets + parentStyle.MarginLeft + parentStyle.MarginRight;
            (minimum, maximum) = IncludeLegendWidth(parent, parentStyle, availableSize, depth,
                Math.Max(0D, minimum - insets), Math.Max(0D, maximum - insets));
            result.Add(IntrinsicTextRun.Replaced(minimum, maximum, parentStyle));
            return;
        }
        // Columns are laid out by their own container, which does not measure vertical lines.
        if (_verticalLineMeasurements == 0 && sourceNodes == null && IsVerticalWritingMode(parentStyle.WritingMode) && !HasMultiColumnLayout(parentStyle)) {
            result.Add(IntrinsicTextRun.Replaced(MeasureVerticalContentWidth(parent, parentStyle, availableSize, depth), parentStyle));
            return;
        }
        // Inline descendants retain the surrounding paragraph owner even when
        // they override text-indent. Blocks and atomic boxes measure their own
        // first formatted line; flex/grid containers contribute their items above.
        if (startsParagraph) result.Add(IntrinsicTextRun.ParagraphStart(parentStyle, parent, availableSize));
        HtmlListMarker? marker = sourceNodes != null ? null
            : parent.LocalName == "summary" ? ResolveDisclosureMarker(parent, parentStyle, availableSize)
            : parent.LocalName == "li" && parentStyle.ListStylePosition == "inside" ? ResolveListMarker(parent, parentStyle, availableSize) : null;
        if (marker != null) {
            result.Add(marker.Image == null ? new IntrinsicTextRun(marker.Content, marker.Style, textTransformPending: false)
                : IntrinsicTextRun.Replaced(marker.Image.Width, marker.Style));
        }
        if (sourceNodes == null) AppendGeneratedIntrinsicText(parent, HtmlPseudoElementKind.Before, parentStyle, availableSize, result);
        bool followsFloat = false;
        foreach (INode node in sourceNodes ?? parent.ChildNodes) {
            CheckCancellation();
            if (IsClosedDisclosureChild(node)) continue;
            if (node is IText text) {
                if (text.Data.Length > 0) result.Add(new IntrinsicTextRun(text.Data, parentStyle));
                if (!text.Data.All(IsCollapsibleCssWhitespace)) followsFloat = false;
                continue;
            }
            if (node is not IElement child || ShouldSkipElement(child) || ReferenceEquals(child, _legendAboveColumns)) continue;
            EnsureDepth(depth, child);
            // Empty descendants and cached style/text measurements still cost
            // traversal work before they contribute intrinsic content.
            ChargeLayoutOperation(HtmlRenderStyleResolver.DescribeSource(child));
            HtmlRenderBoxStyle childStyle = _styleResolver.Resolve(child, availableSize, parentStyle);
            if (IsRenderedLegend(child)) childStyle = BlockifyFlexItemStyle(childStyle);
            childStyle = PrepareButtonChildStyle(child, childStyle);
            childStyle = ForwardContainingHeightBasis(child, childStyle, parentStyle);
            if (childStyle.Display == "none" || childStyle.Position == "absolute" || childStyle.Position == "fixed") continue;
            if (includeDescendantInsets && !IsReplacedImageElement(child) && !IsFormControlElement(child.LocalName)) {
                childStyle = _styleResolver.ResolveIntrinsicMeasurementStyle(child, childStyle);
            }
            if (_columnSpannerWidths is { } spanners && IsColumnSourceSpanner(child, childStyle)) {
                _columnSpannerWidths = null;
                spanners.Add(UsesTableIntrinsicSizing(child, childStyle)
                    ? ResolveIntrinsicTableOuterWidths(child, childStyle, availableSize, depth + 1)
                    : ResolveGridContentContributions(new FlexItem(child, childStyle, 0), availableSize, depth + 1, includeDescendantInsets: true));
                _columnSpannerWidths = spanners;
                result.Add(IntrinsicTextRun.ForcedBreak(childStyle));
                continue;
            }
            if (_verticalLineMeasurements > 0 && childStyle.FloatSide == "none") {
                bool block = HtmlRenderStyleResolver.IsBlockElement(child, childStyle);
                if (block || childStyle.Display is "inline-block" or "inline-flex" or "inline-grid" || IsReplacedImageElement(child)) {
                    if (block) result.Add(IntrinsicTextRun.ForcedBreak(childStyle));
                    result.Add(IntrinsicTextRun.Replaced(
                        MeasureVerticalLineContribution(child, childStyle, parentStyle, availableSize, depth + 1, atomic: !block), childStyle));
                    if (block) result.Add(IntrinsicTextRun.ForcedBreak(childStyle));
                    continue;
                }
            }
            if (childStyle.FloatSide is "left" or "right") {
                HtmlRenderBoxStyle floatStyle = _styleResolver.ResolveIntrinsicMeasurementStyle(child, childStyle);
                (double Minimum, double Maximum) floatWidths = UsesTableIntrinsicSizing(child, childStyle)
                    ? ResolveIntrinsicTableOuterWidths(child, childStyle, availableSize, depth + 1)
                    : ResolveGridContentContributions(new FlexItem(child, floatStyle, 0), availableSize, depth + 1, includeDescendantInsets: true);
                result.Add(IntrinsicTextRun.Float(floatWidths.Minimum, floatWidths.Maximum, childStyle));
                followsFloat = true;
                continue;
            }
            // A box with its own formatting context stands beside the floats before it instead of below them.
            bool standsBesideFloat = followsFloat && childStyle.ClearSide == "none"
                && (UsesTableIntrinsicSizing(child, childStyle) || EstablishesIndependentFloatContext(childStyle));
            followsFloat = false;
            if (UsesTableIntrinsicSizing(child, childStyle)) {
                bool blockTable = childStyle.Display == "table";
                if (blockTable && !standsBesideFloat) result.Add(IntrinsicTextRun.ForcedBreak(childStyle));
                (double Minimum, double Maximum) widths = ResolveIntrinsicTableOuterWidths(child, childStyle, availableSize, depth + 1);
                result.Add(IntrinsicTextRun.Replaced(widths.Minimum, widths.Maximum, childStyle));
                if (blockTable) result.Add(IntrinsicTextRun.ForcedBreak(childStyle));
                continue;
            }
            if (string.Equals(child.LocalName, "br", StringComparison.OrdinalIgnoreCase)) {
                result.Add(IntrinsicTextRun.ForcedBreak(childStyle));
                continue;
            }
            // A native table displayed inline retains its legacy inline text flow;
            // its internal row and cell boxes cannot split the surrounding paragraph.
            bool establishesLineBoundary = HtmlRenderStyleResolver.IsBlockElement(child, childStyle)
                && !(flattenInternalTableBoxes && IsInternalTableDisplay(childStyle.Display))
                && (!includeDescendantInsets || childStyle.FloatSide == "none");
            bool isReplacedChild = IsReplacedImageElement(child)
                || (IsFormControlElement(child.LocalName.ToLowerInvariant()) && !UsesButtonChildLayout(child));
            if ((includeDescendantInsets || standsBesideFloat) && establishesLineBoundary && !isReplacedChild) {
                HtmlRenderBoxStyle intrinsicStyle = childStyle;
                IReadOnlyList<IntrinsicTextRun> childRuns = ResolveInFlowIntrinsicTextRuns(
                    new FlexItem(child, intrinsicStyle, 0), availableSize, depth + 1,
                    includeDescendantInsets);
                double measuredMinimum = MeasureMinContentRuns(childRuns);
                double measuredMaximum = MeasureMaxContentRuns(childRuns);
                double minimum = ResolveGridMeasuredContribution(intrinsicStyle, measuredMinimum);
                double maximum = ResolveGridMeasuredContribution(intrinsicStyle, measuredMaximum);
                if (intrinsicStyle.HasIntrinsicWidths) {
                    (minimum, maximum) = ResolveIntrinsicWidthContributions(intrinsicStyle,
                        measuredMinimum, measuredMaximum, availableSize);
                } else if (intrinsicStyle.ExplicitWidth.HasValue && !intrinsicStyle.ExplicitWidthUsesPercentage) {
                    TryResolveDefiniteGridContribution(new FlexItem(child, intrinsicStyle, 0), availableSize, out double authored);
                    minimum = authored;
                    maximum = authored;
                }
                if (!standsBesideFloat) result.Add(IntrinsicTextRun.ForcedBreak(childStyle));
                result.Add(IntrinsicTextRun.Replaced(minimum, Math.Max(minimum, maximum), intrinsicStyle));
                result.Add(IntrinsicTextRun.ForcedBreak(childStyle));
                continue;
            }
            if (establishesLineBoundary && !standsBesideFloat) result.Add(IntrinsicTextRun.ForcedBreak(childStyle));
            if (IsFormControlElement(child.LocalName.ToLowerInvariant()) && !UsesButtonChildLayout(child)) {
                (double least, double most) = ResolveFormControlContributions(child, childStyle, availableSize, depth);
                result.Add(IntrinsicTextRun.Replaced(least, most, childStyle));
            } else if (IsReplacedImageElement(child)) {
                double width = ResolveIntrinsicReplacedImageBoxWidth(child, childStyle) + childStyle.MarginLeft + childStyle.MarginRight;
                // A cyclic percentage width or maximum can compress replaced content
                // during minimum sizing; its definite constraints still apply.
                double minimumWidth = childStyle.ExplicitWidthUsesPercentage || childStyle.MaxWidthUsesPercentage
                    ? ResolveCompressibleReplacedMinimumWidth(childStyle)
                    : width;
                result.Add(IntrinsicTextRun.Replaced(minimumWidth, width, childStyle));
            } else if (childStyle.Display is "inline-block" or "inline-flex" or "inline-grid"
                && child.LocalName != "math" && (!IsFormControlElement(child.LocalName) || UsesButtonChildLayout(child))) {
                var atomic = new FlexItem(child, childStyle, 0);
                (double Minimum, double Maximum) widths = ResolveGridContentContributions(atomic, availableSize, depth + 1, includeDescendantInsets);
                result.Add(IntrinsicTextRun.Replaced(widths.Minimum, widths.Maximum, parentStyle));
            } else {
                double leadingInset = includeDescendantInsets && childStyle.Display != "contents"
                    ? childStyle.BorderLeftWidth + childStyle.PaddingLeft + childStyle.MarginLeft
                    : 0D;
                double trailingInset = includeDescendantInsets && childStyle.Display != "contents"
                    ? childStyle.BorderRightWidth + childStyle.PaddingRight + childStyle.MarginRight
                    : 0D;
                if (leadingInset != 0D || trailingInset != 0D) result.Add(IntrinsicTextRun.InlineInset(leadingInset, childStyle));
                AppendInFlowIntrinsicTextRuns(child, childStyle, availableSize, depth + 1, result,
                    includeDescendantInsets, startsParagraph: establishesLineBoundary,
                    flattenInternalTableBoxes: flattenInternalTableBoxes);
                if (leadingInset != 0D || trailingInset != 0D) result.Add(IntrinsicTextRun.InlineInset(trailingInset, childStyle, closing: true));
            }
            if (establishesLineBoundary) result.Add(IntrinsicTextRun.ForcedBreak(childStyle));
        }
        if (sourceNodes == null) AppendGeneratedIntrinsicText(parent, HtmlPseudoElementKind.After, parentStyle, availableSize, result);
    }

    private (double Minimum, double Maximum) ResolveFlexContentWidths(List<FlexItem> items, HtmlRenderBoxStyle parentStyle,
        double availableSize, int depth) {
        bool column = parentStyle.FlexDirection is "column" or "column-reverse";
        double width = 0D;
        double minimumWidth = 0D;
        foreach (FlexItem item in items) {
            NormalizeFlexIntrinsicConstraints(item);
            if (!column) ResolveFlexBasisItemWidths(item, availableSize, depth);
            // Resolve the child's content once for both contributions. Recursive
            // flex containers must not duplicate that traversal at every level.
            if (item.Element != null && HasUnresolvedIntrinsicWidths(item.Style) && !IsReplacedImageElement(item.Element)) {
                (double least, double most) = ResolveGridContentContributions(item, availableSize, depth + 1, includeDescendantInsets: true);
                if (!column && item.Style.FlexShrink == 0D) least = most;
                width = column ? Math.Max(width, most) : width + most;
                minimumWidth = column || parentStyle.FlexWrap != "nowrap" ? Math.Max(minimumWidth, least) : minimumWidth + least;
                continue;
            }
            bool definite = TryResolveDefiniteGridContribution(item, availableSize, out double minimumContribution);
            IReadOnlyList<IntrinsicTextRun>? childRuns = definite ? null : ResolveInFlowIntrinsicTextRuns(item, availableSize, depth + 1);
            if (!definite) minimumContribution = ResolveGridMeasuredContribution(item.Style, MeasureMinContentRuns(childRuns!));
            if (!column && !item.Style.MinWidth.HasValue && item.Style.OverflowX is "visible" or "clip")
                item.AutomaticMinimumMainSize = definite && item.Style.FlexBasis != "auto"
                    ? ResolveFlexAutomaticMinimumWidth(item, availableSize) : minimumContribution;
            double contribution = column ? ResolveColumnFlexCrossBasis(item, availableSize, depth + 1, childRuns)
                : ResolveFlexMaxContentContribution(item, availableSize, depth + 1, childRuns);
            bool limitedByBasis = item.Style.FlexGrow == 0D && definite && item.Style.FlexBasis != "auto";
            if (!column && (item.Style.FlexShrink == 0D || limitedByBasis)) {
                double basis = ClampFlexMainSize(item, ResolveFlexBasis(item, availableSize, depth + 1, childRuns), vertical: false);
                if (limitedByBasis) minimumContribution = Math.Min(minimumContribution, basis);
                if (item.Style.FlexShrink == 0D) minimumContribution = Math.Max(minimumContribution, basis);
            }
            width = column ? Math.Max(width, contribution) : width + contribution;
            minimumWidth = column || parentStyle.FlexWrap != "nowrap"
                ? Math.Max(minimumWidth, minimumContribution) : minimumWidth + minimumContribution;
        }
        if (!column) width += parentStyle.ColumnGap * Math.Max(0, items.Count - 1);
        if (!column && parentStyle.FlexWrap == "nowrap") minimumWidth += parentStyle.ColumnGap * Math.Max(0, items.Count - 1);
        return (minimumWidth, width);
    }

    private void AppendGeneratedIntrinsicText(
        IElement element,
        HtmlPseudoElementKind kind,
        HtmlRenderBoxStyle parentStyle,
        double availableSize,
        ICollection<IntrinsicTextRun> result) {
        if (!_generatedContent.TryGetContent(element, kind, out _)
            || !_styleResolver.TryResolvePseudo(element, kind, availableSize, parentStyle, out HtmlRenderBoxStyle style)
            || style.Display == "none"
            || style.Position == "absolute"
            || style.Position == "fixed") return;
        bool establishesLineBoundary = style.Display == "block" || style.Display == "flow-root" || style.Display == "list-item" || style.Display == "table" || style.Display == "flex" || style.Display == "grid";
        List<IntrinsicTextRun>? blockRuns = establishesLineBoundary ? new List<IntrinsicTextRun>() : null;
        ICollection<IntrinsicTextRun> generated = blockRuns != null ? blockRuns : result;
        if (establishesLineBoundary) generated.Add(IntrinsicTextRun.ParagraphStart(style));
        var inlineRuns = new List<HtmlInlineRun>();
        AddGeneratedInlineRun(element, kind, availableSize, null, parentStyle, null, 0D, 0D, inlineRuns);
        foreach (HtmlInlineRun run in inlineRuns) {
            if (run.InlineEdgeBoundary is { } edge) {
                generated.Add(IntrinsicTextRun.InlineInset(edge.Opening ? edge.Scope.Start : edge.Scope.End, run.Style, closing: !edge.Opening));
            } else if (run.AtomicBlock != null) {
                generated.Add(run.FloatSide is "left" or "right"
                    ? IntrinsicTextRun.Float(run.AtomicBlock.Width, run.AtomicBlock.Width, run.Style)
                    : IntrinsicTextRun.Replaced(run.AtomicBlock.Width, run.Style));
            } else if (run.Text == "\u2028") {
                // A pre-line break in generated content breaks the line, as it does in line layout.
                generated.Add(IntrinsicTextRun.ForcedBreak(run.Style));
            } else if (run.Text.Length > 0) {
                generated.Add(new IntrinsicTextRun(run.Text, run.Style, textTransformPending: run.TextTransformPending));
            }
        }
        if (blockRuns != null) {
            IReadOnlyList<IntrinsicTextRun> runs = NormalizeIntrinsicTextRuns(blockRuns);
            double measuredMinimum = MeasureMinContentRuns(runs);
            double measuredMaximum = MeasureMaxContentRuns(runs);
            (double minimum, double maximum) = style.HasIntrinsicWidths
                ? ResolveIntrinsicWidthContributions(style, measuredMinimum, measuredMaximum, availableSize)
                : TryResolveDefiniteIntrinsicBoxContribution(style, out double authored)
                    ? (authored, authored)
                    : (ResolveGridMeasuredContribution(style, measuredMinimum), ResolveGridMeasuredContribution(style, measuredMaximum));
            if (style.FloatSide is "left" or "right") {
                result.Add(IntrinsicTextRun.Float(minimum, Math.Max(minimum, maximum), style));
                return;
            }
            result.Add(IntrinsicTextRun.ForcedBreak(style));
            result.Add(IntrinsicTextRun.Replaced(minimum, Math.Max(minimum, maximum), style));
            result.Add(IntrinsicTextRun.ForcedBreak(style));
        }
    }

    // pre-line text measures its lines separately, as line layout breaks it. Zero-size text only
    // gives context to line layout, so its line feeds do not break there.
    private static IReadOnlyList<IntrinsicTextRun> ExpandIntrinsicPreservedLineBreaks(IReadOnlyList<IntrinsicTextRun> runs) {
        if (!runs.Any(run => run.Style.PreserveLineBreaks && !run.Style.PreserveWhitespace && run.Text.IndexOfAny(SegmentBreakCharacters) >= 0
                || run.Style.CollapseSegmentBreaks && run.Text.IndexOfAny(PreserveSpacesConvertedCharacters) >= 0)) return runs;
        var expanded = new List<IntrinsicTextRun>(runs.Count + 4);
        foreach (IntrinsicTextRun run in runs) {
            // preserve-spaces measures segment breaks and tabs as the spaces it paints.
            if (run.Style.CollapseSegmentBreaks && !run.IsForcedBreak && !run.IsReplaced && !run.IsParagraphStart
                && run.Text.IndexOfAny(PreserveSpacesConvertedCharacters) >= 0) {
                expanded.Add(new IntrinsicTextRun(ReplaceSegmentBreaks(run.Text), run.Style));
                continue;
            }
            if (!run.Style.PreserveLineBreaks || run.Style.PreserveWhitespace || run.Style.Font.Size <= 0D || run.IsForcedBreak || run.IsReplaced
                || run.IsParagraphStart || run.Text.IndexOfAny(SegmentBreakCharacters) < 0) {
                expanded.Add(run);
                continue;
            }
            AddPreservedLineBreakRuns(run.Text, text => expanded.Add(new IntrinsicTextRun(text, run.Style)),
                () => expanded.Add(IntrinsicTextRun.ForcedBreak(run.Style)));
        }
        return expanded;
    }

    private sealed class IntrinsicTextRun {
        internal IntrinsicTextRun(string text, HtmlRenderBoxStyle style,
            bool isForcedBreak = false, bool isReplaced = false, double replacedWidth = 0D,
            double? replacedMinWidth = null, bool isInlineInset = false, bool isInlineInsetEnd = false,
            bool isParagraphStart = false, IElement? firstLetterOwner = null,
            double firstLetterContainingWidth = 0D, bool textTransformPending = true) {
            Text = text;
            Style = style;
            IsForcedBreak = isForcedBreak;
            IsParagraphStart = isParagraphStart;
            FirstLetterOwner = firstLetterOwner;
            FirstLetterContainingWidth = firstLetterContainingWidth;
            TextTransformPending = textTransformPending;
            IsReplaced = isReplaced;
            IsInlineInset = isInlineInset;
            IsInlineInsetEnd = isInlineInsetEnd;
            ReplacedWidth = replacedWidth;
            ReplacedMinWidth = replacedMinWidth ?? replacedWidth;
        }

        internal static IntrinsicTextRun ForcedBreak(HtmlRenderBoxStyle style) => new(string.Empty, style, isForcedBreak: true);
        internal static IntrinsicTextRun ParagraphStart(HtmlRenderBoxStyle style, IElement? firstLetterOwner = null, double firstLetterContainingWidth = 0D) =>
            new(string.Empty, style, isParagraphStart: true, firstLetterOwner: firstLetterOwner, firstLetterContainingWidth: firstLetterContainingWidth);
        internal static IntrinsicTextRun Replaced(double width, HtmlRenderBoxStyle style) => new(string.Empty, style, isReplaced: true, replacedWidth: width);
        internal static IntrinsicTextRun Replaced(double minimum, double maximum, HtmlRenderBoxStyle style) =>
            new(string.Empty, style, isReplaced: true, replacedWidth: maximum, replacedMinWidth: minimum);
        internal static IntrinsicTextRun Float(double minimum, double maximum, HtmlRenderBoxStyle style) =>
            new(string.Empty, style, isReplaced: true, replacedWidth: maximum, replacedMinWidth: minimum) { IsFloat = true };
        internal static IntrinsicTextRun InlineInset(double width, HtmlRenderBoxStyle style, bool closing = false) =>
            new(string.Empty, style, isReplaced: true, replacedWidth: width, isInlineInset: true, isInlineInsetEnd: closing);

        internal string Text { get; }
        internal OfficePreparedTextShaping? PreparedShaping { get; set; }
        internal bool PreserveContextualFallback { get; set; }
        internal HtmlRenderBoxStyle Style { get; }
        internal bool IsForcedBreak { get; }
        internal bool IsParagraphStart { get; }
        internal IElement? FirstLetterOwner { get; }
        internal double FirstLetterContainingWidth { get; }
        internal bool TextTransformPending { get; }
        internal bool IsReplaced { get; }
        internal bool IsInlineInset { get; }
        internal bool IsFloat { get; private init; }
        internal bool IsInlineInsetEnd { get; }
        internal double ReplacedWidth { get; }
        internal double ReplacedMinWidth { get; }
    }

}
