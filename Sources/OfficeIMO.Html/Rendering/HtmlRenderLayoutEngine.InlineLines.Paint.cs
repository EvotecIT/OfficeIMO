using AngleSharp.Dom;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private HtmlInlineLayout RenderInlineLines(
        IReadOnlyList<InlineLine> lines,
        double width,
        HtmlRenderBoxStyle paragraphStyle,
        IElement? formattingContainer,
        IReadOnlyList<InlineFloatPlacement>? floatPlacements = null,
        double minimumHeight = 0D,
        bool supportsContinuationReflow = false,
        bool isInlineContinuation = false,
        InlinePaintCapture? paintCapture = null, IReadOnlyList<HtmlFloatExclusion>? flowExclusions = null,
        double localFloatPageHeight = 0D) {
        var visuals = new List<HtmlRenderVisual>();
        InlineLineMaps maps = RentInlineLineMaps();
        Dictionary<IElement, List<HtmlRenderVisual>> ownedVisuals = maps.OwnedVisuals;
        Dictionary<IElement, InlineContainingBounds> inlineBounds = maps.InlineBounds;
        Dictionary<IElement, InlineAnchorBounds> anchorBounds = maps.AnchorBounds;
        // Ascending distinct offsets. Lines add them in order, so an insertion is nearly always an append.
        var breakOffsets = new List<double>(lines.Count + 1);
        var breakProgress = new List<HtmlInlineBreakProgress>(lines.Count);
        var runningStringAssignments = new List<HtmlCssRunningStringAssignment>();
        bool hasFloats = floatPlacements?.Count > 0;
        var forcedBreaks = hasFloats ? new List<HtmlRenderForcedBreak>() : null;
        var lineBreakGroups = hasFloats ? new List<HtmlRenderLineBreakGroup>() : null;
        var continuationGroups = hasFloats ? new List<HtmlRenderContinuationGroup>() : null;
        var trailingGroups = hasFloats ? new List<HtmlRenderTrailingGroup>() : null;
        _currentInlineEdgeGeometry.Clear();
        double[] lineJustification = ApplyInlineLineJustification(lines, width, paragraphStyle, out JustificationLimit justificationLimits);
        ReportJustificationLimits(justificationLimits, paragraphStyle, formattingContainer);
        var mergedLines = new IReadOnlyList<InlineSegment>[lines.Count];
        for (int index = 0; index < mergedLines.Length; index++) mergedLines[index] = MergeAdjacentInlineSegments(lines[index].Segments);
        IReadOnlyList<IReadOnlyList<InlineSegment>>? resolvedBidiLines = ResolveInlineParagraphSegments(
            mergedLines,
            paragraphStyle.Direction,
            index => lines[index].HasForcedBreak);

        if (floatPlacements != null) {
            foreach (InlineFloatPlacement placement in floatPlacements) {
                HtmlInlineRun run = placement.Run;
                HtmlRenderFlowBlock block = run.FloatingBlock!;
                RecordInlineOwnerGeometry(run, formattingContainer, placement.X, placement.Y, placement.Width, placement.Height, inlineBounds,
                    decorationFragment: !run.IsFirstLetter);
                bool ownsAnchorFragment = AtomicRunOwnsAnchorFragment(run, block);
                if (!ownsAnchorFragment) RecordInlineAnchorGeometry(run, formattingContainer, placement.X, placement.Y,
                    placement.Width, placement.Height, anchorBounds);
                foreach (HtmlCssRunningStringAssignment assignment in block.RunningStringAssignments) {
                    runningStringAssignments.Add(assignment.Translate(placement.Y));
                }
                AppendFloatFragmentationMetadata(block, placement, forcedBreaks!, lineBreakGroups!, continuationGroups!, trailingGroups!);
                if (run.Style.PaintVisible) {
                    FloatPaint? identity = _options.Mode == HtmlRenderMode.Paged && block.Visuals.Count > 1 ? new FloatPaint() : null;
                    foreach (HtmlRenderVisual visual in block.Visuals) {
                        HtmlRenderVisual floated = visual.Translate(placement.X, placement.Y, visuals.Count);
                        if (run.PaintOffsetX != 0D || run.PaintOffsetY != 0D) {
                            floated = floated.TranslateRelativePaint(run.PaintOffsetX, run.PaintOffsetY, visuals.Count);
                        }
                        floated.PaintPhase = HtmlRenderPaintPhase.Float;
                        if (identity != null && floated.PaintProjectionIdentity == null) floated = floated.IdentifyPaintProjection(identity);
                        AddInlineOwnedVisual(
                            visuals,
                            ownedVisuals,
                            floated,
                            run.OwnerElement,
                            formattingContainer);
                    }
                    if (run.LinkUri != null && !ownsAnchorFragment) {
                        OfficeShape linkArea = OfficeShape.Rectangle(placement.Width, placement.Height);
                        linkArea.FillColor = null;
                        linkArea.StrokeWidth = 0D;
                        AddInlineOwnedVisual(
                            visuals,
                            ownedVisuals,
                            new HtmlRenderShape(linkArea, placement.X, placement.Y, visuals.Count, run.LinkUri, run.Source)
                                .TranslateRelativePaint(run.PaintOffsetX, run.PaintOffsetY, visuals.Count),
                            run.OwnerElement,
                            formattingContainer);
                    }
                }
            }
        }

        double flowY = 0D;
        double emphasisSpace = 0D;
        int logicalCharacters = 0;
        for (int lineIndex = 0; lineIndex < lines.Count; lineIndex++) {
            InlineLine current = lines[lineIndex];
            double lineHeight = current.ResolveLineHeight(paragraphStyle.LineHeight);
            bool alignTextBaseline = current.HasMixedTextSizes(paragraphStyle);
            bool emptyAtomicBaseline = TryResolveEmptyInlineBlockLineMetrics(current, paragraphStyle, ref lineHeight, out double resolvedEmptyBaseline);
            double resolvedTextBaseline = 0D;
            bool ordinaryLineCarrier = false;
            bool textLineMetrics = !emptyAtomicBaseline
                && TryResolveTextOnlyLineMetrics(current, paragraphStyle, ref lineHeight, out resolvedTextBaseline, out ordinaryLineCarrier);
            alignTextBaseline |= textLineMetrics;
            double baseline = emptyAtomicBaseline ? resolvedEmptyBaseline : textLineMetrics ? resolvedTextBaseline : alignTextBaseline || current.SharesAtomicBaseline
                ? ResolveInlineSharedBaseline(current, paragraphStyle, ref lineHeight)
                : current.ResolveBaseline(paragraphStyle);
            AlignedInlineLine? aligned = current.AlignedMetrics ?? ResolveAlignedInlineLine(current, paragraphStyle);
            if (aligned != null) {
                lineHeight = aligned.Height;
                baseline = aligned.Baseline;
                alignTextBaseline = true;
                emptyAtomicBaseline = false;
                textLineMetrics = false;
                ordinaryLineCarrier = false;
            }
            double lineY = current.HasExplicitPlacement ? current.Y + emphasisSpace : flowY;
            if (textLineMetrics || aligned != null || alignTextBaseline || current.SharesAtomicBaseline) {
                (double above, double below) = ResolveEmphasisSpace(current, paragraphStyle, lineHeight, baseline);
                lineY += above;
                lineHeight += below;
                emphasisSpace += above + below;
            }
            double availableWidth = current.ResolveAvailableWidth(width);
            double lineX = (current.HasExplicitPlacement ? current.X : 0D) + current.IndentOffset;
            double lineExtent = current.Width + lineJustification[lineIndex];
            double offsetX = lineJustification[lineIndex] > 0D
                ? 0D
                : current.ResolveAlignmentOffset(ResolveInlineLineAlignment(lines, lineIndex, paragraphStyle), width);
            double lineStart = lineX + offsetX;
            double lineRight = lineX + availableWidth;
            IReadOnlyList<InlineSegment> paintLineSegments = resolvedBidiLines?[lineIndex] ?? mergedLines[lineIndex];
            bool lineBidiResolved = resolvedBidiLines != null;
            bool rightToLeftLine = !lineBidiResolved
                && string.Equals(paragraphStyle.Direction, "rtl", StringComparison.Ordinal)
                && (current.Segments.Any(segment => OfficeTextElements.ContainsRightToLeft(segment.Text))
                    // Boxes without text follow the paragraph's direction too.
                    || current.Segments.All(static segment => string.IsNullOrWhiteSpace(segment.Text)));
            double cursor = rightToLeftLine ? lineStart + lineExtent : lineStart;
            IReadOnlyList<InlineSegment> visualSegments = rightToLeftLine ? paintLineSegments.Reverse().ToArray() : paintLineSegments;
            current.PlaceInlineScopes(visualSegments, lineStart, _currentInlineEdgeGeometry);
            ReportSplitClonedInlineBoxes();
            bool separatesNextLine = lineIndex < lines.Count - 1 && (current.EndsAtSpace || current.HasForcedBreak);
            // The piece that is last in the source holds the separator, wherever reordering paints it.
            HtmlInlineRun? lastTextRun = separatesNextLine
                ? mergedLines[lineIndex].LastOrDefault(static segment => segment.Run.AtomicBlock != null
                    ? HtmlRenderLogicalText.FindLastText(segment.Run.AtomicBlock.Visuals) != null
                    : segment.Run.LogicalTextOrder.HasValue && segment.Text.Length > 0 && !IsWhitespaceToken(segment.Text))?.Run : null;
            int? lastTextOrder = lastTextRun?.AtomicBlock == null ? lastTextRun?.LogicalTextOrder : null;
            InlineSegment? lastTextSegment = lastTextOrder.HasValue
                ? paintLineSegments.LastOrDefault(segment => segment.Run.LogicalTextOrder == lastTextOrder) : null;
            int lineVisualStart = visuals.Count;
            var lineDecorations = new List<InlineTextDecoration>();
            for (int paintIndex = 0; paintIndex < paintLineSegments.Count; paintIndex++) {
                InlineSegment segment = paintLineSegments[paintIndex];
                double x = rightToLeftLine
                    ? cursor - segment.TrailingAdvance - segment.Width - segment.JustificationAdvance
                    : cursor + segment.LeadingAdvance;
                void PaintEmptyGeneratedBox() {
                    if (segment.Run.InlineEdgeScopes.Count == 0 || !segment.Run.Style.PaintVisible) return;
                    // Without glyphs of its own, the box stands on the baseline of its line, moved by its vertical alignment.
                    double boxBaseline = aligned != null ? ResolveAlignedTextBaseline(aligned, segment) : baseline;
                    AddGeneratedInlineBoxPaint(current, segment.Run, lineY + boxBaseline + segment.Run.Style.BaselineOffset, visuals, ownedVisuals, formattingContainer);
                }
                if (segment.Run.IsBidiBoundary) continue;
                if (segment.Run.RunningStringElement != null) {
                    runningStringAssignments.AddRange(ResolveRunningStringAssignments(
                        segment.Run.RunningStringElement,
                        segment.Run.Style,
                        lineY));
                } else if (segment.Run.RunningElementAssignment != null) {
                    runningStringAssignments.AddRange(segment.Run.RunningElementAssignments.Select(assignment => assignment.Translate(lineY)));
                } else if (segment.Run.PositionedMarkerElement != null) {
                    RecordInlineStaticMarker(segment.Run, formattingContainer, x, lineY, lineHeight, inlineBounds);
                    EnsureInlineStackingOwner(segment.Run.OwnerElement, formattingContainer, ownedVisuals);
                } else if (segment.Run.LeaderPattern != null) {
                    RecordInlineOwnerGeometry(segment.Run, formattingContainer, x, lineY, segment.Width, lineHeight, inlineBounds);
                    RecordInlineAnchorGeometry(segment.Run, formattingContainer, x, lineY,
                        segment.Width, lineHeight, anchorBounds);
                    EnsureInlineStackingOwner(segment.Run.OwnerElement, formattingContainer, ownedVisuals);
                    PaintEmptyGeneratedBox();
                    if (segment.Width > 0.0001D && segment.Run.Style.PaintVisible && segment.Run.LeaderPattern != " ") {
                        HtmlRenderVisual leaderVisual = CreateLeaderVisual(segment.Run, x, lineY, segment.Width, lineHeight, visuals.Count);
                        AddInlineOwnedVisual(
                            visuals,
                            ownedVisuals,
                            leaderVisual.TranslateRelativePaint(segment.Run.PaintOffsetX, segment.Run.PaintOffsetY, leaderVisual.PaintOrder),
                            segment.Run.OwnerElement,
                            formattingContainer);
                    }
                } else if (segment.Run.IsEmptyInlineBox) {
                    RecordInlineOwnerGeometry(segment.Run, formattingContainer, x, lineY, 0D, lineHeight, inlineBounds);
                    RecordInlineAnchorGeometry(segment.Run, formattingContainer, x, lineY, 0D, lineHeight, anchorBounds);
                    EnsureInlineStackingOwner(segment.Run.OwnerElement, formattingContainer, ownedVisuals);
                    PaintEmptyGeneratedBox();
                } else if (segment.Run.AtomicBlock != null) {
                    HtmlRenderFlowBlock atomic = segment.Run.AtomicBlock;
                    double atomicBaseline = segment.Run.AtomicBaseline ?? atomic.Height;
                    double atomicY = lineY + Math.Max(0D, (current.SharesAtomicBaseline || emptyAtomicBaseline ? baseline : lineHeight) - atomicBaseline);
                    if (segment.Run.Style.TableVerticalAlignment == "top") atomicY = lineY;
                    if (aligned != null && aligned.AtomicTops.TryGetValue(segment.Run, out double alignedTop))
                        atomicY = lineY + aligned.Baseline + alignedTop;
                    RecordInlineOwnerGeometry(segment.Run, formattingContainer, x, atomicY, segment.Width, atomic.Height, inlineBounds);
                    double anchorTop = Math.Min(lineY, atomicY);
                    RecordInlineAnchorGeometry(segment.Run, formattingContainer, x, anchorTop,
                        segment.Width, Math.Max(lineY + lineHeight, atomicY + atomic.Height) - anchorTop,
                        anchorBounds);
                    foreach (HtmlCssRunningStringAssignment assignment in atomic.RunningStringAssignments) {
                        runningStringAssignments.Add(assignment.Translate(atomicY));
                    }
                    EnsureInlineStackingOwner(segment.Run.OwnerElement, formattingContainer, ownedVisuals);
                    if (segment.Run.Style.PaintVisible) {
                        AddGeneratedInlineBoxPaint(current, segment.Run, atomicY + atomicBaseline, visuals, ownedVisuals, formattingContainer);
                        // An enclosing inline-block takes the baseline of this line, not of the text inside a box on it.
                        double enclosingBaseline = segment.Run.Style.TableVerticalAlignment == "baseline" ? atomicBaseline : lineY + baseline - atomicY;
                        HtmlRenderText? lastAtomicText = null;
                        foreach (HtmlRenderVisual visual in atomic.Visuals) {
                            HtmlRenderVisual translated = visual.Translate(x, atomicY, visuals.Count);
                            if (!visual.IsOutOfFlowPaint) {
                                translated.InlineBaselineInset = enclosingBaseline - (visual.Y - visual.RelativePaintOffsetY) - visual.Height;
                            }
                            if (Math.Abs(segment.Run.PaintOffsetX) > 0.0001D || Math.Abs(segment.Run.PaintOffsetY) > 0.0001D) {
                                translated = translated.TranslateRelativePaint(segment.Run.PaintOffsetX, segment.Run.PaintOffsetY, visuals.Count);
                            }
                            // Packed table rows would build their text again without the mark.
                            if (ReferenceEquals(segment.Run, lastTextRun)) HtmlRenderVisual.UnpackRows(new[] { translated });
                            if (ReferenceEquals(segment.Run, lastTextRun)
                                && HtmlRenderLogicalText.FindLastText(new[] { translated }) is { } text
                                && !(text.LogicalTextOrder < lastAtomicText?.LogicalTextOrder)) lastAtomicText = text;
                            AddInlineOwnedVisual(visuals, ownedVisuals, ApplyInlineElementSemantics(translated, segment.Run), segment.Run.OwnerElement, formattingContainer);
                        }
                        lastAtomicText?.SetEndsAtLineSpace(true);
                        if (segment.Run.SemanticNodeId.HasValue
                            && !string.IsNullOrWhiteSpace(segment.Run.BookmarkAnchorText)
                            && !ContainsBookmarkAnchor(atomic.Visuals, segment.Run.SemanticNodeId.Value)) {
                            AddInlineOwnedVisual(
                                visuals,
                                ownedVisuals,
                                new HtmlRenderBookmarkAnchor(
                                    segment.Run.SemanticNodeId.Value,
                                    segment.Run.BookmarkAnchorText!,
                                    x,
                                    atomicY,
                                    Math.Max(0.01D, segment.Width),
                                    Math.Max(0.01D, atomic.Height),
                                    visuals.Count,
                                    segment.Run.Source).TranslateRelativePaint(segment.Run.PaintOffsetX, segment.Run.PaintOffsetY, visuals.Count),
                                segment.Run.OwnerElement,
                                formattingContainer);
                        }
                        if (segment.Run.LinkUri != null && !AtomicRunOwnsAnchorFragment(segment.Run, atomic)) {
                            OfficeShape linkArea = OfficeShape.Rectangle(Math.Max(0.01D, segment.Width), Math.Max(0.01D, atomic.Height));
                            linkArea.FillColor = null;
                            linkArea.StrokeWidth = 0D;
                            HtmlRenderVisual linkVisual = new HtmlRenderShape(linkArea, x, atomicY, visuals.Count, segment.Run.LinkUri, segment.Run.Source);
                            if (Math.Abs(segment.Run.PaintOffsetX) > 0.0001D || Math.Abs(segment.Run.PaintOffsetY) > 0.0001D) {
                                linkVisual = linkVisual.TranslateRelativePaint(segment.Run.PaintOffsetX, segment.Run.PaintOffsetY, visuals.Count);
                            }
                            AddInlineOwnedVisual(visuals, ownedVisuals, ApplyInlineElementSemantics(linkVisual, segment.Run), segment.Run.OwnerElement, formattingContainer);
                        }
                    }
                } else if (segment.Text.Length == 0 && !segment.Run.IsFlowMarker) {
                    // A forced break can be the only content of an inline
                    // fragment. Retain its authored edges and owner paint while
                    // boundary/control markers remain geometry-free.
                    RecordInlineOwnerGeometry(segment.Run, formattingContainer, x, lineY, 0D, lineHeight, inlineBounds);
                    RecordInlineAnchorGeometry(segment.Run, formattingContainer, x, lineY, 0D, lineHeight, anchorBounds);
                    EnsureInlineStackingOwner(segment.Run.OwnerElement, formattingContainer, ownedVisuals);
                    PaintEmptyGeneratedBox();
                } else if (segment.Text.Length > 0) {
                    double segmentBaseline = aligned != null ? ResolveAlignedTextBaseline(aligned, segment) : baseline;
                    double textLineHeight = current.SharesAtomicBaseline || alignTextBaseline || emptyAtomicBaseline ? segment.Run.Style.LineHeight : lineHeight;
                    double paintLineHeight = textLineHeight;
                    if (current.SharesAtomicBaseline || alignTextBaseline || emptyAtomicBaseline) {
                        // A smaller run shares the line baseline without extending
                        // its inherited leading below the containing line box.
                        double baselineOffset = Math.Max(0D, segmentBaseline - segment.Run.Style.Font.Size);
                        paintLineHeight = Math.Min(textLineHeight, Math.Max(0.01D, lineHeight - baselineOffset));
                        if (!textLineMetrics) textLineHeight = paintLineHeight;
                    }
                    ResolveInlineTextVerticalPlacement(segment, current.SharesAtomicBaseline || alignTextBaseline || emptyAtomicBaseline, lineY,
                        paintLineHeight, segmentBaseline, textLineMetrics, out double textY, out double paintHeight,
                        out double paintTopOverflow);
                    // A legal zero CSS line height still paints glyphs. Retain that
                    // metric while giving their fragmentation carrier the same
                    // positive minimum used by the containing line box.
                    double textLayoutHeight = textLineMetrics ? Math.Max(0.01D, lineHeight) : textLineHeight == 0D ? 0.01D : textLineHeight;
                    RecordInlineOwnerGeometry(segment.Run, formattingContainer, x,
                        textY - paintTopOverflow, Math.Max(0.01D, segment.Width + segment.JustificationAdvance),
                        paintHeight + paintTopOverflow, inlineBounds);
                    double anchorY = lineY;
                    double anchorHeight = lineHeight;
                    if (segment.Run.LinkUri != null && !string.IsNullOrWhiteSpace(segment.Text)) {
                        if (!current.HasReplacedImage) {
                            ResolveInlineAnchorTextVerticalBounds(segment, lineY, lineHeight, textY,
                                out anchorY, out anchorHeight);
                        }
                        RecordInlineAnchorGeometry(segment.Run, formattingContainer, x, anchorY,
                            segment.Width + segment.JustificationAdvance, anchorHeight, anchorBounds);
                    }
                    if (!segment.Run.Style.PaintVisible) {
                        // Hidden content still supplies the geometry of visible inline ancestors.
                        EnsureInlineStackingOwner(segment.Run.OwnerElement, formattingContainer, ownedVisuals);
                        cursor += rightToLeftLine ? -segment.Advance : segment.Advance;
                        continue;
                    }
                    AddGeneratedInlineBoxPaint(current, segment.Run, textY + segment.Run.Style.Font.Size + segment.Run.Style.BaselineOffset, visuals, ownedVisuals, formattingContainer);
                    double frameTolerance = Math.Max(1D, segment.Run.Style.Font.Size * 0.35D);
                    IReadOnlyList<InlinePaintSegment> paintSegments = ApplyJustificationToPaint(segment,
                        ResolveInlinePaintSegments(segment, x));
                    var textVisuals = new List<HtmlRenderVisual>(paintSegments.Count);
                    for (int fragmentIndex = 0; fragmentIndex < paintSegments.Count; fragmentIndex++) {
                        InlinePaintSegment paintSegment = paintSegments[fragmentIndex];
                        // Retained glyph paths cannot delegate decoration to SVG <text>.
                        // Keep CSS decoration paint in the existing shared HTML owner.
                        bool vectorDecoration = segment.Run.Style.DecorationGeometry != null || paintSegment.PreparedShaping != null;
                        double frameWidth = Math.Min(Math.Max(0.01D, lineRight - paintSegment.X), paintSegment.Width + frameTolerance);
                        AddTextMetricVisual(textVisuals, new HtmlRenderText(
                            paintSegment.Text,
                            paintSegment.X,
                            textY,
                            Math.Max(0.01D, frameWidth),
                            Math.Max(0.01D, paintHeight),
                            vectorDecoration
                                ? new OfficeFontInfo(segment.Run.Style.Font.FamilyName, segment.Run.Style.Font.Size,
                                    segment.Run.Style.FontDescriptor, segment.Run.Style.Font.Style & ~(OfficeFontStyle.Underline | OfficeFontStyle.Strikethrough))
                                : segment.Run.Style.Font,
                            segment.Run.Style.TextFillColor,
                            OfficeAlignment.Left,
                            textLineHeight,
                            textVisuals.Count,
                            segment.Run.LinkUri,
                            segment.Run.Source,
                            segment.Run.SemanticRole,
                            layoutY: lineY,
                            semanticNodeId: segment.Run.SemanticNodeId,
                            textAdvanceWidth: paintSegment.Advance,
                            bidiVisualOrderResolved: paintSegment.PreparedShaping == null && (segment.BidiResolved || paintSegment.BidiResolved),
                            semanticFragmentOrder: segment.Run.SemanticFragmentOrder,
                            logicalTextOrder: segment.Run.LogicalTextOrder,
                            underlineStyle: vectorDecoration ? OfficeTextDecorationStyle.None : segment.Run.Style.UnderlineStyle,
                            strikethroughStyle: vectorDecoration ? OfficeTextDecorationStyle.None : segment.Run.Style.StrikethroughStyle,
                            baseline: segment.Run.Style.Baseline,
                            baselineLevel: segment.Run.Style.BaselineLevel,
                            baselineScale: segment.Run.Style.BaselineScale,
                            baselineOffset: segment.Run.Style.BaselineOffset,
                            textPaintWidth: paintSegment.Width,
                            decorationColor: segment.Run.Style.DecorationColor,
                            featureSettings: segment.Run.Style.TextFeatureSettings,
                            fontPalette: segment.Run.Style.FontPalette,
                            layoutHeight: textLayoutHeight,
                            fontDescriptor: segment.Run.Style.FontDescriptor,
                            paintTopOverflow: paintTopOverflow,
                            linkBounds: segment.Run.LinkUri == null ? null : new HtmlRenderRectangle(
                                paintSegment.X, anchorY, Math.Max(0.01D, Math.Max(paintSegment.Width, paintSegment.Advance)), anchorHeight),
                            ordinaryLineCarrier: ordinaryLineCarrier && segment.Run.Style.LineHeight >= segment.Run.Style.Font.Size
                                && segment.Run.Style.Baseline == OfficeTextBaseline.Normal
                                && segment.Run.Style.BaselineScale == 1D && segment.Run.Style.BaselineOffset == 0D)
                            { SemanticSourceOrder = segment.Run.SemanticSourceOrder }
                            .SetOutline(segment.Run.Style.TextOutline)
                            .SetUnsynthesizedStyles(segment.Run.Style.UnsynthesizedStyles)
                            .SetEndsAtLineSpace(ReferenceEquals(segment, lastTextSegment) && fragmentIndex == paintSegments.Count - 1)
                            .WithPreparedShaping(paintSegment.PreparedShaping));
                    }
                    HtmlRenderVisual textVisual = paintSegments.Count > 1 || segment.BidiResolved ||
                        !string.Equals(segment.Text, segment.LogicalText, StringComparison.Ordinal) ||
                        OfficeTextElements.ContainsRightToLeft(segment.Text) || OfficeTextElements.ContainsBidiControl(segment.Text)
                        ? new HtmlRenderLogicalTextGroup(
                            OfficeTextElements.ContainsBidiControl(segment.LogicalText)
                                ? string.Concat(OfficeBidiTextResolver.ResolveRuns(segment.LogicalText).Select(static run => run.Text))
                                : segment.LogicalText,
                            x,
                            textY,
                            Math.Max(0.01D, segment.Width),
                            Math.Max(0.01D, paintHeight),
                            textVisuals,
                            visuals.Count,
                            segment.Run.Source,
                            layoutY: lineY,
                            layoutHeight: textLayoutHeight) {
                            SemanticSourceOrder = segment.Run.SemanticSourceOrder,
                            // One-for-one replacements, such as synthesized small caps, extract where they are painted.
                            ExtractsAtPaintBounds = paintSegments.Count == 1 && !segment.BidiResolved
                                && segment.Text.Length == segment.LogicalText.Length
                                && !OfficeTextElements.ContainsRightToLeft(segment.Text)
                                && !OfficeTextElements.ContainsBidiControl(segment.Text)
                        }
                        : textVisuals[0];
                    AddInlineTextDecorations(lineDecorations, visuals, ownedVisuals, segment.Run, formattingContainer, textVisuals, aboveText: false);
                    AddTextShadowVisuals(
                        visuals,
                        ownedVisuals,
                        segment.Run,
                        formattingContainer,
                        textVisuals);
                    AddInlineOwnedVisual(
                        visuals,
                        ownedVisuals,
                        ApplyInlineElementSemantics(textVisual.TranslateRelativePaint(segment.Run.PaintOffsetX, segment.Run.PaintOffsetY, visuals.Count), segment.Run),
                        segment.Run.OwnerElement,
                        formattingContainer);
                    AddInlineTextDecorations(lineDecorations, visuals, ownedVisuals, segment.Run, formattingContainer, textVisuals, aboveText: true);
                    AddTextEmphasis(visuals, ownedVisuals, segment.Run, formattingContainer, textVisuals, paragraphStyle.WritingMode);
                }
                cursor += rightToLeftLine ? -segment.Advance : segment.Advance;
            }

            PlaceInlineTextDecorations(lineDecorations);
            RecordInlineFontDecorationGeometry(current, paragraphStyle, formattingContainer,
                lineStart, lineY, lineHeight, baseline, emptyAtomicBaseline, visualSegments, inlineBounds);

            bool retainedMeasurementScopes = mergedLines[lineIndex].Count > 1
                && mergedLines[lineIndex].Any(HasProviderMeasurementContext);
            if ((lineBidiResolved || retainedMeasurementScopes) && visuals.Count > lineVisualStart
                && CanOwnRootInlineLineLogicalText(mergedLines[lineIndex], formattingContainer)) {
                List<HtmlRenderVisual> lineVisuals = visuals.GetRange(lineVisualStart, visuals.Count - lineVisualStart);
                visuals.RemoveRange(lineVisualStart, visuals.Count - lineVisualStart);
                visuals.Add(new HtmlRenderLogicalTextGroup(
                    ResolveRootInlineLineLogicalText(mergedLines[lineIndex], formattingContainer),
                    lineStart,
                    lineY,
                    Math.Max(0.01D, lineExtent),
                    Math.Max(0.01D, lineHeight),
                    lineVisuals,
                    lineVisualStart,
                    paintLineSegments.FirstOrDefault()?.Run.Source) {
                    SemanticSourceOrder = paintLineSegments.Select(segment => segment.Run.SemanticSourceOrder).Min()
                });
            }

            flowY = Math.Max(flowY, Math.Max(lineY + lineHeight, lines[lineIndex].ClearedBottom));
            IReadOnlyList<InlineSegment> mergedLine = mergedLines[lineIndex];
            for (int index = 0; index < mergedLine.Count; index++)
                logicalCharacters = Math.Max(logicalCharacters, mergedLine[index].LogicalEndProgress);
            if (lineHeight > 0D) {
                double breakOffset = lineY + lineHeight;
                AddDistinctOffset(breakOffsets, breakOffset);
                breakProgress.Add(new HtmlInlineBreakProgress(breakOffset, logicalCharacters, formattingContainer));
            }
        }

        // Lines can be measured again after paint; the added space is not part of their content width.
        foreach (InlineLine line in lines) ClearInlineLineJustification(line);
        double height = Math.Max(flowY, minimumHeight);
        if (height > 0D) AddDistinctOffset(breakOffsets, height);
        double[] lineBreakOffsets = breakOffsets.ToArray();
        if (floatPlacements != null && floatPlacements.Count > 0) {
            // A line may end while a floated box still occupies the next line band.
            // That line end is not a safe page break for the float's paint.
            RemoveBreaksAcrossFloats(floatPlacements, breakOffsets, breakProgress);
        }
        if (lineBreakGroups?.Count > 0 && flowY > 0D) {
            // Explicit float groups must not suppress the surrounding paragraph's
            // own widow/orphan group when the flow block is constructed.
            double lastLineEnd = flowY - 0.0001D;
            var interiorOffsets = new List<double>(lineBreakOffsets.Length);
            foreach (double offset in lineBreakOffsets) if (offset < lastLineEnd) interiorOffsets.Add(offset);
            lineBreakGroups.Add(new HtmlRenderLineBreakGroup(
                interiorOffsets,
                paragraphStyle.Orphans, paragraphStyle.Widows, hasImplicitFinalLine: true, end: flowY));
        }
        AppendInlineAnchorFragments(visuals, ownedVisuals, anchorBounds,
            formattingContainer, isInlineContinuation);
        paintCapture?.Capture(visuals, ownedVisuals, inlineBounds, HasOnlyOrdinaryFontBoxes(lines, paragraphStyle));
        IReadOnlyList<HtmlRenderVisual> painted = paintCapture == null
            ? ComposeInlinePositionedVisuals(visuals, ownedVisuals, inlineBounds, formattingContainer, isInlineContinuation)
            : visuals.Concat(ownedVisuals.Values.SelectMany(items => items)).ToArray();
        // Interrupted inline chunks have their own float context. Their parent
        // cannot recover its row boundaries from the shared block context.
        IEnumerable<double> pageBreakOffsets = localFloatPageHeight > 0D && hasFloats
            ? CollectSafeFloatBreaks(breakOffsets, floatPlacements!, CollectAtomicParallelVisualRanges(painted), localFloatPageHeight)
            : breakOffsets;
        IReadOnlyList<HtmlRenderBreakRange> safeBreakRanges = hasFloats
            ? CollectSafeFloatBreakRanges(Array.Empty<HtmlRenderBreakRange>(), floatPlacements!,
                CollectAtomicParallelVisualRanges(painted), localFloatPageHeight)
            : Array.Empty<HtmlRenderBreakRange>();
        safeBreakRanges = ConstrainParallelPaintBreakRanges(safeBreakRanges, painted);
        // A capture keeps the lists that the maps hold, so only an uncaptured pass returns its maps.
        if (paintCapture == null) ReturnInlineLineMaps(maps);
        bool hasInFlowLineBoxes = false;
        for (int index = 0; index < lines.Count && !hasInFlowLineBoxes; index++)
            hasInFlowLineBoxes = lines[index].HasFlowContent || lines[index].HasForcedBreak;
        return new HtmlInlineLayout(
            painted,
            height,
            pageBreakOffsets,
            runningStringAssignments.Count < 2 ? runningStringAssignments
                : runningStringAssignments.OrderBy(static assignment => assignment.OrderOffset),
            breakProgress,
            supportsContinuationReflow,
            flowY,
            lineBreakOffsets,
            floatPlacements == null ? flowExclusions
                : floatPlacements.Select(static placement => new HtmlFloatExclusion(
                    placement.X, placement.Y, placement.Width, placement.Height, placement.Run.FloatSide, placement.Run.FloatGaps,
                    placement.Run.FloatingBlock?.OwnerElement))
                    .Concat(flowExclusions ?? Array.Empty<HtmlFloatExclusion>()),
            forcedBreaks: forcedBreaks,
            lineBreakGroups: lineBreakGroups,
            continuationGroups: continuationGroups,
            trailingGroups: trailingGroups,
            pagedPaintExtent: hasFloats ? floatPlacements!.Max(placement => placement.Bottom) : height,
            hasInFlowLineBoxes: hasInFlowLineBoxes,
            safeBreakRanges: safeBreakRanges);
    }

    // The captures live here so a paragraph without floats allocates no closure.
    private void RemoveBreaksAcrossFloats(IReadOnlyList<InlineFloatPlacement> placements, List<double> breakOffsets,
        List<HtmlInlineBreakProgress> breakProgress) {
        const double breakTolerance = 0.0001D;
        HtmlFloatReach reach = CollectFloatReach(placements);
        Action<long> charge = count => ChargeLayoutOperations(count, "inline float break offsets");
        bool CrossesFloat(double offset) {
            // Floats come in the order of their tops.
            int low = 0;
            int high = placements.Count;
            while (low < high) {
                int middle = low + ((high - low) >> 1);
                if (offset > placements[middle].Y + breakTolerance) low = middle + 1;
                else high = middle;
            }
            foreach (int index in reach.Below(offset, low, charge)) {
                if (offset < placements[index].Bottom - breakTolerance) return true;
            }
            return false;
        }
        breakOffsets.RemoveAll(CrossesFloat);
        breakProgress.RemoveAll(progress => CrossesFloat(progress.Offset));
    }

    private static void AddDistinctOffset(List<double> ascending, double offset) {
        int index = ascending.Count == 0 || ascending[ascending.Count - 1] < offset ? ~ascending.Count : ascending.BinarySearch(offset);
        if (index < 0) ascending.Insert(~index, offset);
    }

    private bool HasOnlyOrdinaryFontBoxes(IReadOnlyList<InlineLine> lines, HtmlRenderBoxStyle paragraphStyle) {
        foreach (InlineLine line in lines) {
            if ((line.HasFlowContent || line.HasForcedBreak) && !CanUseOrdinaryInlineFontBoxes(line, paragraphStyle)) return false;
        }
        return true;
    }

    // Every paragraph and table cell paints through these maps, and most leave them empty. One spare set
    // is kept; an inline layout nested inside a positioned box creates its own.
    private InlineLineMaps? _spareInlineLineMaps;

    private InlineLineMaps RentInlineLineMaps() {
        InlineLineMaps maps = _spareInlineLineMaps ?? new InlineLineMaps();
        _spareInlineLineMaps = null;
        return maps;
    }

    private void ReturnInlineLineMaps(InlineLineMaps maps) {
        maps.OwnedVisuals.Clear();
        maps.InlineBounds.Clear();
        maps.AnchorBounds.Clear();
        _spareInlineLineMaps = maps;
    }

    private sealed class InlineLineMaps {
        internal Dictionary<IElement, List<HtmlRenderVisual>> OwnedVisuals { get; } = new();
        internal Dictionary<IElement, InlineContainingBounds> InlineBounds { get; } = new();
        internal Dictionary<IElement, InlineAnchorBounds> AnchorBounds { get; } = new();
    }

}
