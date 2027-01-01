using AngleSharp.Dom;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    internal static bool IsVerticalWritingMode(string writingMode) =>
        writingMode == "vertical-rl" || writingMode == "vertical-lr"
        || writingMode == "sideways-rl" || writingMode == "sideways-lr";

    private double ResolveVerticalInlineExtent(
        HtmlRenderBoxStyle style,
        HtmlRenderBoxStyle parentStyle) {
        double extent;
        if (style.ExplicitHeight.HasValue) {
            double height = style.ExplicitHeight.Value;
            extent = style.BorderBox ? height - style.VerticalInsets : height;
        } else {
            // A table cell's authored height is a row minimum. It must not
            // truncate an auto-height orthogonal child while measuring the row;
            // keep the cell's height available for percentage-sized descendants.
            double? containingHeight = parentStyle.Display == "table-cell"
                ? null
                : ResolveContainingBlockHeight(parentStyle);
            double surfaceHeight = containingHeight ?? (_options.Mode == HtmlRenderMode.Paged
                ? _activePageGeometry.ContentHeight
                : CssViewportHeight - _options.Margins.Top - _options.Margins.Bottom);
            extent = surfaceHeight - style.VerticalInsets;
        }
        if (style.MaxHeight.HasValue) {
            extent = Math.Min(extent, style.MaxHeight.Value - (style.BorderBox ? style.VerticalInsets : 0D));
        }
        if (style.MinHeight.HasValue) {
            extent = Math.Max(extent, style.MinHeight.Value - (style.BorderBox ? style.VerticalInsets : 0D));
        }
        return Math.Max(1D, extent);
    }

    private void ArrangeVerticalBlockChildren(
        IReadOnlyList<HtmlRenderFlowBlock> children,
        HtmlRenderBoxStyle style,
        double contentWidth,
        double lineLength,
        double[] positions,
        ICollection<FlowPaintLayer> paintLayers,
        ICollection<double> breakOffsets,
        ICollection<HtmlRenderForcedBreak> forcedBreaks,
        ICollection<HtmlRenderLineBreakGroup> lineBreakGroups,
        ICollection<HtmlRenderContinuationGroup> continuationGroups,
        ICollection<HtmlRenderTrailingGroup> trailingGroups,
        ICollection<HtmlCssRunningStringAssignment> runningStringAssignments,
        ICollection<HtmlInlineBreakProgress> continuationBreakProgress,
        out double contentHeight) {
        double origin = StartsVerticalBlocksAtRight(style.WritingMode) ? contentWidth : 0D;
        contentHeight = 0D;
        string? childPageName = children.Count > 0 ? children[0].PageName : null;
        for (int childIndex = 0; childIndex < children.Count; childIndex++) {
            HtmlRenderFlowBlock child = children[childIndex];
            double childX = origin + positions[childIndex];
            double childY = VerticalBlockTop(child, style, lineLength);

            if (childIndex > 0 && !string.Equals(childPageName, child.PageName, StringComparison.Ordinal)) {
                forcedBreaks.Add(new HtmlRenderForcedBreak(0D, HtmlPageBreakTarget.Page, child.PageName, changesPageName: true));
            }
            childPageName = child.PageName;
            if (child.BreakBefore != HtmlPageBreakTarget.None) forcedBreaks.Add(new HtmlRenderForcedBreak(0D, child.BreakBefore));
            foreach (HtmlRenderForcedBreak forcedBreak in child.ForcedBreaks) forcedBreaks.Add(forcedBreak.Translate(childY));
            if (childIndex > 0 && child.OwnerElement != null) {
                continuationBreakProgress.Add(new HtmlInlineBreakProgress(childY, 0, child.OwnerElement));
            }

            paintLayers.Add(new FlowPaintLayer(child, childX, childY, paintLayers.Count));
            contentHeight = Math.Max(contentHeight, childY + child.Height);
            if (child.BreakAfter != HtmlPageBreakTarget.None) forcedBreaks.Add(new HtmlRenderForcedBreak(contentHeight, child.BreakAfter));
            foreach (double offset in child.BreakOffsets) breakOffsets.Add(childY + offset);
            foreach (HtmlRenderLineBreakGroup group in child.LineBreakGroups) lineBreakGroups.Add(group.Translate(childY));
            foreach (HtmlRenderContinuationGroup group in child.ContinuationGroups) continuationGroups.Add(group.Translate(childX, childY));
            foreach (HtmlRenderTrailingGroup group in child.TrailingGroups) trailingGroups.Add(group.Translate(childX, childY));
            foreach (HtmlCssRunningStringAssignment assignment in child.RunningStringAssignments) runningStringAssignments.Add(assignment.Translate(childY));
            foreach (HtmlInlineBreakProgress progress in child.InlineBreakProgress) continuationBreakProgress.Add(progress.Translate(childY));
        }
        if (contentHeight > 0D) breakOffsets.Add(contentHeight);
    }

    private VerticalBlockBounds ResolveVerticalBlockBounds(HtmlRenderFlowBlock child, double fallback) {
        if (child.OwnerElement != null && _verticalFlowWidths.TryGetValue(child.OwnerElement, out double flowWidth)) {
            return new VerticalBlockBounds(0D, flowWidth);
        }
        double left = 0D;
        double right = 0D;
        bool hasPaintBounds = false;
        foreach (HtmlRenderVisual visual in child.Visuals) {
            IncludeVerticalBlockPaintBounds(visual, ref left, ref right, ref hasPaintBounds);
        }
        if (!hasPaintBounds) {
            right = Math.Max(0.01D, Math.Min(child.Width, Math.Max(fallback, child.Height)));
        }
        if (child.OwnerElement != null
            && _layoutStyles.TryGetValue(child.OwnerElement, out HtmlRenderBoxStyle? childStyle)
            && childStyle.MarginRight > 0D) {
            right += childStyle.MarginRight;
        }
        if (right <= left + 0.0001D) right = left + 0.01D;
        return new VerticalBlockBounds(left, right);
    }

    private static void IncludeVerticalBlockPaintBounds(
        HtmlRenderVisual visual,
        ref double left,
        ref double right,
        ref bool hasPaintBounds) {
        IReadOnlyList<HtmlRenderVisual>? paintNeutralChildren = visual switch {
            HtmlRenderSemanticGroup semantic => semantic.Visuals,
            HtmlRenderLayoutRegion region => region.Visuals,
            HtmlRenderLogicalTextGroup logical => logical.Visuals,
            _ => null
        };
        if (paintNeutralChildren != null) {
            foreach (HtmlRenderVisual child in paintNeutralChildren) {
                IncludeVerticalBlockPaintBounds(child, ref left, ref right, ref hasPaintBounds);
            }
            return;
        }

        left = Math.Min(left, visual.X);
        right = Math.Max(right, visual.X + visual.Width);
        hasPaintBounds = true;
    }

    private readonly record struct VerticalBlockBounds(double Left, double Right);

    private HtmlInlineLayout TransformSidewaysVerticalInlineLayout(
        HtmlInlineLayout inline,
        HtmlRenderBoxStyle style,
        IElement element,
        double lineLength) => TransformSidewaysVerticalInlineLayout(
            inline, style, HtmlRenderStyleResolver.DescribeSource(element), GetSemanticSourceOrder(element), lineLength);

    private HtmlInlineLayout TransformSidewaysVerticalInlineLayout(
        HtmlInlineLayout inline,
        HtmlRenderBoxStyle style,
        string sourceDescription,
        int? semanticSourceOrder,
        double lineLength) {
        if (inline.Visuals.Count == 0) return inline;
        double sourceWidth = Math.Max(0.01D, lineLength);
        double sourceHeight = Math.Max(0.01D, inline.Height);
        bool upwards = style.WritingMode == "sideways-lr";
        OfficeTransform transform = upwards
            ? OfficeTransform.RotateDegrees(-90D).Then(OfficeTransform.Translate(0D, sourceWidth))
            : OfficeTransform.RotateDegrees(90D).Then(OfficeTransform.Translate(sourceHeight, 0D));
        string source = sourceDescription + ":vertical-writing";
        _verticalTextSources.Add(source);
        // Lines that advance to the right are turned one by one, because their letters face the other way.
        IReadOnlyList<double>? lineBottoms = style.WritingMode == "vertical-lr" ? inline.LineBreakOffsets : null;
        bool sidewaysOnly = style.TextOrientation == "sideways" && lineBottoms == null
            || style.WritingMode.StartsWith("sideways", StringComparison.Ordinal);
        IReadOnlyList<HtmlRenderVisual> verticalVisuals = sidewaysOnly
            ? new HtmlRenderVisual[] {
                new HtmlRenderEffectGroup(
                    0D,
                    0D,
                    sourceHeight,
                    sourceWidth,
                    transform,
                    1D,
                    inline.Visuals,
                    0,
                    source)
            }
            : TransformVerticalVisuals(
                inline.Visuals,
                transform,
                style.TextOrientation,
                lineBottoms,
                sourceHeight,
                sourceWidth,
                source);
        string logicalText = ResolveLogicalText(inline.Visuals, string.Empty);
        HtmlRenderVisual verticalVisual = logicalText.Length == 0 || HtmlRenderLogicalText.ContainsFormula(inline.Visuals)
            ? new HtmlRenderEffectGroup(
                0D,
                0D,
                sourceHeight,
                sourceWidth,
                OfficeTransform.Identity,
                1D,
                verticalVisuals,
                0,
                source)
            : new HtmlRenderLogicalTextGroup(
                logicalText,
                0D,
                0D,
                sourceHeight,
                sourceWidth,
                verticalVisuals,
                0,
                source) { SemanticSourceOrder = semanticSourceOrder };
        return new HtmlInlineLayout(
            new[] { verticalVisual },
            sourceWidth,
            runningStringAssignments: inline.RunningStringAssignments);
    }

    private IReadOnlyList<HtmlRenderVisual> TransformVerticalVisuals(
        IReadOnlyList<HtmlRenderVisual> visuals,
        OfficeTransform axisTransform,
        string textOrientation,
        IReadOnlyList<double>? lineBottoms,
        double destinationWidth,
        double destinationHeight,
        string source) {
        var result = new List<HtmlRenderVisual>();
        bool preserveFormulaContainers = HtmlRenderLogicalText.ContainsFormula(visuals);
        for (int index = 0; index < visuals.Count; index++) {
            HtmlRenderVisual visual = visuals[index];
            OfficeTransform lineTransform = ResolveVerticalLineTransform(visual, axisTransform, lineBottoms);
            // Sideways text turns as a whole, so it keeps the ligatures and glyphs of its shaped runs.
            if (visual is HtmlRenderText text && textOrientation != "sideways") {
                if (preserveFormulaContainers) {
                    // Keep per-run logical text around transformed glyphs so a line-wide
                    // replacement does not suppress the formula's own semantic container.
                    var glyphs = new List<HtmlRenderVisual>();
                    AppendVerticalText(glyphs, text, lineTransform, textOrientation, source);
                    result.Add(new HtmlRenderLogicalTextGroup(text.Text, 0D, 0D,
                        destinationWidth, destinationHeight, glyphs, result.Count, text.Source) { SemanticSourceOrder = text.SemanticSourceOrder });
                } else {
                    AppendVerticalText(result, text, lineTransform, textOrientation, source);
                }
                continue;
            }
            if (visual is HtmlRenderSemanticGroup semantic) {
                IReadOnlyList<HtmlRenderVisual> children = TransformVerticalVisuals(
                    semantic.Visuals,
                    axisTransform,
                    textOrientation,
                    lineBottoms,
                    destinationWidth,
                    destinationHeight,
                    source);
                result.Add(new HtmlRenderSemanticGroup(
                    semantic.Role,
                    0D,
                    0D,
                    destinationWidth,
                    destinationHeight,
                    children,
                    result.Count,
                    semantic.Source,
                    semantic.ColumnSpan,
                    semantic.RowSpan,
                    semantic.HeaderScope,
                    structureElementKey: semantic.StructureElementKey, altText: semantic.AltText, mathMlSource: semantic.MathMlSource, logicalOrder: semantic.LogicalOrder, listStyleType: semantic.ListStyleType,
                    tableRowGroup: semantic.TableRowGroup));
                continue;
            }
            if (visual is HtmlRenderLogicalTextGroup logical) {
                IReadOnlyList<HtmlRenderVisual> children = TransformVerticalVisuals(
                    logical.Visuals,
                    axisTransform,
                    textOrientation,
                    lineBottoms,
                    destinationWidth,
                    destinationHeight,
                    source);
                result.Add(new HtmlRenderLogicalTextGroup(
                    logical.Text,
                    0D,
                    0D,
                    destinationWidth,
                    destinationHeight,
                    children,
                    result.Count,
                    logical.Source) { SemanticSourceOrder = logical.SemanticSourceOrder });
                continue;
            }

            HtmlRenderVisual turned = visual;
            if (lineBottoms != null && ReverseVerticalLines(visual, lineBottoms, out double shift) is { } reversed) {
                turned = reversed;
                lineTransform = OfficeTransform.RotateDegrees(90D).Then(OfficeTransform.Translate(shift, 0D));
            }
            result.Add(new HtmlRenderEffectGroup(
                0D,
                0D,
                destinationWidth,
                destinationHeight,
                lineTransform,
                1D,
                new[] { turned },
                result.Count,
                source));
        }
        return result;
    }

    private void AppendVerticalText(
        List<HtmlRenderVisual> destination,
        HtmlRenderText visual,
        OfficeTransform axisTransform,
        string textOrientation,
        string source) {
        IReadOnlyList<string> elements = OfficeTextElements.Split(visual.Text);
        if (elements.Count == 0) return;

        var measured = new double[elements.Count];
        var advances = new double[elements.Count];
        double measuredTotal = 0D;
        for (int index = 0; index < elements.Count; index++) {
            measured[index] = Math.Max(0.01D, MeasureText(elements[index], visual.Font, visual.FontDescriptor));
            advances[index] = textOrientation == "upright" ? MeasureUprightAdvance(elements[index], visual.Font, visual.FontDescriptor) : measured[index];
            measuredTotal += advances[index];
        }

        double totalAdvance = Math.Abs(visual.TextAdvanceWidth ?? visual.Width);
        double scale = measuredTotal > 0D ? totalAdvance / measuredTotal : 1D;
        double cursor = visual.X;
        for (int index = 0; index < elements.Count; index++) {
            string textElement = elements[index];
            double glyphWidth = measured[index];
            double advance = advances[index] * scale;
            OfficePoint center = axisTransform.TransformPoint(new OfficePoint(
                cursor + advance / 2D,
                visual.Y + visual.Height / 2D));
            cursor += advance;

            bool upright = textOrientation == "upright"
                || textOrientation != "sideways" && OfficeTextElements.IsVerticalMixedOrientationUpright(textElement);
            double x = center.X - glyphWidth / 2D;
            double y = center.Y - visual.Height / 2D;
            var glyph = new HtmlRenderText(
                textElement,
                x,
                y,
                glyphWidth,
                visual.Height,
                visual.Font,
                visual.Color,
                visual.Alignment,
                visual.LineHeight,
                0,
                visual.LinkUri,
                visual.Source,
                visual.SemanticRole,
                layoutY: y,
                visual.SemanticNodeId,
                glyphWidth,
                visual.BidiVisualOrderResolved,
                visual.SemanticFragmentOrder,
                visual.LogicalTextOrder,
                visual.UnderlineStyle,
                visual.StrikethroughStyle,
                visual.Baseline,
                visual.BaselineLevel,
                visual.BaselineScale,
                visual.BaselineOffset,
                glyphWidth,
                visual.DecorationColor,
                visual.FeatureSettings,
                visual.FontPalette,
                fontDescriptor: visual.FontDescriptor, estimatedFontMetrics: visual.EstimatedFontMetrics)
                { SemanticSourceOrder = visual.SemanticSourceOrder }.SetOutline(visual.Outline).SetUnsynthesizedStyles(visual.UnsynthesizedStyles);
            if (upright) {
                destination.Add(glyph.Translate(0D, 0D, destination.Count));
                continue;
            }

            destination.Add(new HtmlRenderEffectGroup(
                center.X - visual.Height / 2D,
                center.Y - glyphWidth / 2D,
                visual.Height,
                glyphWidth,
                OfficeTransform.RotateDegrees(90D, center.X, center.Y),
                1D,
                new[] { glyph },
                destination.Count,
                source));
        }
    }

    /// <summary>
    /// Reverses the lines inside a group, such as a translucent span, so that they advance to the right after the group
    /// is turned as a whole around the middle of its lines. Returns null when the group stands in one line.
    /// </summary>
    private HtmlRenderVisual? ReverseVerticalLines(HtmlRenderVisual visual, IReadOnlyList<double> lineBottoms, out double shift) {
        shift = 0D;
        if (GetGroupChildren(visual) is not { } children
            || visual is HtmlRenderEffectGroup effect && !effect.Transform.Equals(OfficeTransform.Identity)) return null;
        int first = FindVerticalLine(visual.Y + 0.01D, lineBottoms);
        int last = Math.Min(FindVerticalLine(visual.Y + visual.Height - 0.01D, lineBottoms), lineBottoms.Count - 1);
        if (first >= last) return null;
        shift = (first == 0 ? 0D : lineBottoms[first - 1]) + lineBottoms[last];
        CheckCancellation();
        ChargeLayoutOperations(children.Count, "vertical lines of an inline group");
        var moved = new List<HtmlRenderVisual>(children.Count);
        foreach (HtmlRenderVisual child in children) {
            HtmlRenderVisual inner = ReverseVerticalLines(child, lineBottoms, out double innerShift) ?? child;
            if (ReferenceEquals(inner, child)) innerShift = ResolveVerticalLineShift(child, lineBottoms);
            moved.Add(inner.Translate(0D, shift - innerShift, child.PaintOrder));
        }
        return CloneGroupWithChildren(visual, moved);
    }

    /// <summary>Turns the line of a visual where it stands when lines advance to the right.</summary>
    private static OfficeTransform ResolveVerticalLineTransform(HtmlRenderVisual visual, OfficeTransform axisTransform, IReadOnlyList<double>? lineBottoms) {
        if (lineBottoms == null) return axisTransform;
        return OfficeTransform.RotateDegrees(90D).Then(OfficeTransform.Translate(ResolveVerticalLineShift(visual, lineBottoms), 0D));
    }

    private static double ResolveVerticalLineShift(HtmlRenderVisual visual, IReadOnlyList<double> lineBottoms) {
        if (visual is not HtmlRenderEffectGroup effect) return ResolveVerticalLineShift(visual.Y, visual.Height, lineBottoms);
        // An upright box is turned inside its line, so its own height is not the height it takes there.
        var bounds = effect.Transform.TransformRectangleBounds(effect.X, effect.Y, Math.Max(0.01D, effect.Width), Math.Max(0.01D, effect.Height));
        return ResolveVerticalLineShift(bounds.Top, bounds.Bottom - bounds.Top, lineBottoms);
    }

    /// <summary>The edges of the line around a box added up, which turns the box around the middle of that line.</summary>
    private static double ResolveVerticalLineShift(double y, double height, IReadOnlyList<double> lineBottoms) {
        int line = FindVerticalLine(y + height / 2D, lineBottoms);
        return line == lineBottoms.Count ? 2D * y + height : (line == 0 ? 0D : lineBottoms[line - 1]) + lineBottoms[line];
    }

    /// <summary>Finds the first line that ends at or after a position, or the number of lines when none does.</summary>
    private static int FindVerticalLine(double position, IReadOnlyList<double> lineBottoms) {
        int low = 0, high = lineBottoms.Count;
        while (low < high) {
            int middle = low + (high - low) / 2;
            if (lineBottoms[middle] < position) low = middle + 1;
            else high = middle;
        }
        return low;
    }

    private static double MaximumVerticalSourceRight(IEnumerable<HtmlRenderVisual> visuals) {
        double maximum = 0.01D;
        foreach (HtmlRenderVisual visual in visuals) {
            maximum = Math.Max(maximum, visual.X + visual.Width);
            IReadOnlyList<HtmlRenderVisual>? children = visual switch {
                HtmlRenderEffectGroup effect => effect.Visuals,
                HtmlRenderSemanticGroup semantic => semantic.Visuals,
                HtmlRenderLayoutRegion region => region.Visuals,
                HtmlRenderLogicalTextGroup logical => logical.Visuals,
                HtmlRenderClipGroup clip => clip.Visuals,
                HtmlRenderPathClipGroup pathClip => pathClip.Visuals,
                HtmlRenderFormField field => field.Visuals,
                _ => null
            };
            if (children != null) maximum = Math.Max(maximum, MaximumVerticalSourceRight(children));
        }
        return maximum;
    }
}
