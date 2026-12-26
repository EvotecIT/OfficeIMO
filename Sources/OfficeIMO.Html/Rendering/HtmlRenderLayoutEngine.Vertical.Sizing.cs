using AngleSharp.Dom;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    // The width of a vertical box follows from its lines, so it is only known after its content was laid out.
    private readonly Dictionary<IElement, double> _verticalContentWidths = new();
    // The margin-box width of a block that stands beside its siblings in a vertical box.
    private readonly Dictionary<IElement, double> _verticalFlowWidths = new();
    // Each box is laid out to measure it and again to paint it; without this, nested boxes would double that work per level.
    private readonly Dictionary<VerticalMeasurement, double> _verticalMeasurements = new();
    private readonly Dictionary<(VerticalMeasurement Cell, INode? FirstNode, bool GeneratedBefore, bool GeneratedAfter), double> _verticalCellWidths = new();
    private readonly HashSet<string> _verticalTextSources = new(StringComparer.Ordinal);
    // Above zero while the length of vertical lines is measured instead of the width of their box.
    private int _verticalLineMeasurements;
    // An atomic box in a vertical line sizes itself, unlike a block that fills the length of the lines.
    private IElement? _verticalAtomicElement;

    /// <summary>A measured box with everything outside it that decides how long its lines can get.</summary>
    private readonly record struct VerticalMeasurement(IElement Element, bool Atomic, bool Lines, double Available, double? Height,
        double? MinHeight, double? MaxHeight, double Insets, double? ParentHeight, double PageWidth, double PageHeight);

    private VerticalMeasurement DescribeVerticalMeasurement(IElement element, HtmlRenderBoxStyle style, HtmlRenderBoxStyle? parentStyle,
        double available, bool atomic, bool lines) =>
        new(element, atomic, lines, available, style.ExplicitHeight, style.MinHeight, style.MaxHeight, style.VerticalInsets,
            parentStyle == null ? null : ResolveContainingBlockHeight(parentStyle), _activePageGeometry.ContentWidth, _activePageGeometry.ContentHeight);

    private static bool StartsVerticalBlocksAtRight(string writingMode) => writingMode is "vertical-rl" or "sideways-rl";

    /// <summary>Whether the box is stacked beside its siblings in a vertical box and fills the length of its lines.</summary>
    private bool IsVerticalFlowChild(IElement element, HtmlRenderBoxStyle style, HtmlRenderBoxStyle parentStyle) =>
        IsVerticalWritingMode(parentStyle.WritingMode)
        // The blocks of a vertical page are stacked down the page, so that they can continue on the next one.
        && !(element.ParentElement != null && IsDocumentRootBox(element.ParentElement))
        && !ReferenceEquals(element, _verticalAtomicElement)
        && !IsFlexOrGridDisplay(parentStyle.Display)
        && style.FloatSide == "none" && style.Position is not ("absolute" or "fixed");

    private static bool IsFlexOrGridDisplay(string display) => display is "flex" or "inline-flex" or "grid" or "inline-grid";

    /// <summary>Resolves how long the lines of a vertical box can get: its content height.</summary>
    private double ResolveVerticalLineLength(IElement element, HtmlRenderBoxStyle style, HtmlRenderBoxStyle parentStyle,
        double containingWidth, double contentWidth, bool flowChild, int depth) {
        if (flowChild && !style.ExplicitHeight.HasValue) {
            return ConstrainVerticalLineLength(containingWidth - style.MarginTop - style.MarginBottom - style.VerticalInsets, style);
        }
        double available = ResolveVerticalInlineExtent(style, parentStyle);
        if (style.ExplicitHeight.HasValue || IsDocumentRootBox(element)) return available;
        available = Math.Max(1D, available - style.MarginTop - style.MarginBottom);
        return ConstrainVerticalLineLength(FitVerticalLines(ResolveVerticalLineRuns(element, style, available, depth), available), style);
    }

    private bool IsDocumentRootBox(IElement element) =>
        ReferenceEquals(element, _document.Body) || ReferenceEquals(element, _document.DocumentElement);

    private static double ConstrainVerticalLineLength(double length, HtmlRenderBoxStyle style) {
        double insets = style.BorderBox ? style.VerticalInsets : 0D;
        if (style.MaxHeight.HasValue) length = Math.Min(length, style.MaxHeight.Value - insets);
        if (style.MinHeight.HasValue) length = Math.Max(length, style.MinHeight.Value - insets);
        return Math.Max(1D, length);
    }

    private IReadOnlyList<IntrinsicTextRun> ResolveVerticalLineRuns(IElement element, HtmlRenderBoxStyle style, double available, int depth) {
        _verticalLineMeasurements++;
        try {
            return ResolveInFlowIntrinsicTextRuns(new FlexItem(element, style, 0), available, depth, includeDescendantInsets: true);
        } finally {
            _verticalLineMeasurements--;
        }
    }

    private double MeasureVerticalLines(IReadOnlyList<IntrinsicTextRun> runs) =>
        // The small allowance keeps rounding from wrapping the longest line.
        runs.Count == 0 ? 0D : MeasureMaxContentRuns(runs, 0D) + 0.01D;

    /// <summary>Lets lines wrap at the end of the surface, but keeps room for a word that is longer than the surface.</summary>
    private double FitVerticalLines(IReadOnlyList<IntrinsicTextRun> runs, double available) {
        double lines = MeasureVerticalLines(runs);
        return lines <= available ? lines : Math.Max(available, MeasureVerticalWord(runs));
    }

    private double MeasureVerticalWord(IReadOnlyList<IntrinsicTextRun> runs) =>
        runs.Count == 0 ? 0D : MeasureMinContentRuns(runs, minimumWidth: 0D) + 0.01D;

    /// <summary>
    /// Automatic margins share the space beside the lines, which is only known after the box was laid out.
    /// Other boxes keep the margins they were laid out with.
    /// </summary>
    private void ApplyVerticalAutoMargins(IElement element, HtmlRenderBoxStyle placement, HtmlRenderBoxStyle parentStyle, double containingWidth) {
        if (!placement.MarginLeftAuto && !placement.MarginRightAuto || !IsVerticalWritingMode(placement.WritingMode)
            || placement.ExplicitWidth.HasValue || IsDocumentRootBox(element) || IsVerticalFlowChild(element, placement, parentStyle)
            || !_verticalContentWidths.TryGetValue(element, out double lines)) return;
        HtmlRenderBoxStyle resolved = ResolveNormalFlowHorizontalAutoMargins(element, ApplyVerticalContentWidth(placement, lines), containingWidth);
        placement.MarginLeft = resolved.MarginLeft;
        placement.MarginRight = resolved.MarginRight;
        placement.HorizontalAutoMarginLeftShare = resolved.HorizontalAutoMarginLeftShare;
        placement.HorizontalAutoMarginRightShare = resolved.HorizontalAutoMarginRightShare;
    }

    /// <summary>Measures how much of a vertical line a block or an atomic box of that line takes.</summary>
    private double MeasureVerticalLineContribution(IElement element, HtmlRenderBoxStyle style, HtmlRenderBoxStyle parentStyle,
        double available, int depth, bool atomic) {
        if (!atomic && IsVerticalWritingMode(style.WritingMode) && !style.ExplicitHeight.HasValue && !IsFlexOrGridDisplay(style.Display)) {
            double lines = MeasureVerticalLines(ResolveInFlowIntrinsicTextRuns(new FlexItem(element, style, 0), available, depth, includeDescendantInsets: true));
            return ConstrainVerticalLineLength(lines, style) + style.VerticalInsets + style.MarginTop + style.MarginBottom;
        }
        VerticalMeasurement key = DescribeVerticalMeasurement(element, style, parentStyle, available, atomic, lines: true);
        if (_verticalMeasurements.TryGetValue(key, out double known)) return known;
        int measurements = _verticalLineMeasurements;
        _verticalLineMeasurements = 0;
        try {
            return _verticalMeasurements[key] = LayoutVerticalAtomic(element, available, atomic ? BlockifyFlexItemStyle(style) : style, parentStyle, depth, atomic).Height;
        } finally {
            _verticalLineMeasurements = measurements;
        }
    }

    private HtmlRenderFlowBlock LayoutVerticalAtomic(IElement element, double containingWidth, HtmlRenderBoxStyle style,
        HtmlRenderBoxStyle parentStyle, int depth, bool atomic = true) {
        IElement? enclosing = _verticalAtomicElement;
        if (atomic) _verticalAtomicElement = element;
        try {
            return LayoutElement(element, containingWidth, style, parentStyle, depth);
        } finally {
            _verticalAtomicElement = enclosing;
        }
    }

    /// <summary>Measures the content width of a vertical box from its laid out lines.</summary>
    private double MeasureVerticalContentWidth(IElement element, HtmlRenderBoxStyle style, double available, int depth) {
        HtmlRenderBoxStyle parentStyle = element.ParentElement != null
            && _layoutStyles.TryGetValue(element.ParentElement, out HtmlRenderBoxStyle? known) ? known : new HtmlRenderBoxStyle();
        VerticalMeasurement key = DescribeVerticalMeasurement(element, style, parentStyle, available, atomic: true, lines: false);
        if (_verticalMeasurements.TryGetValue(key, out double measured)) return measured;
        LayoutVerticalAtomic(element, Math.Max(1D, available), BlockifyFlexItemStyle(style.Clone()), parentStyle, depth);
        return _verticalMeasurements[key] = _verticalContentWidths.TryGetValue(element, out double width) ? width : 0D;
    }

    /// <summary>Gives a vertical box with an automatic width the width of its lines.</summary>
    private static HtmlRenderBoxStyle ApplyVerticalContentWidth(HtmlRenderBoxStyle style, double contentWidth) {
        HtmlRenderBoxStyle sized = style.Clone();
        sized.ExplicitWidth = contentWidth + (style.BorderBox ? style.HorizontalInsets : 0D);
        sized.ExplicitWidthUsesPercentage = false;
        return sized;
    }

    /// <summary>
    /// Places blocks beside each other. The positions count from the edge where the first block starts,
    /// so they are negative when the blocks advance to the left.
    /// </summary>
    private double[] PlaceVerticalBlocks(IReadOnlyList<HtmlRenderFlowBlock> blocks, HtmlRenderBoxStyle style, out double width) {
        bool rightToLeft = StartsVerticalBlocksAtRight(style.WritingMode);
        var positions = new double[blocks.Count];
        double cursor = 0D;
        double precedingMargin = 0D;
        for (int index = 0; index < blocks.Count; index++) {
            HtmlRenderFlowBlock block = blocks[index];
            VerticalBlockBounds bounds = ResolveVerticalBlockBounds(block, style.LineHeight);
            double leading = 0D, trailing = 0D;
            if (block.OwnerElement != null && _verticalFlowWidths.ContainsKey(block.OwnerElement)
                && _layoutStyles.TryGetValue(block.OwnerElement, out HtmlRenderBoxStyle? blockStyle)) {
                leading = rightToLeft ? blockStyle.MarginRight : blockStyle.MarginLeft;
                trailing = rightToLeft ? blockStyle.MarginLeft : blockStyle.MarginRight;
            }
            double overlap = precedingMargin + leading
                - new HtmlCollapsedMargin(precedingMargin).Combine(new HtmlCollapsedMargin(leading)).Value;
            positions[index] = rightToLeft ? cursor + overlap - bounds.Right : cursor - overlap - bounds.Left;
            cursor = positions[index] + (rightToLeft ? bounds.Left : bounds.Right);
            precedingMargin = trailing;
        }
        width = Math.Max(0D, rightToLeft ? -cursor : cursor);
        return positions;
    }

    /// <summary>Measures the width that the lines of a vertical table cell need. It follows from the surface, not from the column.</summary>
    private double MeasureVerticalCellWidth(TableFormattingCell cell, double containingWidth, HtmlRenderBoxStyle style, int depth) {
        var key = (DescribeVerticalMeasurement(cell.Element, style, null, ResolveVerticalCellSurface(style), atomic: false, lines: false),
            cell.Nodes?.FirstOrDefault(), cell.GeneratedBefore, cell.GeneratedAfter);
        if (_verticalCellWidths.TryGetValue(key, out double known)) return known;
        return _verticalCellWidths[key] = LayoutTableCellContent(cell, containingWidth, style, depth).VerticalContentWidth ?? 0D;
    }

    private double ResolveVerticalCellSurface(HtmlRenderBoxStyle style) =>
        ResolveVerticalInlineExtent(new HtmlRenderBoxStyle(), new HtmlRenderBoxStyle()) - style.VerticalInsets;

    /// <summary>Lays out the content of a vertical table cell or caption.</summary>
    private HtmlInlineLayout LayoutVerticalTableBoxContent(IElement element, double contentWidth, HtmlRenderBoxStyle style, int depth,
        IReadOnlyList<INode>? sourceNodes, bool includeGeneratedBefore, bool includeGeneratedAfter) {
        double surface = ResolveVerticalCellSurface(style);
        IReadOnlyList<IntrinsicTextRun> runs;
        _verticalLineMeasurements++;
        try {
            runs = ResolveTableContentRuns(element, sourceNodes, includeGeneratedBefore, includeGeneratedAfter, style, surface, depth);
        } finally {
            _verticalLineMeasurements--;
        }
        // The height of a cell is a minimum for its row, but it is also where its lines wrap.
        double length = Math.Max(1D, style.ExplicitHeight is double height
            ? Math.Max(height - (style.BorderBox ? style.VerticalInsets : 0D), MeasureVerticalWord(runs))
            : FitVerticalLines(runs, surface));
        var visuals = new List<HtmlRenderVisual>();
        var assignments = new List<HtmlCssRunningStringAssignment>();
        IReadOnlyList<HtmlRenderFlowBlock> blocks;
        if (HasBlockChildren(element, length, style, depth, sourceNodes, includeGeneratedBefore, includeGeneratedAfter)) {
            blocks = sourceNodes == null
                ? BuildChildBlocks(element, length, style, depth)
                : BuildChildBlocks(element, sourceNodes, length, style, depth, includeGeneratedBefore, includeGeneratedAfter);
        } else {
            HtmlInlineLayout inline = LayoutInlineNodes((IEnumerable<INode>?)sourceNodes ?? element.ChildNodes, length, style, depth, null, element,
                includeGeneratedBefore: includeGeneratedBefore, includeGeneratedAfter: includeGeneratedAfter);
            if (inline.InterruptedFlow == null) {
                HtmlInlineLayout vertical = TransformSidewaysVerticalInlineLayout(inline, style, element, length);
                return new HtmlInlineLayout(vertical.Visuals, inline.Visuals.Count == 0 ? 0D : length,
                    runningStringAssignments: vertical.RunningStringAssignments) { VerticalContentWidth = inline.Height };
            }
            blocks = new[] { inline.InterruptedFlow };
        }
        double[] positions = PlaceVerticalBlocks(blocks, style, out double width);
        double origin = StartsVerticalBlocksAtRight(style.WritingMode) ? width : 0D;
        var layers = new List<FlowPaintLayer>();
        double extent = blocks.Count == 0 ? 0D : length;
        for (int index = 0; index < blocks.Count; index++) {
            layers.Add(new FlowPaintLayer(blocks[index], origin + positions[index], VerticalBlockTop(blocks[index], style, length), index));
            extent = Math.Max(extent, blocks[index].Height);
            assignments.AddRange(blocks[index].RunningStringAssignments);
        }
        AppendFlowPaintLayers(visuals, layers);
        return new HtmlInlineLayout(visuals, extent, runningStringAssignments: assignments) { VerticalContentWidth = width };
    }

    // The lines of sideways-lr start at the bottom.
    private static double VerticalBlockTop(HtmlRenderFlowBlock block, HtmlRenderBoxStyle style, double lineLength) =>
        style.WritingMode == "sideways-lr" ? Math.Max(0D, lineLength - block.Height) : 0D;

    /// <summary>Moves the lines of a vertical cell sideways, because vertical-align works across the lines.</summary>
    private static HtmlInlineLayout AlignVerticalCellContent(HtmlInlineLayout content, HtmlRenderBoxStyle style, double contentWidth) {
        if (content.VerticalContentWidth is not double width) return content;
        double slack = contentWidth - width;
        double before = style.TableVerticalAlignment == "middle" ? slack / 2D : style.TableVerticalAlignment == "bottom" ? slack : 0D;
        double offset = StartsVerticalBlocksAtRight(style.WritingMode) ? slack - before : before;
        if (Math.Abs(offset) <= 0.0001D) return content;
        return new HtmlInlineLayout(content.Visuals.Select((visual, index) => visual.Translate(offset, 0D, index)), content.Height,
            runningStringAssignments: content.RunningStringAssignments) { VerticalContentWidth = width };
    }

    /// <summary>Moves the lines of a vertical cell along the space that a taller row leaves.</summary>
    private static double ResolveVerticalCellLineOffset(HtmlRenderBoxStyle style, double slack) {
        bool upwards = style.WritingMode == "sideways-lr";
        return style.Alignment == OfficeAlignment.Center ? slack / 2D
            : style.Alignment == OfficeAlignment.Right ? upwards ? 0D : slack
            : upwards ? slack : 0D;
    }

    /// <summary>Turns an upright atomic box the other way, so that turning its line leaves the box upright.</summary>
    private static HtmlRenderFlowBlock OrientAtomicInVerticalLine(HtmlRenderFlowBlock block, double width, string lineWritingMode, string source) {
        if (!IsVerticalWritingMode(lineWritingMode)) return block;
        width = Math.Max(0.01D, width);
        double height = Math.Max(0.01D, block.Height);
        OfficeTransform transform = lineWritingMode == "sideways-lr"
            ? OfficeTransform.RotateDegrees(90D).Then(OfficeTransform.Translate(height, 0D))
            : OfficeTransform.RotateDegrees(-90D).Then(OfficeTransform.Translate(0D, width));
        return new HtmlRenderFlowBlock(height, width,
            new[] { new HtmlRenderEffectGroup(0D, 0D, width, height, transform, 1D, block.Visuals, 0, source) },
            HtmlPageBreakTarget.None, HtmlPageBreakTarget.None, false, source,
            runningStringAssignments: block.RunningStringAssignments);
    }

    /// <summary>The distance between two upright letters that stand below each other.</summary>
    private double MeasureUprightAdvance(string textElement, OfficeFontInfo font, OfficeFontFaceDescriptor descriptor) =>
        OfficeTextElements.IsVerticalMixedOrientationUpright(textElement) ? font.Size
            : ResolveTextFaceMetrics(string.Empty, new HtmlRenderBoxStyle { Font = font, FontDescriptor = descriptor }) is { Height: > 0D } face
                ? face.Height : font.Size * 1.15D;

    private static bool UsesUprightVerticalText(HtmlRenderBoxStyle style) =>
        style.TextOrientation == "upright" && style.WritingMode is "vertical-rl" or "vertical-lr";

    /// <summary>Reports vertical text that starts or ends beside the sheet, where nothing can show it.</summary>
    private HtmlRenderDocument ReportVerticalTextOutsidePages(HtmlRenderDocument rendered) {
        if (_verticalTextSources.Count == 0) return rendered;
        var outside = new SortedDictionary<string, (double Left, double Right)>(StringComparer.Ordinal);
        foreach (HtmlRenderPage page in rendered.Pages) Visit(page.Scene, OfficeTransform.Identity, null, page.Width);
        if (outside.Count == 0) return rendered;
        HtmlDiagnostic[] diagnostics = outside.Select(item => new HtmlDiagnostic(ComponentName,
            HtmlRenderDiagnosticCodes.TextInkOutsideCanvas, "Vertical text did not fit on the page and is cut off or missing.",
            OfficeDiagnosticSeverity.Warning, item.Key, string.Format(System.Globalization.CultureInfo.InvariantCulture,
                "left={0:0.##};right={1:0.##}", item.Value.Left, item.Value.Right), OfficeConversionLossKind.Omission)).ToArray();
        foreach (HtmlDiagnostic diagnostic in diagnostics) _diagnostics.Add(diagnostic);
        return rendered.WithAdditionalDiagnostics(diagnostics);

        void Visit(IReadOnlyList<HtmlRenderVisual> visuals, OfficeTransform transform, string? vertical, double pageWidth) {
            foreach (HtmlRenderVisual visual in visuals) {
                CheckCancellation();
                string? source = visual.Source is { } name && _verticalTextSources.Contains(name) ? name : vertical;
                if (visual is HtmlRenderText { IsPaintOnly: false } text && source != null && !string.IsNullOrWhiteSpace(text.Text)) {
                    var bounds = transform.TransformRectangleBounds(text.X, text.Y, Math.Max(0.01D, text.Width), Math.Max(0.01D, text.Height));
                    if (bounds.Left >= -1D && bounds.Right <= pageWidth + 1D) continue;
                    outside[source] = outside.TryGetValue(source, out (double Left, double Right) known)
                        ? (Math.Min(known.Left, bounds.Left), Math.Max(known.Right, bounds.Right)) : (bounds.Left, bounds.Right);
                } else if (GetGroupChildren(visual) is { } children) {
                    Visit(children, visual is HtmlRenderEffectGroup effect ? effect.Transform.Then(transform) : transform, source, pageWidth);
                }
            }
        }
    }
}
