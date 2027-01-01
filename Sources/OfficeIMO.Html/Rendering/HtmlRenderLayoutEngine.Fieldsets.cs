using AngleSharp.Dom;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

/// <summary>A legend that stands in the top border of its fieldset, in coordinates of the fieldset's border box.</summary>
internal sealed class HtmlRenderFieldsetLegend {
    internal HtmlRenderFieldsetLegend(HtmlRenderFlowBlock block, double x, double y, double frameOffset, double excess) {
        Block = block;
        X = x;
        Y = y;
        FrameOffset = frameOffset;
        Excess = excess;
    }

    internal HtmlRenderFlowBlock Block { get; }
    internal double X { get; }
    internal double Y { get; }
    /// <summary>Gets how far the background and border start below the top of a legend that is taller than the border.</summary>
    internal double FrameOffset { get; }
    /// <summary>Gets how far the legend and its bottom margin reach below the border.</summary>
    internal double Excess { get; }
}

internal sealed partial class HtmlRenderLayoutEngine {
    private readonly Dictionary<IElement, IElement?> _fieldsetLegends = new();
    /// <summary>The legend that stands above the columns whose width is being measured.</summary>
    private IElement? _legendAboveColumns;

    /// <summary>Gets whether the content flow of its parent leaves out an element: one without a box, or a legend in a border.</summary>
    private bool IsOutsideContentFlow(IElement element) => ShouldSkipElement(element) || IsRenderedLegend(element);

    private bool IsRenderedLegend(IElement element) => element.LocalName == "legend"
        && element.ParentElement is { LocalName: "fieldset" } fieldset && ReferenceEquals(FindRenderedLegend(fieldset), element);

    /// <summary>Finds the first legend child that takes part in the flow. Later legends are ordinary blocks.</summary>
    private IElement? FindRenderedLegend(IElement fieldset) {
        if (_fieldsetLegends.TryGetValue(fieldset, out IElement? legend)) return legend;
        if (Value(fieldset, "display") is not ("contents" or "inline" or "table" or "inline-table")
            && !IsVerticalWritingMode(Value(fieldset, "writing-mode"))) {
            foreach (IElement child in fieldset.Children) {
                if (child.LocalName != "legend" || Value(child, "display") is "none" or "contents" || Value(child, "float") is not ("" or "none")
                    || Value(child, "position") is not ("" or "static" or "relative" or "sticky")) continue;
                legend = child;
                break;
            }
        }
        _fieldsetLegends[fieldset] = legend;
        return legend;

        string Value(IElement element, string property) =>
            _computedStyles.Elements.TryGetValue(element, out HtmlComputedStyle? computed)
                ? computed.GetValue(property).Trim().ToLowerInvariant() : string.Empty;
    }

    /// <summary>
    /// Lays out the legend of a fieldset and makes room for it. The part that reaches below the border counts as padding,
    /// which an authored height includes.
    /// </summary>
    private HtmlRenderBoxStyle PlaceFieldsetLegend(IElement fieldset, HtmlRenderBoxStyle style, double containingWidth, int depth) {
        if (fieldset.LocalName != "fieldset" || style.Legend != null || !IsFirstColumnSourceFragment(fieldset)
            || FindRenderedLegend(fieldset) is not { } legend) return style;
        double boxWidth = ResolveBoxWidth(Math.Max(1D, containingWidth - style.MarginLeft - style.MarginRight), style);
        double contentWidth = Math.Max(1D, boxWidth - style.HorizontalInsets);
        HtmlRenderBoxStyle legendStyle = BlockifyFlexItemStyle(_styleResolver.Resolve(legend, contentWidth, style)).Clone();
        double marginLeft = legendStyle.MarginLeftAuto ? 0D : legendStyle.MarginLeft;
        double marginRight = legendStyle.MarginRightAuto ? 0D : legendStyle.MarginRight;
        double marginBottom = legendStyle.MarginBottom;
        bool autoLeft = legendStyle.MarginLeftAuto, autoRight = legendStyle.MarginRightAuto;
        legendStyle.MarginTop = legendStyle.MarginRight = legendStyle.MarginBottom = legendStyle.MarginLeft = 0D;
        legendStyle.MarginLeftAuto = legendStyle.MarginRightAuto = false;
        legendStyle = ResolveIntrinsicWidths(legend, legendStyle, Math.Max(1D, contentWidth - marginLeft - marginRight), depth + 1);
        double width = ResolvePositionedOuterWidth(legend, legendStyle, Math.Max(1D, contentWidth - marginLeft - marginRight), null, null, depth + 1);
        SetPositionedExplicitWidth(legendStyle, width);
        HtmlRenderFlowBlock block = LayoutElement(legend, width, legendStyle, style, depth + 1);

        double free = contentWidth - width - marginLeft - marginRight;
        string align = (legend.GetAttribute("align") ?? string.Empty).Trim().ToLowerInvariant();
        bool right = style.Direction == "rtl";
        double shift = autoLeft && autoRight ? Math.Max(0D, free) / 2D
            : autoLeft ? Math.Max(0D, free)
            : autoRight ? 0D
            : align == "center" ? free / 2D
            : align == "right" || align != "left" && right ? free : 0D;
        double border = style.BorderTopWidth;
        double y = Math.Max(0D, (border - block.Height) / 2D);
        double excess = Math.Max(0D, y + block.Height + marginBottom - border);
        style = style.Clone();
        style.Legend = new HtmlRenderFieldsetLegend(block, style.BorderLeftWidth + style.PaddingLeft + marginLeft + shift, y,
            Math.Max(0D, (block.Height - border) / 2D), excess);
        style.PaddingTop += excess;
        // The legend stands above the content, from which placements are measured.
        RecordNormalFlowPlacement(legend, fieldset, style.Legend.X - style.BorderLeftWidth - style.PaddingLeft,
            y - border - style.PaddingTop, legendStyle);
        if (!style.BorderBox) {
            if (style.ExplicitHeight.HasValue) style.ExplicitHeight = Math.Max(0D, style.ExplicitHeight.Value - excess);
            if (style.MinHeight.HasValue) style.MinHeight = Math.Max(0D, style.MinHeight.Value - excess);
            if (style.MaxHeight.HasValue) style.MaxHeight = Math.Max(0D, style.MaxHeight.Value - excess);
        }
        return style;
    }

    /// <summary>Gets the top padding without the room that the legend takes below the border.</summary>
    private static double AuthoredPaddingTop(HtmlRenderBoxStyle style) => style.PaddingTop - (style.Legend?.Excess ?? 0D);

    /// <summary>Positioned boxes of a fieldset are placed in its content box, which starts below the legend.</summary>
    private static void StartBelowLegend(HtmlRenderBoxStyle style, ref double height, ref double top) {
        if (style.Legend == null) return;
        height = Math.Max(0.01D, height - style.Legend.Excess);
        top += style.Legend.Excess;
    }

    /// <summary>A fieldset that takes its width from its items is at least as wide as its legend.</summary>
    private (double Minimum, double Maximum) IncludeLegendWidth(
        IElement element, HtmlRenderBoxStyle style, double availableWidth, int depth, double minimum, double maximum) {
        if (element.LocalName != "fieldset" || FindRenderedLegend(element) is not { } legend) return (minimum, maximum);
        HtmlRenderBoxStyle legendStyle = _styleResolver.ResolveIntrinsicMeasurementStyle(
            legend, BlockifyFlexItemStyle(_styleResolver.Resolve(legend, availableWidth, style)));
        (double least, double most) = ResolveGridContentContributions(
            new FlexItem(legend, legendStyle, 0), availableWidth, depth + 1, includeDescendantInsets: true);
        return (Math.Max(minimum, least), Math.Max(maximum, most));
    }

    private static void AddFieldsetLegend(List<HtmlRenderVisual> visuals, HtmlRenderFieldsetLegend legend, double x, double y) {
        foreach (HtmlRenderVisual visual in legend.Block.Visuals) visuals.Add(visual.Translate(x + legend.X, y + legend.Y, visuals.Count));
    }

    /// <summary>Leaves the place of the legend out of the border that was painted last.</summary>
    private static void OpenBorderForLegend(ICollection<HtmlRenderVisual> visuals, List<HtmlRenderVisual> border, HtmlRenderBoxStyle style,
        double x, double y, double width, double height, string source) {
        if (border.Count == 0) return;
        double left = Math.Max(0D, style.Legend!.X), right = Math.Min(width, style.Legend.X + style.Legend.Block.Width);
        // A tall legend also covers rounded corners below the top border.
        double bottom = Math.Min(height, Math.Max(style.BorderTopWidth, style.Legend.Y + style.Legend.Block.Height - style.Legend.FrameOffset));
        if (right <= left || bottom <= 0D) {
            foreach (HtmlRenderVisual visual in border) visuals.Add(visual.Translate(0D, 0D, visuals.Count));
            return;
        }
        var commands = new List<OfficePathCommand>();
        AddRectangle(0D, 0D, width, height);
        AddRectangle(left, 0D, right, bottom);
        visuals.Add(new HtmlRenderPathClipGroup(x, y, OfficeClipPath.Path(width, height, commands, OfficeFillRule.EvenOdd),
            border, visuals.Count, source: source + ":border"));

        void AddRectangle(double x1, double y1, double x2, double y2) {
            commands.Add(OfficePathCommand.MoveTo(x1, y1));
            commands.Add(OfficePathCommand.LineTo(x2, y1));
            commands.Add(OfficePathCommand.LineTo(x2, y2));
            commands.Add(OfficePathCommand.LineTo(x1, y2));
            commands.Add(OfficePathCommand.Close());
        }
    }
}
