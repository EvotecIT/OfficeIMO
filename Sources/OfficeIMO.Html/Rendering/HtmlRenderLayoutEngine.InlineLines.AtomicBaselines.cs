using OfficeIMO.Drawing;
using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    // Form widgets center the text's nominal ascent and descent in the control, which puts the
    // alphabetic baseline two fifths of the font size below the control's middle.
    private const double ControlTextBaselineRatio = 0.4D;
    // Browsers lower progress and meter bars by this share of the font size.
    private const double GaugeBaselineRatio = 0.2D;

    /// <summary>
    /// Distance from the top of a laid-out form control to the baseline it shares with the text beside it.
    /// Null keeps the bottom edge, which is where browsers put check boxes, radio buttons, text areas,
    /// list boxes, sliders and color wells.
    /// </summary>
    private double? ResolveFormControlBaseline(IElement element, HtmlRenderBoxStyle authoredStyle, HtmlRenderFlowBlock control) {
        string tag = element.LocalName;
        if (tag is "progress" or "meter") return Math.Max(0D, control.Height - authoredStyle.Font.Size * GaugeBaselineRatio);
        if (tag == "button") return ResolveFirstBaseline(control, authoredStyle);
        if (tag == "select") {
            if (element.HasAttribute("multiple") || HtmlFormControlSemantics.GetSelectDisplaySize(element) > 1) return null;
        } else if (tag != "input" || NormalizeInputType(element) is "checkbox" or "radio" or "range" or "color" or "image") {
            return null;
        }
        double boxHeight = control.Height - authoredStyle.MarginTop - authoredStyle.MarginBottom;
        return Math.Max(0D, authoredStyle.MarginTop + boxHeight / 2D + authoredStyle.Font.Size * ControlTextBaselineRatio);
    }

    /// <summary>
    /// Baseline of the last line of an inline-block, or of the first line of an inline table, flexbox or grid.
    /// An inline-block that clips its content sits on its bottom margin edge, as does one without any line.
    /// Null when no baseline was found, for example around content that is not painted.
    /// </summary>
    private static double? ResolveInlineBoxBaseline(HtmlRenderFlowBlock atomic, HtmlRenderBoxStyle style) {
        if (IsVerticalWritingMode(style.WritingMode)) return null;
        bool inlineBlock = style.Display == "inline-block";
        if (inlineBlock && (style.OverflowX != "visible" || style.OverflowY != "visible")) return atomic.Height;
        // Boxes without lines and vertical margins are placed by the empty inline-block rules instead.
        if (inlineBlock && atomic.KnownNoInFlowLineBoxes)
            return style.MarginTop == 0D && style.MarginBottom == 0D ? null : atomic.Height;
        return inlineBlock ? ResolveTextBaseline(atomic, last: true) : ResolveFirstBaseline(atomic, style);
    }

    // Text that overflows a box with a small height keeps its own baseline, unless the box clips it.
    private static double? ResolveFirstBaseline(HtmlRenderFlowBlock block, HtmlRenderBoxStyle style) {
        double? baseline = block.FirstItemBaseline is { } first ? Math.Max(0D, first) : ResolveTextBaseline(block, last: false);
        return baseline > block.Height && (style.OverflowX != "visible" || style.OverflowY != "visible") ? block.Height : baseline;
    }

    /// <summary>
    /// Baseline that a flex or grid container takes from its first item, in the order the items appear on
    /// the page. The first item that is aligned to the baseline goes before the others, and an item without text counts with its bottom border edge.
    /// </summary>
    private double? ResolveFirstItemBaseline(IEnumerable<(FlexItem Item, HtmlRenderFlowBlock Block, double Offset)> firstLine, HtmlRenderBoxStyle containerStyle) {
        (FlexItem Item, HtmlRenderFlowBlock Block, double Offset)? first = null;
        foreach (var candidate in firstLine) {
            bool aligned = ResolveGridAlignment(candidate.Item.Style.AlignSelf, containerStyle.AlignItems) == "baseline";
            if (first == null || aligned) first = candidate;
            if (aligned) break;
        }
        if (first is not { } item) return null;
        return item.Offset + ResolveItemBaseline(item.Item, item.Block);
    }

    private double ResolveItemBaseline(FlexItem item, HtmlRenderFlowBlock block) {
        // An item with vertical text stands on the baseline with its bottom border edge.
        double? baseline = IsVerticalWritingMode(item.Style.WritingMode) ? null
            : item.Element is { } element && IsFormControlElement(element.LocalName)
            ? ResolveFormControlBaseline(element, item.Style, block)
            : ResolveFirstBaseline(block, item.Style);
        return baseline ?? Math.Max(0D, block.Height - item.Style.MarginBottom);
    }

    private static double? ResolveTextBaseline(HtmlRenderFlowBlock block, bool last) {
        double? baseline = null;
        foreach (HtmlRenderVisual visual in block.Visuals) Collect(visual);
        return baseline.HasValue ? Math.Max(0D, baseline.Value) : null;

        void Collect(HtmlRenderVisual visual) {
            // A float has no line in the box, so its text doesn't move the baseline.
            if (visual.IsOutOfFlowPaint || visual.PaintPhase == HtmlRenderPaintPhase.Float
                || visual.AtomicSourcePaintPhase == HtmlRenderPaintPhase.Float) return;
            if (visual.InlineBaselineInset is { } inset) {
                Consider(visual.Y - visual.RelativePaintOffsetY + visual.Height + inset);
            } else if (visual is HtmlRenderText text) {
                // Positioned text paints its alphabetic baseline one source em below Y.
                if (text.IsPaintOnly || text.Baseline != OfficeTextBaseline.Normal || text.Text.Trim(' ', '\t', '\r', '\n', '\f').Length == 0) return;
                Consider(text.Y - text.RelativePaintOffsetY + text.Font.Size);
            } else if (visual is not HtmlRenderFormField && visual.PaintChildren is { } children) {
                // Opacity, transforms and clips keep their children in layout coordinates.
                foreach (HtmlRenderVisual child in children) Collect(child);
            }
        }

        void Consider(double candidate) {
            if (!baseline.HasValue || (last ? candidate > baseline.Value : candidate < baseline.Value)) baseline = candidate;
        }
    }
}
