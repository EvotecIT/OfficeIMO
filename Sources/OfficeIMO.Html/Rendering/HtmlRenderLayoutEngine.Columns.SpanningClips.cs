using AngleSharp.Dom;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    /// <summary>Holds the paint of one part of a clipped box until the height of the whole box is known.</summary>
    private HtmlRenderPathClipGroup CreateDividedClipPath(IElement element, HtmlRenderFlowBlock block,
        IReadOnlyList<HtmlRenderVisual> visuals, HtmlRenderBoxStyle style, double boxWidth, double boxHeight, string source) {
        TryGetColumnSourceFragment(element, out ColumnSourceFragment fragment);
        HtmlRenderBoxStyle original = fragment.Ancestor.Style;
        double rootFontSize = _styleResolver.RootFontSize, viewportWidth = CssViewportWidth, viewportHeight = CssViewportHeight;
        double left = style.MarginLeft, top = style.MarginTop;
        double right = left + boxWidth, bottom = Math.Max(top + boxHeight, block.PagedPaintExtent);
        foreach (HtmlRenderVisual visual in visuals) {
            CheckCancellation();
            ChargeLayoutOperation("divided clip path bounds");
            left = Math.Min(left, visual.X);
            top = Math.Min(top, visual.Y);
            right = Math.Max(right, visual.X + visual.Width);
            bottom = Math.Max(bottom, visual.Y + visual.Height);
        }
        return new HtmlRenderPathClipGroup(left, top, OfficeClipPath.Rectangle(right - left, bottom - top), visuals, 0, source) {
            DividedPath = new HtmlRenderDividedClipPath(fragment,
                height => HtmlCssClipPathParser.TryResolve(original.ClipPath, boxWidth, height,
                    original.Font.Size, rootFontSize, viewportWidth, viewportHeight,
                    original.ContainerUnitWidth ?? double.NaN, original.ContainerUnitHeight ?? double.NaN,
                    original, out HtmlCssResolvedClipPath? path, out _, original.CharacterAdvance) ? path : null,
                style.MarginLeft - left, style.MarginTop - top)
        };
    }

    /// <summary>
    /// Clips the parts of each divided box with the shape of the unbroken box. The parts stand one below another in that box,
    /// without the spanning boxes, which the shape does not reach.
    /// </summary>
    private HtmlRenderFlowBlock ApplyDividedClipPaths(HtmlRenderFlowBlock content, IReadOnlyList<MultiColumnSpanPartition> partitions) {
        if (_columnSourceFlowContext == null) return content;
        var starts = new Dictionary<object, double>();
        var totals = new Dictionary<IElement, double>();
        foreach (MultiColumnSpanPartition partition in partitions) {
            foreach (ColumnSourceFragment fragment in partition.Selection.Values) {
                CheckCancellation();
                ChargeLayoutOperation("divided clip path part");
                if (fragment.Ancestor.Style.ClipPath == "none") continue;
                totals.TryGetValue(fragment.Element, out double total);
                starts[fragment] = total;
                totals[fragment.Element] = total + _columnSourceFlowContext.SizeOf(fragment);
            }
        }
        if (starts.Count == 0) return content;
        return content.WithVisuals(content.Visuals.Select(Resolve).ToArray());

        HtmlRenderVisual Resolve(HtmlRenderVisual visual) {
            CheckCancellation();
            ChargeLayoutOperation("divided clip path projection");
            if (visual.PaintChildren is not { } children) return visual;
            HtmlRenderVisual[] resolved = children.Select(Resolve).ToArray();
            if (visual is HtmlRenderPathClipGroup { DividedPath: { } divided } group && starts.TryGetValue(divided.Part, out double start)
                && divided.Resolve(Math.Max(0.01D, totals[((ColumnSourceFragment)divided.Part).Element])) is { } path) {
                double y = divided.OffsetY - start + path.Y;
                return new HtmlRenderPathClipGroup(group.X + divided.OffsetX + path.X, group.Y + y, path.ClipPath,
                    resolved, group.PaintOrder, group.Source, group.LayoutY + y);
            }
            return resolved.SequenceEqual(children) ? visual : visual.ProjectPaintChildren(resolved, 0D, 0D, visual.PaintOrder);
        }
    }
}
