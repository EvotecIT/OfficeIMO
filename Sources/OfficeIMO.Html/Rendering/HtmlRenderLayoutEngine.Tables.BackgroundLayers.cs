using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private bool _reportedSplitTableFilter;

    private static double ResolveTableRowOpacity(HtmlRenderBoxStyle? style) =>
        style is { OpacityWasSpecified: true } && style.UnsupportedOpacity.Length == 0 ? Math.Min(1D, style.Opacity) : 1D;

    /// <summary>Whether a row group, row or cell paints as one translucent, masked, blended or filtered group.</summary>
    private static bool PaintsAsTableGroup(HtmlRenderBoxStyle? style) => ResolveTableRowOpacity(style) < 1D || style?.HasGroupEffects == true
        || style != null && style.UsedTransform != "none";

    /// <summary>
    /// Applies the opacity and group effects of a row group, row or cell to the paint of one cell. A mask covers
    /// <paramref name="box"/>, the whole box that owns the effect.
    /// </summary>
    private List<HtmlRenderVisual> ApplyTableGroupEffects(List<HtmlRenderVisual> visuals, HtmlRenderBoxStyle? style, HtmlRenderRectangle box,
        double x, double y, double width, double height, string source) {
        if (style == null || !PaintsAsTableGroup(style) || visuals.Count == 0) return visuals;
        // Rows are painted cell by cell so that they can break across pages, and a blur then fades at every cell.
        if (!_reportedSplitTableFilter && (box.Width > width + 0.01D || box.Height > height + 0.01D)
            && style.BoxEffects?.Filters.Any(filter => filter.Kind is HtmlCssFilterKind.Blur or HtmlCssFilterKind.DropShadow) == true) {
            _reportedSplitTableFilter = true;
            AddUnsupported(HtmlRenderDiagnosticCodes.CssPropertyUnsupported, "A CSS blur or drop shadow of a table row or row group was applied to each cell.", source, "filter");
        }
        double opacity = ResolveTableRowOpacity(style);
        OfficeTransform transform = OfficeTransform.Identity;
        HtmlMatrix3D? spatial = null;
        if (style.UsedTransform != "none"
            && !TryParsePaintTransform(style, box.X, box.Y, box.Width, box.Height, out transform, out spatial, out string transformDetail, out _)) {
            _diagnostics.Add(ComponentName, HtmlRenderDiagnosticCodes.TransformValueUnsupported,
                "A CSS transform or transform-origin value used the identity fallback.", OfficeDiagnosticSeverity.Warning,
                source, transformDetail, OfficeConversionLossKind.Omission);
        }
        IReadOnlyList<HtmlRenderVisual> flattened = ReplaceDescendantFormFieldsForPaintEffect(visuals,
            transform != OfficeTransform.Identity ? "ancestor-transform=" + source : opacity < 1D ? "ancestor-opacity=" + opacity.ToString(System.Globalization.CultureInfo.InvariantCulture) : "ancestor-paint-effect=" + source);
        flattened = AddFilterGroup(flattened, style, x, y, width, height, source);
        return new List<HtmlRenderVisual> {
            new HtmlRenderEffectGroup(x, y, Math.Max(0.01D, width), Math.Max(0.01D, height), transform, opacity, flattened, 0, source,
                effects: ResolveGroupEffects(null, null, style, spatial, box.X, box.Y, box.Width, box.Height, source))
        };
    }

    /// <summary>Puts the part of a translucent row's or group's background that lies behind a cell below the paint of that cell.</summary>
    private static void InsertFadedTableBackground(List<HtmlRenderVisual> cellVisuals, List<HtmlRenderVisual>? background,
        double x, double y, double width, double height) {
        if (background == null || background.Count == 0) return;
        cellVisuals.Insert(0, new HtmlRenderClipGroup(x, y, Math.Max(0.01D, width), Math.Max(0.01D, height), true, true, background, 0));
    }

    /// <summary>
    /// Paints this table's group and row layers below all of its cells, including cells spanning
    /// later rows. Cell-bearing semantic rows and nested formatting/effect contexts stay intact.
    /// Repeated sections supply only their own layers and retain their existing source offset.
    /// </summary>
    private void InsertTableRowBackgroundLayers(
        List<HtmlRenderVisual> visuals,
        IEnumerable<TableRowBackgroundLayer> layers,
        int insertionIndex,
        double backgroundOffsetY) {
        TableRowBackgroundLayer[] retained = layers.ToArray();
        if (retained.Length == 0) return;
        var ordered = new List<HtmlRenderVisual>(visuals.Count);
        for (int index = 0; index < insertionIndex; index++) {
            AppendExisting(visuals[index]);
        }
        foreach (TableRowBackgroundLayer layer in retained.Where(layer => layer.IsGroup)
            .Concat(retained.Where(layer => !layer.IsGroup))) {
            CheckCancellation();
            ChargeLayoutOperation("table background layering");
            foreach (HtmlRenderVisual background in layer.Visuals) {
                ordered.Add(background.Translate(0D, backgroundOffsetY, ordered.Count));
            }
        }
        for (int index = insertionIndex; index < visuals.Count; index++) {
            AppendExisting(visuals[index]);
        }
        visuals.Clear();
        visuals.AddRange(ordered);

        void AppendExisting(HtmlRenderVisual visual) {
            CheckCancellation();
            // Only the table's direct row envelope needs a new paint index. Keep
            // cell descendants, nested tables and their contexts as the same tree.
            ordered.Add(visual.PaintOrder == ordered.Count ? visual
                : visual is HtmlRenderSemanticGroup group
                    ? visual.CopyStackingContextTo(group.ProjectPaint(group.Visuals, 0D, 0D, ordered.Count))
                    : visual.Translate(0D, 0D, ordered.Count));
        }
    }

    // A row's maximum insets bound its background, but only winning
    // segments contribute to the clip. Equal winding unites corners.
    private OfficeClipPath CollapsedRowBorderArea(CollapsedTableBorderLayout layout, IReadOnlyList<TableRowLayout> rows,
        int first, int count, IReadOnlyList<double> widths, double width, double height, HtmlRenderBorderInsets half, bool rtl) {
        var path = new List<OfficePathCommand>();
        double x = half.Left + (rtl ? width : 0D);
        for (int column = 0; column < widths.Count; column++) {
            double next = x + (rtl ? -widths[column] : widths[column]);
            AddEdge(true, first, column, half.Top, Math.Min(x, next), Math.Max(x, next));
            AddEdge(true, first + count, column, half.Top + height, Math.Min(x, next), Math.Max(x, next));
            x = next;
        }
        double y = half.Top;
        for (int row = first; row < first + count; row++) {
            double next = y + rows[row].Height;
            AddEdge(false, rtl ? widths.Count : 0, row, half.Left, y, next);
            AddEdge(false, rtl ? 0 : widths.Count, row, half.Left + width, y, next);
            y = next;
        }
        return OfficeClipPath.Path(width + half.Horizontal, height + half.Vertical, path, OfficeFillRule.NonZero);

        void AddEdge(bool horizontal, int edge, int segment, double center, double start, double end) {
            CheckCancellation();
            ChargeLayoutOperation("collapsed row border clip");
            if (!layout.Winners.TryGetValue(new CollapsedBorderKey(horizontal, edge, segment), out var winner)) return;
            double radius = winner.Border.LayoutWidth / 2D;
            if (radius <= 0D) return;
            // Join only the actual winning vertical segment at each
            // outside corner. A hidden or absent edge contributes nothing.
            if (horizontal) {
                int row = edge == first ? first : first + count - 1;
                if (segment == (rtl ? widths.Count - 1 : 0)
                    && layout.Winners.TryGetValue(new CollapsedBorderKey(false, rtl ? widths.Count : 0, row), out var leftEdge))
                    start -= leftEdge.Border.LayoutWidth / 2D;
                if (segment == (rtl ? 0 : widths.Count - 1)
                    && layout.Winners.TryGetValue(new CollapsedBorderKey(false, rtl ? 0 : widths.Count, row), out var rightEdge))
                    end += rightEdge.Border.LayoutWidth / 2D;
            }
            double left = horizontal ? start : center - radius;
            double right = horizontal ? end : center + radius;
            double top = horizontal ? center - radius : start;
            double bottom = horizontal ? center + radius : end;
            path.Add(OfficePathCommand.MoveTo(left, top));
            path.Add(OfficePathCommand.LineTo(right, top));
            path.Add(OfficePathCommand.LineTo(right, bottom));
            path.Add(OfficePathCommand.LineTo(left, bottom));
            path.Add(OfficePathCommand.Close());
        }
    }

    private sealed record TableRowBackgroundLayer(
        IReadOnlyList<HtmlRenderVisual> Visuals,
        bool IsGroup,
        bool IsFooter);
}
