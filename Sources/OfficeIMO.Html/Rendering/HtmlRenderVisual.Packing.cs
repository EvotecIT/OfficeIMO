namespace OfficeIMO.Html;

public abstract partial class HtmlRenderVisual {
    /// <summary>Writes every value of this visual and its children; false for kinds that are not packed.</summary>
    internal virtual bool TryPack(HtmlRenderPackedVisuals.Writer writer) => false;

    // Layout boxes have the public kind of a shape.
    private protected const int LayoutBoxKind = -1;

    private protected void PackCommon(HtmlRenderPackedVisuals.Writer writer, int? kind = null) {
        writer.Structure(kind ?? (int)Kind);
        writer.Structure(PaintOrder);
        writer.Structure((int)PaintPhase | (IsOutOfFlowPaint ? 0x100 : 0) | (FollowsColumnStaticPosition ? 0x200 : 0)
            | (_semanticSourceOrder.HasValue ? 0x400 : 0));
        if (_semanticSourceOrder is int order) writer.Id(order);
        writer.Number(X);
        writer.Number(Y);
        writer.Number(Width);
        writer.Number(Height);
        writer.Number(LayoutY);
        writer.Number(LayoutHeight);
        writer.Object(LinkUri);
        writer.Object(Source);
        writer.Object(_context);
        writer.Object(PaintProjectionIdentity);
    }

    private protected HtmlRenderVisual(HtmlRenderVisualKind kind, HtmlRenderPackedVisuals.Reader reader) {
        Kind = kind;
        PaintOrder = reader.Structure();
        int state = reader.Structure();
        PaintPhase = (HtmlRenderPaintPhase)(state & 0xFF);
        IsOutOfFlowPaint = (state & 0x100) != 0;
        FollowsColumnStaticPosition = (state & 0x200) != 0;
        if ((state & 0x400) != 0) _semanticSourceOrder = reader.Id();
        X = reader.Number();
        Y = reader.Number();
        Width = reader.Number();
        Height = reader.Number();
        LayoutY = reader.Number();
        LayoutHeight = reader.Number();
        LinkUri = (string?)reader.Object();
        Source = (string?)reader.Object();
        _context = (LayoutContext?)reader.Object();
        PaintProjectionIdentity = reader.Object();
    }

    /// <summary>Builds the visual that <see cref="TryPack"/> wrote.</summary>
    internal static HtmlRenderVisual Unpack(HtmlRenderPackedVisuals.Reader reader) {
        _ = reader.Structure();
        return UnpackNext(reader);
    }

    private protected static HtmlRenderVisual UnpackNext(HtmlRenderPackedVisuals.Reader reader) =>
        reader.Structure() switch {
            (int)HtmlRenderVisualKind.SemanticGroup => new HtmlRenderSemanticGroup(reader),
            (int)HtmlRenderVisualKind.Text => new HtmlRenderText(reader),
            (int)HtmlRenderVisualKind.Shape => new HtmlRenderShape(reader),
            (int)HtmlRenderVisualKind.AnchorFragment => new HtmlRenderAnchorFragment(reader),
            LayoutBoxKind => new HtmlRenderLayoutBox(reader),
            _ => throw new InvalidOperationException("The visual was not packed.")
        };

    /// <summary>
    /// Keeps what packed rows build while <paramref name="hold"/> is set, for a reader that finds visuals again by instance,
    /// and drops it afterwards.
    /// </summary>
    internal static void HoldPackedRows(IReadOnlyList<HtmlRenderVisual> visuals, bool hold) {
        for (int index = 0; index < visuals.Count; index++) {
            HtmlRenderVisual visual = visuals[index];
            if (visual is HtmlRenderSemanticGroup { HoldsPackedVisuals: true } row) row.HoldVisuals(hold);
            else if (visual.PaintChildren is { } children) {
                HoldPackedRows(children, hold);
                (visual as HtmlRenderSemanticGroup)?.HoldBorderLines(hold);
            }
        }
    }

    /// <summary>Whether a table row below these visuals is packed, or the grid lines of a table.</summary>
    internal static bool ContainsPackedRow(IReadOnlyList<HtmlRenderVisual> visuals) {
        for (int index = 0; index < visuals.Count; index++) {
            if (visuals[index] is HtmlRenderBorderLines or HtmlRenderSemanticGroup { HoldsPackedVisuals: true }) return true;
            if (visuals[index].PaintChildren is { } children && ContainsPackedRow(children)) return true;
        }
        return false;
    }

    /// <summary>Builds packed rows for good, for a reader that records its findings by instance across several walks.</summary>
    internal static void UnpackRows(IReadOnlyList<HtmlRenderVisual> visuals) {
        for (int index = 0; index < visuals.Count; index++) {
            HtmlRenderVisual visual = visuals[index];
            if (visual is HtmlRenderSemanticGroup { HoldsPackedVisuals: true } row) row.KeepVisuals();
            else if (visual.PaintChildren is { } children) {
                UnpackRows(children);
                (visual as HtmlRenderSemanticGroup)?.HoldBorderLines(true);
            }
        }
    }

    private protected static int NullableFlag(int? value, int flag) => value.HasValue ? flag : 0;
    private protected static int NullableFlag(double? value, int flag) => value.HasValue ? flag : 0;
}
