namespace OfficeIMO.Drawing;

public sealed partial class OfficeDrawing {
    /// <summary>Adds a clipped, transform-aware vector tiling pattern.</summary>
#pragma warning disable RS0026 // Renamed limit parameters keep the existing overload set.
    public OfficeDrawing AddTilingPattern(
        OfficeDrawing tile,
        OfficeImagePlacement area,
        double horizontalStep,
        double verticalStep,
        OfficeTransform? transform = null,
        double originX = 0D,
        double originY = 0D,
        int maxTileCount = 16384,
        double opacity = 1D) =>
#pragma warning restore RS0026
        AddTilingPattern(tile, area, horizontalStep, verticalStep, true, true, transform, originX, originY, maxTileCount, opacity);

    /// <summary>Adds a clipped, transform-aware vector tiling pattern with independent axis repetition.</summary>
#pragma warning disable RS0026 // Renamed limit parameters keep the existing overload set.
    public OfficeDrawing AddTilingPattern(
        OfficeDrawing tile,
        OfficeImagePlacement area,
        double horizontalStep,
        double verticalStep,
        bool repeatX,
        bool repeatY,
        OfficeTransform? transform = null,
        double originX = 0D,
        double originY = 0D,
        int maxTileCount = 16384,
        double opacity = 1D) {
#pragma warning restore RS0026
        if (area.X < 0D || area.Y < 0D || area.X + area.Width > Width || area.Y + area.Height > Height) {
            throw new ArgumentOutOfRangeException(nameof(area), "Pattern area must fit inside the drawing bounds.");
        }
        ArgumentNullException.ThrowIfNull(tile);
        Fonts.AddRange(tile.Fonts);
        _elements.Add(new OfficeDrawingTilingPattern(tile, area, horizontalStep, verticalStep, repeatX, repeatY, transform, originX, originY, maxTileCount, opacity));
        return this;
    }

    /// <summary>Adds a PDF tiling pattern, whose upper rows cover the ones below them where tiles overlap.</summary>
    internal void AddUpwardTilingPattern(OfficeDrawing tile, OfficeImagePlacement area, double horizontalStep, double verticalStep,
        OfficeTransform transform, int maxTileCount, double opacity) {
        Fonts.AddRange(tile.Fonts);
        _elements.Add(new OfficeDrawingTilingPattern(tile, area, horizontalStep, verticalStep, repeatX: true, repeatY: true, transform,
            maxTileCount: maxTileCount, opacity: opacity) { PaintsRowsUpward = true });
    }

    private void AddNestedTilingPattern(OfficeDrawingTilingPattern pattern, double offsetX, double offsetY, OfficeImageFrameTransform? frameTransform, bool allowOverflow) {
        OfficeImagePlacement area = pattern.Area;
        var translatedArea = new OfficeImagePlacement(area.X + offsetX, area.Y + offsetY, area.Width, area.Height);
        if (!allowOverflow && (translatedArea.X < 0D || translatedArea.Y < 0D || translatedArea.X + translatedArea.Width > Width || translatedArea.Y + translatedArea.Height > Height)) {
            throw new ArgumentOutOfRangeException(nameof(pattern), "Nested pattern area must fit inside the drawing bounds.");
        }
        OfficeTransform transform = pattern.Transform.Then(OfficeTransform.Translate(offsetX, offsetY));
        if (frameTransform.HasValue && frameTransform.Value.HasTransform) transform = transform.Then(frameTransform.Value.CreateDestinationTransform());
        Fonts.AddRange(pattern.InnerTile.Fonts);
        _elements.Add(new OfficeDrawingTilingPattern(
            pattern.InnerTile,
            translatedArea,
            pattern.HorizontalStep,
            pattern.VerticalStep,
            pattern.RepeatX,
            pattern.RepeatY,
            transform,
            pattern.OriginX,
            pattern.OriginY,
            pattern.MaxTileCount,
            pattern.Opacity) { PaintsRowsUpward = pattern.PaintsRowsUpward });
    }
}
