namespace OfficeIMO.Drawing;

internal sealed partial class OfficeRasterCanvas {
    /// <summary>Only the alpha of this surface is read, so its groups need no backdrop.</summary>
    internal bool RendersCoverageOnly { get; set; }

    /// <summary>Copies the pixels a group surface will cover onto that surface's grid; null when nothing is painted there.</summary>
    internal OfficeRasterImage? CaptureBackdrop(int width, int height, OfficeTransform transform) {
        transform = ScaleCoordinates(transform);
        OfficeRasterImage current = _image ?? CopyTarget();
        OfficeRasterImage backdrop = OfficeRasterImage.CreateTransient(width, height, background: null);
        bool painted = false;
        for (int y = 0; y < height; y++) {
            _cancellationToken.ThrowIfCancellationRequested();
            for (int x = 0; x < width; x++) {
                OfficePoint point = transform.TransformPoint(new OfficePoint(x + 0.5D, y + 0.5D));
                if (point.X < 0D || point.Y < 0D || point.X >= Width || point.Y >= Height) continue;
                OfficeColor color = SampleBilinear(current, point.X - 0.5D, point.Y - 0.5D);
                if (color.A == 0) continue;
                painted = true;
                backdrop.SetPixel(x, y, color);
            }
        }
        if (painted) return backdrop;
        backdrop.ReleaseTransientPixels();
        return null;
    }

    private OfficeRasterImage CopyTarget() {
        OfficeRasterImage copy = OfficeRasterImage.CreateTransient(Width, Height, background: null);
        for (int y = 0; y < Height; y++) {
            for (int x = 0; x < Width; x++) copy.SetPixel(x, y, _target!.GetPixel(x, y));
        }
        return copy;
    }
}
