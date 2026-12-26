using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    /// <summary>The 3D space a box offers to the boxes of its child elements.</summary>
    /// <param name="Element">The element that owns the box.</param>
    /// <param name="Matrix">Its accumulated transform when its children share its space; null when it flattens them.</param>
    /// <param name="Perspective">Projection of the children.</param>
    private sealed record Space3D(object? Element, HtmlMatrix3D? Matrix, HtmlMatrix3D? Perspective);

    private readonly record struct PlanePaint(HtmlRenderVisual Visual, double Depth);

    private const double PlaneRasterScale = 3D;

    private IReadOnlyList<PlanePaint> ProjectPlane(HtmlRenderEffectGroup group, Space3D? space) {
        HtmlRenderGroup3D plane = group.Effects!.ThreeD!;
        HtmlMatrix3D matrix = plane.Transform ?? HtmlMatrix3D.FromAffine(group.Transform);
        if (space?.Element != null && ReferenceEquals(space.Element, plane.Parent)) {
            if (space.Perspective != null) matrix = space.Perspective.Multiply(matrix);
            if (space.Matrix != null) matrix = space.Matrix.Multiply(matrix);
        }
        var planes = new List<PlanePaint>();
        bool visible = !plane.BackfaceHidden || !matrix.FacesAway;
        double depth = matrix.Depth(group.X + group.Width / 2D, group.Y + group.Height / 2D);
        if (!plane.Preserve3D) {
            if (visible) AddPlane(ProjectPaintEffects(group.Visuals, new Space3D(plane.Element, null, plane.Perspective)));
            return planes;
        }

        var children = new List<PlanePaint>();
        var inner = new Space3D(plane.Element, matrix, plane.Perspective);
        IReadOnlyList<HtmlRenderVisual> own = SeparatePlanes(group.Visuals, inner, children);
        if (visible && own.Count > 0) AddPlane(ProjectPaintEffects(own, null));
        planes.AddRange(children);
        return planes;

        void AddPlane(IReadOnlyList<HtmlRenderVisual> visuals) {
            foreach (HtmlRenderVisual visual in PaintPlane(group, visuals, matrix)) planes.Add(new PlanePaint(visual, depth));
        }
    }

    /// <summary>Takes the boxes that keep their own place in the space out of the paint of their parent.</summary>
    private IReadOnlyList<HtmlRenderVisual> SeparatePlanes(IReadOnlyList<HtmlRenderVisual> visuals, Space3D space, List<PlanePaint> planes) {
        var own = new List<HtmlRenderVisual>(visuals.Count);
        foreach (HtmlRenderVisual visual in visuals.OrderBy(item => item.PaintOrder)) {
            if (visual is HtmlRenderEffectGroup { Effects.ThreeD: { } plane } group && ReferenceEquals(plane.Parent, space.Element)) {
                planes.AddRange(ProjectPlane(group, space));
                continue;
            }
            // Groups that composite their content belong to the plane as a whole.
            if (visual is HtmlRenderEffectGroup || GetGroupChildren(visual) is not { } children) {
                own.Add(visual);
                continue;
            }
            var nested = new List<PlanePaint>();
            IReadOnlyList<HtmlRenderVisual> rest = SeparatePlanes(children, space, nested);
            if (nested.Count == 0) {
                own.Add(visual);
                continue;
            }
            if (rest.Count > 0) own.Add(CloneGroupWithChildren(visual, rest));
            planes.AddRange(nested.Select(item => item with { Visual = CloneGroupWithChildren(visual, new[] { item.Visual }) }));
        }
        return own;
    }

    private IReadOnlyList<HtmlRenderVisual> PaintPlane(HtmlRenderEffectGroup group, IReadOnlyList<HtmlRenderVisual> visuals, HtmlMatrix3D matrix) {
        HtmlRenderGroupEffects? effects = group.Effects! with { ThreeD = null };
        if (!effects.CompositesAsGroup) effects = null;
        if (matrix.TryGetAffine(out OfficeTransform affine)) return new[] { Group(affine) };
        string source = group.Source ?? "transform";
        IReadOnlyList<HtmlRenderVisual> flat = new[] { Group(OfficeTransform.Identity) };
        if (RasterizePaint(flat, PlaneRasterScale, 1D) is not { } raster || WarpRaster(raster, matrix) is not { } warped
            || CreateRasterVisual(warped, warped.PixelWidth / warped.Scale, warped.PixelHeight / warped.Scale, warped.X, warped.Y,
                CollectAlternativeText(flat), source) is not { } plane) {
            _leftEffectUndrawn = true;
            AddUnsupported(HtmlRenderDiagnosticCodes.TransformValueUnsupported,
                "A CSS 3D transform that reaches behind the viewer or exceeds the bitmap limits was not applied.", source, "transform=3d", OfficeConversionLossKind.Omission);
            return flat;
        }
        // Text follows the plane closely enough for selection and search with the projection at its centre.
        IReadOnlyList<HtmlRenderVisual> painted = RasterWithText(plane, visuals, LinearizeAt(matrix, group.X + group.Width / 2D, group.Y + group.Height / 2D), source);
        // The bitmap holds the box on its own, so it still has to blend with the paint below it.
        return effects is not { BlendMode: not OfficeBlendMode.Normal } ? painted : new[] {
            new HtmlRenderEffectGroup(warped.X, warped.Y, warped.PixelWidth / warped.Scale, warped.PixelHeight / warped.Scale, OfficeTransform.Identity, 1D,
                painted, 0, source, effects: new HtmlRenderGroupEffects { BlendMode = effects.BlendMode })
        };

        HtmlRenderEffectGroup Group(OfficeTransform transform) => new(group.X, group.Y, group.Width, group.Height, transform, group.Opacity, visuals,
            group.PaintOrder, group.Source, group.LayoutY, effects);
    }

    private static OfficeTransform LinearizeAt(HtmlMatrix3D matrix, double x, double y) {
        const double step = 0.5D;
        OfficePoint center = matrix.Project(x, y, out _), right = matrix.Project(x + step, y, out _), below = matrix.Project(x, y + step, out _);
        double m11 = (right.X - center.X) / step, m12 = (right.Y - center.Y) / step, m21 = (below.X - center.X) / step, m22 = (below.Y - center.Y) / step;
        return new OfficeTransform(m11, m12, m21, m22, center.X - m11 * x - m21 * y, center.Y - m12 * x - m22 * y);
    }

    /// <summary>Projects a flat bitmap through a perspective transform.</summary>
    private PaintRaster? WarpRaster(PaintRaster raster, HtmlMatrix3D matrix) {
        double sourceWidth = raster.PixelWidth / raster.Scale, sourceHeight = raster.PixelHeight / raster.Scale;
        double left = double.MaxValue, top = double.MaxValue, right = double.MinValue, bottom = double.MinValue;
        foreach ((double x, double y) in new[] { (0D, 0D), (sourceWidth, 0D), (0D, sourceHeight), (sourceWidth, sourceHeight) }) {
            OfficePoint point = matrix.Project(raster.X + x, raster.Y + y, out double w);
            if (w < 0.01D) return null;
            left = Math.Min(left, point.X); right = Math.Max(right, point.X);
            top = Math.Min(top, point.Y); bottom = Math.Max(bottom, point.Y);
        }
        left = Math.Floor(left) - 1D; top = Math.Floor(top) - 1D;
        double width = Math.Ceiling(right) + 1D - left, height = Math.Ceiling(bottom) + 1D - top;
        double scale = Math.Min(raster.Scale, Math.Sqrt(EffectRasterLimit / width / height) * 0.99D);
        if (!FitsEffectRaster(width * scale, height * scale) || !TryReserveEffectPixels(Math.Ceiling(width * scale) * Math.Ceiling(height * scale))) return null;
        int pixelWidth = (int)Math.Ceiling(width * scale), pixelHeight = (int)Math.Ceiling(height * scale);
        if (raster.Image == null) return new PaintRaster(null, pixelWidth, pixelHeight, left, top, scale);

        // The plane z = 0 maps to the page through a 3x3 matrix; its adjugate maps page pixels back.
        double a = matrix[0, 0], b = matrix[0, 1], c = matrix[0, 3], d = matrix[1, 0], e = matrix[1, 1], f = matrix[1, 3],
            g = matrix[3, 0], h = matrix[3, 1], i = matrix[3, 3];
        double determinant = a * (e * i - f * h) - b * (d * i - f * g) + c * (d * h - e * g);
        var target = new OfficeRasterImage(pixelWidth, pixelHeight, OfficeColor.Transparent);
        // A plane seen exactly from its edge covers no pixels.
        if (Math.Abs(determinant) > 1E-9D) {
            byte[] input = raster.Image.PixelBuffer, output = target.PixelBuffer;
            double sign = Math.Sign(determinant);
            for (int row = 0; row < pixelHeight; row++) {
                CheckCancellation();
                double py = top + (row + 0.5D) / scale;
                for (int column = 0; column < pixelWidth; column++) {
                    double px = left + (column + 0.5D) / scale;
                    double u = (e * i - f * h) * px + (c * h - b * i) * py + (b * f - c * e);
                    double v = (f * g - d * i) * px + (a * i - c * g) * py + (c * d - a * f);
                    double q = (d * h - e * g) * px + (b * g - a * h) * py + (a * e - b * d);
                    if (q * sign <= 0D) continue;
                    SampleBilinear(input, raster.Image.Width, raster.Image.Height, (u / q - raster.X) * raster.Scale - 0.5D,
                        (v / q - raster.Y) * raster.Scale - 0.5D, output, (row * pixelWidth + column) * 4);
                }
            }
        }
        return new PaintRaster(target, pixelWidth, pixelHeight, left, top, scale);
    }

    private static void SampleBilinear(byte[] input, int width, int height, double x, double y, byte[] output, int offset) {
        if (!(x > -1D && y > -1D && x < width && y < height)) return;
        int left = (int)Math.Floor(x), top = (int)Math.Floor(y);
        double fractionX = x - left, fractionY = y - top, red = 0D, green = 0D, blue = 0D, alpha = 0D;
        for (int index = 0; index < 4; index++) {
            int column = left + (index & 1), row = top + (index >> 1);
            if (column < 0 || row < 0 || column >= width || row >= height) continue;
            int pixel = (row * width + column) * 4;
            double weight = ((index & 1) == 0 ? 1D - fractionX : fractionX) * (index < 2 ? 1D - fractionY : fractionY) * input[pixel + 3];
            red += input[pixel] * weight; green += input[pixel + 1] * weight; blue += input[pixel + 2] * weight;
            alpha += weight;
        }
        if (alpha <= 0D) return;
        output[offset] = (byte)Math.Round(red / alpha);
        output[offset + 1] = (byte)Math.Round(green / alpha);
        output[offset + 2] = (byte)Math.Round(blue / alpha);
        output[offset + 3] = (byte)Math.Round(Math.Min(255D, alpha));
    }
}
