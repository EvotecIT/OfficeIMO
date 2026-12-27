namespace OfficeIMO.Drawing;

public static partial class OfficeSvgDrawingReader {
    // The rasterizer sweeps the edges of an outline: each one costs its crossings with the
    // sub-scanlines it spans, and every covered pixel is painted once. Curves flatten to at
    // most 24 segments in the shared renderer; clips incur the same edge work.
    // Charge those costs before synchronous source rasterization, not just nodes.
    private static double EstimateSvgFilterEdgeWork(double edges, double surfacePixels) => edges * (64D + 16D * Math.Sqrt(surfacePixels));

    private static double EstimateSvgFilterSourceWork(OfficeDrawing drawing, double surfacePixels, CancellationToken token) {
        double work = 0D;
        foreach (OfficeDrawingElement element in drawing.Elements) {
            token.ThrowIfCancellationRequested();
            work += surfacePixels;
            if (element is OfficeDrawingShape shape) {
                work += 4D * surfacePixels + EstimateSvgFilterEdgeWork(shape.Shape.Kind switch {
                    OfficeShapeKind.Polygon => shape.Shape.Points.Count,
                    OfficeShapeKind.Path => shape.Shape.PathCommands.Count * 24D,
                    OfficeShapeKind.Ellipse => 72D,
                    OfficeShapeKind.RoundedRectangle => 32D,
                    OfficeShapeKind.Rectangle when shape.Shape.Transform.HasValue => 4D,
                    _ => 0D
                }, surfacePixels);
                work += EstimateSvgFilterEdgeWork(EstimateSvgFilterClipWork(shape.Shape.ClipPath), surfacePixels);
            } else if (element is OfficeDrawingGroup group) {
                work += EstimateSvgFilterEdgeWork(EstimateSvgFilterClipWork(group.ClipPath), surfacePixels)
                    + EstimateSvgFilterSourceWork(group.InnerDrawing, surfacePixels, token);
            } else if (element is OfficeDrawingEffectGroup effect) {
                double effectPixels = Math.Ceiling(effect.InnerDrawing.Width) * Math.Ceiling(effect.InnerDrawing.Height);
                work += EstimateSvgFilterSourceWork(effect.InnerDrawing, effectPixels, token);
                if (effect.SoftMask != null) {
                    double maskPixels = Math.Ceiling(effect.SoftMask.InnerDrawing.Width)
                        * Math.Ceiling(effect.SoftMask.InnerDrawing.Height);
                    work += EstimateSvgFilterSourceWork(effect.SoftMask.InnerDrawing, maskPixels, token);
                }
            }
        }
        return work;
    }

    private static double EstimateSvgFilterClipWork(OfficeClipPath? clip) => clip == null ? 0D : clip.Kind switch {
        OfficeClipPathKind.Path => clip.Commands.Count * 24D,
        OfficeClipPathKind.RoundedRectangle => 32D,
        _ => 0D
    };
}
