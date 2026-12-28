namespace OfficeIMO.Drawing;

internal static partial class OfficeDrawingRasterRenderer {
    // Outlines are taken at a fixed magnification, so flattened curves stay smooth at any output scale.
    private const double TextClipScale = 8D;
    private const long MaximumTextClipPoints = 1_000_000L;

    /// <summary>
    /// Creates one clip path from the glyph outlines of every text run in a drawing, in that drawing's coordinates.
    /// The outlines are the ones the raster renderer paints, so raster and SVG output clip to the same shape.
    /// </summary>
    /// <param name="textRuns">Drawing that holds only positioned text. Its clips are not part of the outlines.</param>
    /// <param name="cancellationToken">Token used to cancel outline extraction.</param>
    /// <param name="clipPath">The union of the outlines, or <see langword="null"/> when the runs paint no outline.</param>
    /// <returns><see langword="false"/> when the outlines are unavailable or exceed the point limit.</returns>
    internal static bool TryCreateTextClip(OfficeDrawing textRuns, CancellationToken cancellationToken, out OfficeClipPath? clipPath) {
        clipPath = null;
        var canvas = new OfficeRasterCanvas(new OfficeRasterImage(1, 1), font: null, fonts: textRuns.Fonts,
            textShapingProvider: textRuns.TextShapingProvider, textShapingLanguage: textRuns.TextShapingLanguage,
            cancellationToken: cancellationToken);
        var commands = new List<OfficePathCommand>();
        if (!TryCollectTextOutlines(canvas, textRuns, OfficeTransform.Identity, commands)) return false;
        if (commands.Count > 0) clipPath = OfficeClipPath.Path(textRuns.Width, textRuns.Height, commands, OfficeFillRule.NonZero);
        return true;
    }

    private static bool TryCollectTextOutlines(OfficeRasterCanvas canvas, OfficeDrawing drawing, OfficeTransform placement,
        List<OfficePathCommand> commands) {
        foreach (OfficeDrawingElement element in drawing.Elements) {
            canvas.CancellationToken.ThrowIfCancellationRequested();
            if (element is OfficeDrawingGroup group) {
                OfficeTransform frame = group.FrameTransform?.CreateDestinationTransform() ?? OfficeTransform.Identity;
                OfficeTransform inner = OfficeTransform.Translate(group.X + group.ContentOffsetX, group.Y + group.ContentOffsetY).Then(frame).Then(placement);
                if (!TryCollectTextOutlines(canvas.WithDrawingTextProfile(group.InnerDrawing), group.InnerDrawing, inner, commands)) return false;
            } else if (element is OfficeDrawingRichText rich) {
                bool complete = true;
                canvas.CaptureTextOutlines(() => RenderRichText(canvas, rich, TextClipScale), contours => {
                    if (contours == null) complete = false;
                    else complete &= TryAppendContours(contours, placement, commands);
                });
                if (!complete) return false;
            } else if (element is not OfficeDrawingText text || !TryCollectTextOutlines(canvas, text, placement, commands)) {
                return false;
            }
        }
        return true;
    }

    private static bool TryCollectTextOutlines(OfficeRasterCanvas canvas, OfficeDrawingText text, OfficeTransform placement,
        List<OfficePathCommand> commands) {
        if (text.CharacterPlacements != null) {
            foreach (OfficeDrawingText character in text.EnumeratePlacedCharacters())
                if (!TryCollectTextOutlines(canvas, character, placement, commands)) return false;
            return true;
        }
        bool positioned = text.TextAdvanceWidth.HasValue && !text.WrapText && !text.ShrinkToFit && !text.StackedText &&
            !text.HasPadding && text.VerticalAlignment == OfficeTextVerticalAlignment.Top;
        // Rotated positioned text is painted through an intermediate layer. Its outlines are
        // read before that layer, so the frame transform is applied here instead.
        bool appliesFrame = positioned && text.HasFrameTransform && !text.GlyphTransform.HasValue;
        OfficeTransform outlinePlacement = appliesFrame
            ? text.CreateFrameTransform().CreateDestinationTransform().Then(placement) : placement;
        bool complete = true;
        bool preserve = canvas.PreservePaintedGlyphOrder;
        canvas.PreservePaintedGlyphOrder = text.PreservesPaintedGlyphs;
        try {
            canvas.CaptureTextOutlines(() => {
                if (!positioned) {
                    RenderText(canvas, text, TextClipScale, long.MaxValue);
                    return;
                }
                using var metricScope = canvas.PushFontMetricScale(canvas.FontMetricScale * text.FontMetricScale);
                using var faceScope = canvas.PushTextFace(text.Font.Face);
                RenderPositionedTextLines(canvas, text, TextClipScale, text.X * TextClipScale, text.Y * TextClipScale,
                    text.Width * TextClipScale, text.Height * TextClipScale);
            }, contours => {
                if (contours == null) complete = false;
                else complete &= TryAppendContours(contours, outlinePlacement, commands);
            });
        } finally {
            canvas.PreservePaintedGlyphOrder = preserve;
        }
        return complete;
    }

    private static bool TryAppendContours(IReadOnlyList<List<OfficePoint>> contours, OfficeTransform placement,
        List<OfficePathCommand> commands) {
        // Fonts and mirrored text wind their glyphs in different directions. All runs share one non-zero path, so each
        // is turned to the same direction; overlapping glyphs then add up instead of cancelling each other.
        var placed = new List<List<OfficePoint>>(contours.Count);
        long count = commands.Count;
        double area = 0D;
        foreach (List<OfficePoint> contour in contours) {
            if (contour.Count < 3) continue;
            count += contour.Count + 1L;
            if (count > MaximumTextClipPoints) return false;
            var points = new List<OfficePoint>(contour.Count);
            foreach (OfficePoint source in contour) {
                OfficePoint point = placement.TransformPoint(new OfficePoint(source.X / TextClipScale, source.Y / TextClipScale));
                if (double.IsNaN(point.X) || double.IsInfinity(point.X) || double.IsNaN(point.Y) || double.IsInfinity(point.Y)) return false;
                points.Add(point);
            }
            OfficePoint origin = points[0];
            for (int index = 1; index + 1 < points.Count; index++) {
                area += (points[index].X - origin.X) * (points[index + 1].Y - origin.Y) - (points[index + 1].X - origin.X) * (points[index].Y - origin.Y);
            }
            placed.Add(points);
        }
        foreach (List<OfficePoint> points in placed) {
            if (area < 0D) points.Reverse();
            commands.Add(OfficePathCommand.MoveTo(points[0]));
            for (int index = 1; index < points.Count; index++) commands.Add(OfficePathCommand.LineTo(points[index]));
            commands.Add(OfficePathCommand.Close());
        }
        return true;
    }
}
