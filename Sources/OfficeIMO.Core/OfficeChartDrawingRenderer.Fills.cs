namespace OfficeIMO.Drawing;

public static partial class OfficeChartDrawingRenderer {
    // The tiles of one shape are merged into larger ones beyond this number, so the output stays small.
    private const double MaximumFillTiles = 1024D;
    private const int OutlineGradientSteps = 64;

    /// <summary>Whether a gradient is drawn as circles in a shape: those that follow the shape are rectangles in a rectangle, and follow the
    /// outline of a pie slice.</summary>
    private static bool UsesCircles(OfficeChartPathFill fill, OfficeShape shape, bool slice) => fill.Path switch {
        OfficeChartGradientPath.Circle => true,
        OfficeChartGradientPath.Rectangle => false,
        _ => !IsRectangle(shape) && !(slice && fill.IsOpaque)
    };

    private static bool IsRectangle(OfficeShape shape) => shape.Kind == OfficeShapeKind.Rectangle ||
        shape.Kind == OfficeShapeKind.Polygon && shape.Points.Count == 4 && Enumerable.Range(0, 4).All(index => {
            // Every side leads from one corner of the box to the next, so a triangle with a repeated point does not count.
            OfficePoint point = shape.Points[index], next = shape.Points[(index + 1) & 3];
            return (point.X <= 0.001D || point.X >= shape.Width - 0.001D) && (point.Y <= 0.001D || point.Y >= shape.Height - 0.001D) &&
                Math.Abs(point.X - next.X) <= 0.001D != Math.Abs(point.Y - next.Y) <= 0.001D;
        });

    /// <summary>Draws a pattern, a gradient or a picture inside a shape.</summary>
    private static void AddShapeFill(OfficeDrawing drawing, OfficeShape shape, double x, double y, OfficeChartFill fill, OfficeChartBarFrame? bar) {
        double width = shape.Width, height = shape.Height;
        var content = new OfficeDrawing(width, height);
        switch (fill) {
            case OfficeChartPatternFill pattern:
                // Patterns are aligned to the chart and not to the shape, so they continue from one shape to the next.
                AddTiles(content, pattern.Tile, "image/png", -PositiveRemainder(x, OfficeChartPatternFill.TileSize), -PositiveRemainder(y, OfficeChartPatternFill.TileSize),
                    OfficeChartPatternFill.TileSize, OfficeChartPatternFill.TileSize, interpolate: false, 1D);
                break;
            case OfficeChartPathFill path when path.Path == OfficeChartGradientPath.Shape && !IsRectangle(shape):
                AddOutlineGradient(content, shape, path);
                break;
            case OfficeChartPathFill path:
                content.AddRepeatedImage(path.GetRectangles(width, height), "image/png", 0D, 0D, width, height, interpolate: true);
                break;
            case OfficeChartPictureFill picture:
                AddPicture(content, picture, bar);
                break;
        }
        drawing.AddClippedDrawingForRendering(content, x, y, CreateClip(shape), 0D, 0D);
    }

    private static OfficeClipPath CreateClip(OfficeShape shape) {
        if (shape.Kind == OfficeShapeKind.Ellipse)
            return OfficeClipPath.Path(OfficeShapePresets.CreateEllipsePath(shape.Width / 2D, shape.Height / 2D, shape.Width / 2D, shape.Height / 2D, clockwise: true));
        if (shape.Kind == OfficeShapeKind.Path) return OfficeClipPath.Path(shape.PathCommands);
        if (shape.Kind != OfficeShapeKind.Polygon) return OfficeClipPath.Rectangle(shape.Width, shape.Height);
        List<OfficePathCommand> commands = shape.Points.Select((point, index) => index == 0 ? OfficePathCommand.MoveTo(point) : OfficePathCommand.LineTo(point)).ToList();
        commands.Add(OfficePathCommand.Close());
        return OfficeClipPath.Path(commands);
    }

    /// <summary>Draws a gradient whose colors follow the outline of a shape, as ever smaller copies of the shape around the focus.</summary>
    private static void AddOutlineGradient(OfficeDrawing content, OfficeShape shape, OfficeChartPathFill fill) {
        double focusX = fill.FocusX * shape.Width, focusY = fill.FocusY * shape.Height;
        for (int step = 0; step < OutlineGradientSteps; step++) {
            double scale = 1D - step / (double)OutlineGradientSteps;
            OfficeShape copy = OfficeShape.Path(shape.PathCommands.Select(command => command.Transform(OfficeTransform.Scale(scale, scale))).ToList());
            copy.FillColor = OfficeRectangularGradient.ColorAt(fill.Stops, scale - 0.5D / OutlineGradientSteps);
            copy.StrokeWidth = 0D;
            content.AddShapeForClippedRendering(copy, focusX * (1D - scale), focusY * (1D - scale));
        }
    }

    private static void AddPicture(OfficeDrawing content, OfficeChartPictureFill fill, OfficeChartBarFrame? bar) {
        OfficeChartPicture picture = fill.Picture;
        double width = content.Width, height = content.Height;
        (double X, double Y, double Width, double Height)? tile = null;
        if (fill.Layout == OfficeChartPictureLayout.Tile) {
            double tileWidth = picture.Width * fill.ScaleX, tileHeight = picture.Height * fill.ScaleY;
            tile = ((width - tileWidth) * fill.AlignX + fill.OffsetX, (height - tileHeight) * fill.AlignY + fill.OffsetY, tileWidth, tileHeight);
        } else if (fill.Layout != OfficeChartPictureLayout.Stretch && bar is { } frame) {
            double across = frame.Horizontal ? height : width;
            double along = fill.Layout == OfficeChartPictureLayout.StackUnits ? fill.StackUnit * frame.UnitLength
                : frame.Horizontal ? across * picture.Width / picture.Height : across * picture.Height / picture.Width;
            tile = frame.Horizontal ? (frame.FromEnd ? width - along : 0D, 0D, along, across) : (0D, frame.FromEnd ? height - along : 0D, across, along);
        }
        // Pictures smaller than a point cannot be told apart. They fill that side of the shape and still repeat along the other one.
        if (tile is { Width: >= 1D } or { Height: >= 1D }) {
            var place = tile.Value;
            if (place.Width < 1D) (place.X, place.Width) = (0D, width);
            if (place.Height < 1D) (place.Y, place.Height) = (0D, height);
            AddTiles(content, picture.Bytes, picture.ContentType, place.X, place.Y, place.Width, place.Height, interpolate: true, fill.Opacity);
        } else content.AddRepeatedImage(picture.Bytes, picture.ContentType, 0D, 0D, width, height, interpolate: true, fill.Opacity);
    }

    /// <summary>Repeats an image over a drawing. A few large ones are placed one by one.</summary>
    private static void AddTiles(OfficeDrawing content, byte[] image, string contentType, double x, double y, double width, double height, bool interpolate, double opacity) {
        x -= Math.Ceiling(x / width) * width;
        y -= Math.Ceiling(y / height) * height;
        double columns = Math.Ceiling((content.Width - x) / width), rows = Math.Ceiling((content.Height - y) / height), count = columns * rows;
        if (count <= 4D || count <= MaximumFillTiles && width * height > content.Width * content.Height) {
            for (int row = 0; row < rows; row++)
                for (int column = 0; column < columns; column++)
                    content.AddRepeatedImage(image, contentType, x + column * width, y + row * height, width, height, interpolate, opacity);
            return;
        }
        int merged = (int)Math.Ceiling(Math.Sqrt(count / MaximumFillTiles));
        var tile = new OfficeDrawing(width * merged, height * merged);
        for (int row = 0; row < merged; row++)
            for (int column = 0; column < merged; column++) tile.AddRepeatedImage(image, contentType, column * width, row * height, width, height, interpolate, opacity);
        content.AddTilingPattern(tile, new OfficeImagePlacement(0D, 0D, content.Width, content.Height), tile.Width, tile.Height, originX: x, originY: y,
            maxTileCount: int.MaxValue);
    }

    /// <summary>Draws a picture as a marker. Office ignores the size of the marker, and only a legend key fits the picture into its place.</summary>
    private static void AddPictureMarker(OfficeDrawing drawing, OfficePoint center, OfficeChartPicture picture, OfficeChartPointStyle style, double? keySize,
        OfficeColor? outline, double outlineWidth) {
        double scale = keySize is double size ? size / Math.Max(picture.Width, picture.Height) : 1D;
        double width = picture.Width * scale, height = picture.Height * scale;
        AddStyledPointShape(drawing, OfficeShape.Rectangle(width, height), center.X - width / 2D, center.Y - height / 2D, OfficeColor.White, style, outline, outlineWidth);
    }

    private static double PositiveRemainder(double value, double divisor) => value - Math.Floor(value / divisor) * divisor;

    /// <summary>Draws the fill of the chart or plot area when it is not one color.</summary>
    private static void AddAreaFill(OfficeDrawing drawing, OfficeChartPointStyle? style, double x, double y, double width, double height) {
        if (style != null) AddStyledPointShape(drawing, OfficeShape.Rectangle(width, height), x, y, OfficeColor.White, style, null, 0D);
    }
}
