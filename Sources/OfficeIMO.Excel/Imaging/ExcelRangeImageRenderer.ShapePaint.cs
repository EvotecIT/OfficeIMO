using OfficeIMO.Drawing;

namespace OfficeIMO.Excel {
    internal static partial class ExcelRangeImageRenderer {
        // Both worksheet canvas PDF and image export paint through this scene. The mask and its contents
        // rotate together, while the outline and any text remain separate vector elements.
        private static void AddShapePaint(OfficeDrawing drawing, OfficeShape shape, ExcelVisualDrawingObject item,
            OfficeShapeFill paint, double x, double y, double scale) {
            // Presets already mirror their outline. Clip the paint with the original outline because
            // the image frame below applies the mirror to both the paint and its mask.
            if ((item.HorizontalFlip || item.VerticalFlip) &&
                OfficeShapePresets.TryCreate(item.ShapePresetName, shape.Width, shape.Height, out OfficeShape? original) && original != null)
                shape = original;
            var frame = new OfficeImageFrameTransform(item.RotationDegrees, x + shape.Width / 2, y + shape.Height / 2,
                item.HorizontalFlip, item.VerticalFlip);
            AddClippedPaint(drawing, shape, paint, x, y, scale, frame);
        }

        /// <summary>Fills a shape with a picture or pattern. An outline can leave its frame, as the tail of a callout does, and the fill goes with it.</summary>
        private static void AddClippedPaint(OfficeDrawing drawing, OfficeShape shape, OfficeShapeFill paint, double x, double y, double scale,
            OfficeImageFrameTransform frame) {
            if (!OfficeSvgDrawingReader.TryCreateShapeClipPath(shape, out OfficeClipPath? clip) || clip == null) return;
            var (left, top, right, bottom) = OfficePathGeometry.Reach(shape.Width, shape.Height, new[] { shape });
            var surface = new OfficeDrawing(right - left, bottom - top);
            var area = new OfficeImagePlacement(0, 0, surface.Width, surface.Height);
            // Resolve repeats before clipping. A nested tiling pattern otherwise retains its
            // unrotated clip, and a PDF pattern resource cannot always carry the raster tile.
            byte[]? bytes = paint.ImageBytes;
            string? type = paint.ImageContentType;
            if (paint.Kind == OfficeShapeFillKind.Pattern || paint.Tile) {
                OfficeRasterImage? tile = null;
                if (paint.Kind == OfficeShapeFillKind.Pattern) {
                    tile = new OfficeRasterImage(16, 16);
                    for (int row = 0; row < tile.Height; row++)
                        for (int column = 0; column < tile.Width; column++)
                            tile.SetPixel(column, row, OfficePresetPatterns.IsForeground(paint.Pattern, column, row) ? paint.Color : paint.BackgroundColor);
                } else if (bytes != null) {
                    OfficeRasterImageDecoder.TryDecode(bytes, out tile);
                }
                // Never fall through to a stretched fill when a tile cannot be decoded.
                if (tile == null) return;
                bytes = RepeatTile(tile, surface.Width / scale, surface.Height / scale);
                type = "image/png";
            }
            if (bytes == null) return;
            surface.AddImage(bytes, type, new OfficeImageProjection(area), new OfficeDrawingImageOptions {
                Interpolate = paint.Kind == OfficeShapeFillKind.Picture, Opacity = paint.Opacity ?? 1D
            });
            drawing.AddClippedDrawing(surface, x, y, clip, left, top, frame);
        }

        private static byte[] RepeatTile(OfficeRasterImage tile, double width, double height) {
            // Limit intermediate storage for oversized anchors. Never expand one drawing element per tile.
            int columns = (int)Math.Min(2048D, Math.Max(1D, Math.Ceiling(width)));
            int rows = (int)Math.Min(2048D, Math.Max(1D, Math.Ceiling(height)));
            var raster = new OfficeRasterImage(columns, rows);
            if (width > columns || height > rows) {
                FilterRepeatedTile(tile, raster, Math.Max(1D, width / columns), Math.Max(1D, height / rows));
                return raster.ToBytes(OfficeImageExportFormat.Png);
            }
            for (int y = 0; y < rows; y++) {
                Span<byte> source = tile.GetPixelRow(y % tile.Height);
                var target = raster.GetPixelRow(y);
                while (!target.IsEmpty) {
                    int length = Math.Min(source.Length, target.Length);
                    source.Slice(0, length).CopyTo(target);
                    target = target.Slice(length);
                }
            }
            return raster.ToBytes(OfficeImageExportFormat.Png);
        }

        // Average the covered source pixels with premultiplied alpha. Work directly
        // from the repeated rows so even a large picture needs no tile-sized resize buffer.
        private static void FilterRepeatedTile(OfficeRasterImage tile, OfficeRasterImage raster, double stepX, double stepY) {
            // At the worksheet anchor limit each output pixel covers at most eight
            // source pixels per axis. Bound work for oversized PDF marker spans too.
            double windowX = Math.Min(8D, stepX), windowY = Math.Min(8D, stepY);
            for (int y = 0; y < raster.Height; y++) {
                double top = y * stepY % tile.Height;
                double bottom = top + windowY;
                Span<byte> target = raster.GetPixelRow(y);
                for (int x = 0; x < raster.Width; x++) {
                    double left = x * stepX % tile.Width;
                    double right = left + windowX;
                    double alpha = 0, red = 0, green = 0, blue = 0;
                    for (int row = (int)top; row < bottom; row++) {
                        Span<byte> source = tile.GetPixelRow(row % tile.Height);
                        double weight = Math.Min(row + 1, bottom) - Math.Max(row, top);
                        for (int column = (int)left; column < right; column++) {
                            int index = column % tile.Width * 4;
                            double opacity = source[index + 3] * weight * (Math.Min(column + 1, right) - Math.Max(column, left));
                            alpha += opacity;
                            red += source[index] * opacity;
                            green += source[index + 1] * opacity;
                            blue += source[index + 2] * opacity;
                        }
                    }
                    if (alpha <= 0D) continue;
                    target[x * 4] = (byte)Math.Round(red / alpha);
                    target[x * 4 + 1] = (byte)Math.Round(green / alpha);
                    target[x * 4 + 2] = (byte)Math.Round(blue / alpha);
                    target[x * 4 + 3] = (byte)Math.Round(alpha / (windowX * windowY));
                }
            }
        }
    }
}
