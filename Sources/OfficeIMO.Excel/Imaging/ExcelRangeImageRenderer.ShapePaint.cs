using OfficeIMO.Drawing;
using P = OfficeIMO.Drawing.OfficePresetPatternType;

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
            if (!OfficeSvgDrawingReader.TryCreateShapeClipPath(shape, out OfficeClipPath? clip) || clip == null) return;
            var surface = new OfficeDrawing(shape.Width, shape.Height);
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
                            tile.SetPixel(column, row, PatternPixel(paint.Pattern, column, row) ? paint.Color : paint.BackgroundColor);
                } else if (bytes != null) {
                    OfficeRasterImageDecoder.TryDecode(bytes, out tile);
                }
                // Never fall through to a stretched fill when a tile cannot be decoded.
                if (tile == null) return;
                bytes = RepeatTile(tile, shape.Width / scale, shape.Height / scale);
                type = "image/png";
            }
            if (bytes == null) return;
            surface.AddImage(bytes, type, new OfficeImageProjection(area), new OfficeDrawingImageOptions {
                Interpolate = paint.Kind == OfficeShapeFillKind.Picture, Opacity = paint.Opacity ?? 1D
            });
            var frame = new OfficeImageFrameTransform(item.RotationDegrees, x + surface.Width / 2, y + surface.Height / 2,
                item.HorizontalFlip, item.VerticalFlip);
            drawing.AddClippedDrawing(surface, x, y, clip, frame);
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

        // DrawingML names patterns but leaves pixel geometry up to the consumer. Use a periodic mask
        // in logical pixels, with ordered dithering for the percentage presets.
        private static bool PatternPixel(P pattern, int x, int y) {
            int down = (x - y) & 7, up = (x + y) & 7;
            int diamond = Math.Abs(x % 8 - 4) + Math.Abs(y % 8 - 4);
            if (pattern <= P.Percent90) {
                int threshold = pattern switch {
                    P.Percent5 => 3, P.Percent10 => 6, P.Percent20 => 13, P.Percent25 => 16,
                    P.Percent30 => 19, P.Percent40 => 26, P.Percent50 => 32, P.Percent60 => 38,
                    P.Percent70 => 45, P.Percent75 => 48, P.Percent80 => 51, _ => 58
                };
                int rank = 0;
                for (int bit = 0; bit < 3; bit++)
                    rank = rank * 4 + (((x ^ y) >> bit & 1) * 2) + (y >> bit & 1);
                return rank < threshold;
            }
            return pattern switch {
                P.Horizontal => y % 8 < 2, P.Vertical => x % 8 < 2,
                P.LightHorizontal => y % 8 == 0, P.LightVertical => x % 8 == 0,
                P.DarkHorizontal => y % 4 < 2, P.DarkVertical => x % 4 < 2,
                P.NarrowHorizontal => y % 4 == 0, P.NarrowVertical => x % 4 == 0,
                P.DashedHorizontal => y % 4 == 0 && (x + y) % 8 < 4,
                P.DashedVertical => x % 4 == 0 && (x + y) % 8 < 4,
                P.Cross => x % 8 == 0 || y % 8 == 0,
                P.DownwardDiagonal => down < 2, P.UpwardDiagonal => up < 2,
                P.LightDownwardDiagonal => down == 0, P.LightUpwardDiagonal => up == 0,
                P.DarkDownwardDiagonal => down % 4 < 2, P.DarkUpwardDiagonal => up % 4 < 2,
                P.WideDownwardDiagonal => down < 4, P.WideUpwardDiagonal => up < 4,
                P.DashedDownwardDiagonal => down == 0 && x % 8 < 4,
                P.DashedUpwardDiagonal => up == 0 && x % 8 < 4,
                P.DiagonalCross => down == 0 || up == 0,
                P.SmallCheckerBoard => (x / 2 + y / 2) % 2 == 0,
                P.LargeCheckerBoard => (x / 8 + y / 8) % 2 == 0,
                P.SmallGrid => x % 4 == 0 || y % 4 == 0,
                P.LargeGrid => x == 0 || y == 0,
                P.DottedGrid => x % 8 == 0 && y % 2 == 0 || y % 8 == 0 && x % 2 == 0,
                P.SmallConfetti => (x * 7 + y * 13 + x * y) % 17 < 2,
                P.LargeConfetti => (x / 2 * 5 + y / 2 * 7) % 11 < 2,
                P.HorizontalBrick => y % 4 == 0 || (x + y / 4 * 4) % 8 == 0,
                P.DiagonalBrick => up == 0 || down == 0 && up < 4,
                P.SolidDiamond => diamond <= 3, P.OpenDiamond => diamond == 3,
                P.DottedDiamond => diamond == 4 && x % 2 == 0,
                P.Plaid => x % 8 < 2 || y % 8 < 2 || x % 2 == y % 2 && x < 8,
                P.Sphere => (x % 8 - 4) * (x % 8 - 4) + (y % 8 - 4) * (y % 8 - 4) is >= 9 and <= 16,
                P.Weave => up < 2 && down > 2 || down < 2 && up > 2,
                P.Divot => y % 8 == Math.Abs(x % 8 - 4) && y % 8 < 3,
                P.Shingle => y % 8 == x % 8 / 2 || x % 8 == 0 && y % 8 < 4,
                P.Wave => y % 4 == Math.Abs(x % 8 - 4) / 2,
                P.Trellis => up < 2 || down < 2,
                P.ZigZag => y % 8 == Math.Abs(x % 8 - 4),
                _ => false
            };
        }
    }
}
