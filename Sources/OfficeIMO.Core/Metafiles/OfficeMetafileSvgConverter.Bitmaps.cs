namespace OfficeIMO.Drawing;

internal static partial class OfficeMetafileSvgConverter {
    private const uint SourceCopy = 0x00CC0020, SourceAnd = 0x008800C6, SourcePaint = 0x00EE0086, SourceInvert = 0x00660046;

    /// <summary>A device-independent bitmap inside a record: its header with colour table, and its bits.</summary>
    private readonly struct BitmapSource {
        internal BitmapSource(byte[] data, int infoOffset, int infoSize, int bitsOffset, int bitsSize) {
            Data = data; InfoOffset = infoOffset; InfoSize = infoSize; BitsOffset = bitsOffset; BitsSize = bitsSize;
        }

        internal byte[] Data { get; }
        internal int InfoOffset { get; }
        internal int InfoSize { get; }
        internal int BitsOffset { get; }
        internal int BitsSize { get; }
        internal bool IsValid => Data != null && InfoSize >= 12 && BitsSize > 0 && InfoOffset >= 0 && BitsOffset >= 0 &&
            InfoOffset <= Data.Length - InfoSize && BitsOffset <= Data.Length - BitsSize;
    }

    /// <summary>Where a bitmap goes and how it combines with the page.</summary>
    private sealed class BitmapPlacement {
        internal BitmapPlacement(double x, double y, double width, double height) { X = x; Y = y; Width = width; Height = height; }
        internal double X { get; }
        internal double Y { get; }
        internal double Width { get; }
        internal double Height { get; }
        internal int SourceX { get; set; }
        internal int SourceY { get; set; }
        internal int SourceWidth { get; set; }
        internal int SourceHeight { get; set; }
        /// <summary>The source origin is the lower left corner of a bottom-up bitmap.</summary>
        internal bool FromBottom { get; set; }
        /// <summary>0 when the colour table holds colours, 1 when it holds palette indexes, 2 when the pixels are palette indexes.</summary>
        internal int Usage { get; set; }
        internal uint Operation { get; set; } = SourceCopy;
        internal double Opacity { get; set; } = 1D;
        internal bool PremultipliedAlpha { get; set; }
        internal int? TransparentColor { get; set; }
        /// <summary>The mapped destination corners, when the record does not use the current mapping.</summary>
        internal ImageFrame? Target { get; set; }
    }

    /// <summary>The output position of an image's origin and of the ends of its top and left edges.</summary>
    private readonly record struct ImageFrame((double X, double Y) Origin, (double X, double Y) Right, (double X, double Y) Down) {
        public static implicit operator ImageFrame(((double X, double Y) Origin, (double X, double Y) Right, (double X, double Y) Down) corners) =>
            new(corners.Origin, corners.Right, corners.Down);

        internal (double Left, double Top, double Right, double Bottom) Bounds {
            get {
                double x = Right.X + Down.X - Origin.X, y = Right.Y + Down.Y - Origin.Y;
                return (Math.Min(Math.Min(Origin.X, Right.X), Math.Min(Down.X, x)), Math.Min(Math.Min(Origin.Y, Right.Y), Math.Min(Down.Y, y)),
                    Math.Max(Math.Max(Origin.X, Right.X), Math.Max(Down.X, x)), Math.Max(Math.Max(Origin.Y, Right.Y), Math.Max(Down.Y, y)));
            }
        }

        internal bool Matches(ImageFrame other, double tolerance) =>
            Near(Origin, other.Origin, tolerance) && Near(Right, other.Right, tolerance) && Near(Down, other.Down, tolerance);

        private static bool Near((double X, double Y) first, (double X, double Y) second, double tolerance) =>
            Math.Abs(first.X - second.X) <= tolerance && Math.Abs(first.Y - second.Y) <= tolerance;
    }

    /// <summary>
    /// A bitmap drawn with AND, OR or XOR. Transparent pictures arrive as two or three such bitmaps in the same place, a mask
    /// and the image; held back until the next one, they become a single image with transparency.
    /// </summary>
    private sealed class PendingBitmap {
        private readonly uint _operation;
        private readonly OfficeRasterImage _image;
        private readonly OfficeRasterImage? _mask;
        private readonly ImageFrame _frame;
        private readonly string? _clipIds;
        private readonly int _clipDepth;

        internal PendingBitmap(SvgCanvas canvas, uint operation, OfficeRasterImage image, ImageFrame frame, OfficeRasterImage? mask = null) {
            _operation = operation; _image = image; _frame = frame; _mask = mask;
            _clipIds = canvas.State.ClipIds; _clipDepth = _clipIds == null ? 0 : canvas.State.ClipDepth;
        }

        /// <summary>Whether this bitmap inverts the page and no mask has followed yet.</summary>
        internal bool IsLoneInversion => _operation == SourceInvert && _mask == null;

        /// <summary>Combines this bitmap with the next one in the same place.</summary>
        internal bool TryCombine(SvgCanvas canvas, uint operation, OfficeRasterImage image, ImageFrame frame) {
            if (_clipIds != canvas.State.ClipIds || !_frame.Matches(frame, Math.Max(canvas.Hairline, 0.01D))) return false;
            // XOR image, AND mask and XOR of the same image leaves the image where the mask is black and the page elsewhere.
            if (_operation == SourceInvert && _mask == null && operation == SourceAnd) {
                canvas.Pending = new PendingBitmap(canvas, SourceInvert, _image, _frame, image);
                return true;
            }
            OfficeRasterImage? combined = null;
            if (_mask != null && operation == SourceInvert && SamePixels(_image, image)) combined = ApplyMask(canvas, image, _mask, opaqueWhite: false);
            else if (_operation == SourceAnd && operation is SourcePaint or SourceInvert) combined = ApplyMask(canvas, image, _image, opaqueWhite: false);
            else if (_operation == SourcePaint && operation == SourceAnd) combined = ApplyMask(canvas, image, _image, opaqueWhite: true);
            if (combined == null) return false;
            canvas.Pending = null;
            Draw(canvas, combined);
            return true;
        }

        private static bool SamePixels(OfficeRasterImage first, OfficeRasterImage second) =>
            first.Width == second.Width && first.Height == second.Height && first.PixelBuffer.SequenceEqual(second.PixelBuffer);

        /// <summary>Draws the bitmap when no counterpart follows.</summary>
        internal void DrawAlone(SvgCanvas canvas) {
            if (_operation == SourceInvert) {
                if (_mask == null) canvas.Invert("SRCINVERT bitmap", _image, _frame, _clipIds, _clipDepth);
                else canvas.Omit("SRCINVERT bitmap");
                return;
            }
            // A mask on an inverted page cuts out what the inversion shows.
            canvas.PlaceShape(_frame.Bounds);
            var result = new OfficeRasterImage(_image.Width, _image.Height);
            byte[] source = _image.PixelBuffer, target = result.PixelBuffer;
            for (int index = 0; index < source.Length; index += 4) {
                int color = source[index] | source[index + 1] << 8 | source[index + 2] << 16;
                if ((_operation == SourceAnd ? Darken(color) : Lighten(color)) is not { } mixed) continue;
                color = canvas.Paint(mixed.Color);
                target[index] = (byte)color;
                target[index + 1] = (byte)(color >> 8);
                target[index + 2] = (byte)(color >> 16);
                target[index + 3] = (byte)Math.Round(mixed.Opacity * 255D);
            }
            Draw(canvas, result);
        }

        private void Draw(SvgCanvas canvas, OfficeRasterImage image) {
            if (ImageMarkup(PngUri(image), image.Width, image.Height, 0, 0, image.Width, image.Height, _frame, 1D) is { } element)
                canvas.AddElement(element, _clipIds, _clipDepth);
        }

        private static OfficeRasterImage? ApplyMask(SvgCanvas canvas, OfficeRasterImage image, OfficeRasterImage mask, bool opaqueWhite) {
            // The finer of the two decides the size, so a detailed mask over a flat colour keeps its shape.
            int width = Math.Max(image.Width, mask.Width), height = Math.Max(image.Height, mask.Height);
            if (!OfficeRasterGuards.TryEnsurePixelCount(width, height, out _)) (width, height) = (image.Width, image.Height);
            // A wide image and a tall mask are small on their own but not together.
            if (!canvas.TryChargeBitmap((long)width * height, 0)) return null;
            var result = new OfficeRasterImage(width, height);
            byte[] target = result.PixelBuffer, colors = image.PixelBuffer, shape = mask.PixelBuffer;
            for (int y = 0; y < height; y++) {
                int colorRow = (int)((long)y * image.Height / height) * image.Width, maskRow = (int)((long)y * mask.Height / height) * mask.Width;
                for (int x = 0; x < width; x++) {
                    int from = (colorRow + (int)((long)x * image.Width / width)) * 4, by = (maskRow + (int)((long)x * mask.Width / width)) * 4;
                    int alpha = (shape[by] + shape[by + 1] + shape[by + 2]) / 3;
                    if (!opaqueWhite) alpha = 255 - alpha;
                    if (alpha == 0) continue;
                    int to = (y * width + x) * 4;
                    // A partly covered pixel of the image is already darkened by its coverage.
                    for (int channel = 0; channel < 3; channel++)
                        target[to + channel] = opaqueWhite || alpha == 255 ? colors[from + channel] : (byte)Math.Min(255, colors[from + channel] * 255 / alpha);
                    target[to + 3] = (byte)alpha;
                }
            }
            return result;
        }
    }

    private static string PngUri(OfficeRasterImage image) => "data:image/png;base64," + Convert.ToBase64String(OfficePngWriter.Encode(image));

    private static ImageFrame MapFrame(SvgCanvas canvas, double x, double y, double width, double height) =>
        (canvas.Map(x, y), canvas.Map(x + width, y), canvas.Map(x, y + height));

    private static void DrawBitmap(SvgCanvas canvas, BitmapSource source, BitmapPlacement placement) {
        if (canvas.Muted) return;
        source = ResolvePalette(canvas, source, placement.Usage);
        if (!source.IsValid) {
            canvas.Omit("unreadable bitmap");
            return;
        }
        ImageFrame frame = placement.Target ?? MapFrame(canvas, placement.X, placement.Y, placement.Width, placement.Height);
        bool copies = placement.Operation == SourceCopy && placement.Opacity >= 1D && !placement.PremultipliedAlpha && placement.TransparentColor == null;
        if (!TryReadBitmapSize(source, out int width, out int height, out bool topDown, out int compression)) {
            canvas.Omit("unreadable bitmap");
            return;
        }
        int sourceX = placement.SourceX, sourceY = placement.SourceY, sourceWidth = placement.SourceWidth, sourceHeight = placement.SourceHeight;
        if (sourceWidth <= 0 || sourceHeight <= 0) (sourceX, sourceY, sourceWidth, sourceHeight) = (0, 0, width, height);
        else if (placement.FromBottom && !topDown) sourceY = height - sourceY - sourceHeight;

        if (copies) {
            string? href = compression is 4 or 5 ? CompressedBitmapUri(canvas, source, compression)
                : DecodeBitmap(canvas, source) is { } decoded ? PngUri(decoded) : null;
            if (href == null) canvas.Omit("unreadable bitmap");
            else if (ImageMarkup(href, width, height, sourceX, sourceY, sourceWidth, sourceHeight, frame, 1D) is { } element) canvas.AddElement(element);
            return;
        }

        OfficeRasterImage? raster = placement.PremultipliedAlpha ? ReadPremultipliedBitmap(canvas, source, width, height, topDown) : null;
        raster ??= DecodeBitmap(canvas, source);
        if (raster == null) {
            canvas.Omit("unreadable bitmap");
            return;
        }
        raster = Crop(raster, sourceX, sourceY, sourceWidth, sourceHeight);
        if (raster == null) return;
        MetafileBrush brush = canvas.State.Brush;
        int brushColor = brush.IsTiled ? AverageColor(canvas, brush) : brush.Color;
        switch (placement.Operation) {
            case SourceCopy:
                if (placement.TransparentColor is int key) Transform(raster, color => color == key ? (0, 0) : (color, 255));
                break;
            case SourceAnd:
            case SourcePaint:
            case SourceInvert:
            case 0x00BB0226: { // MERGEPAINT is SRCPAINT with the inverted source.
                uint operation = placement.Operation;
                if (operation == 0x00BB0226) {
                    Transform(raster, color => (~color & 0xFFFFFF, 255));
                    operation = SourcePaint;
                }
                if (canvas.Pending != null && canvas.Pending.TryCombine(canvas, operation, raster, frame)) return;
                canvas.Flush();
                canvas.Pending = new PendingBitmap(canvas, operation, raster, frame);
                return;
            }
            case 0x00330008: Transform(raster, color => (~color & 0xFFFFFF, 255)); break;         // NOTSRCCOPY
            case 0x00C000CA: Transform(raster, color => (color & brushColor, 255)); break;          // MERGECOPY
            case 0x00B8074A: Transform(raster, color => (brushColor, 255 - (color & 0xFF))); break; // Brush where the source is black
            case 0x00E20746: Transform(raster, color => (brushColor, color & 0xFF)); break;         // Brush where the source is white
            default:
                if (placement.Operation is PatternCopy or PatternInvert or 0x00000042 or 0x00FF0062 or 0x00AA0029)
                    FillByOperation(canvas, placement.X, placement.Y, placement.Width, placement.Height, placement.Operation);
                else canvas.Omit(OperationName(placement.Operation));
                return;
        }
        if (ImageMarkup(PngUri(raster), raster.Width, raster.Height, 0, 0, raster.Width, raster.Height, frame, placement.Opacity) is { } image)
            canvas.AddElement(image);
    }

    /// <summary>Replaces every pixel by a colour and an alpha worked out from its colour.</summary>
    private static void Transform(OfficeRasterImage image, Func<int, (int Color, int Alpha)> convert) {
        byte[] pixels = image.PixelBuffer;
        for (int index = 0; index < pixels.Length; index += 4) {
            (int color, int alpha) = convert(pixels[index] | pixels[index + 1] << 8 | pixels[index + 2] << 16);
            pixels[index] = (byte)color;
            pixels[index + 1] = (byte)(color >> 8);
            pixels[index + 2] = (byte)(color >> 16);
            pixels[index + 3] = (byte)alpha;
        }
    }

    private static OfficeRasterImage? Crop(OfficeRasterImage image, int left, int top, int width, int height) {
        if (left == 0 && top == 0 && width == image.Width && height == image.Height) return image;
        if (!OfficeRasterGuards.TryEnsurePixelCount(width, height, out _) || (long)width * height > 4L * image.Width * image.Height) return null;
        // Parts of the source rectangle outside the bitmap stay transparent.
        var result = new OfficeRasterImage(width, height);
        for (int y = Math.Max(0, -top); y < height && y + top < image.Height; y++) {
            int from = Math.Max(0, -left), count = Math.Min(width, image.Width - left) - from;
            if (count > 0) Buffer.BlockCopy(image.PixelBuffer, ((y + top) * image.Width + left + from) * 4, result.PixelBuffer, (y * width + from) * 4, count * 4);
        }
        return result;
    }

    private static bool TryReadBitmapSize(BitmapSource source, out int width, out int height, out bool topDown, out int compression) {
        width = height = compression = 0;
        topDown = false;
        byte[] data = source.Data;
        int headerSize = ReadInt32(data, source.InfoOffset);
        if (headerSize < 12 || headerSize > source.InfoSize || headerSize is > 12 and < 20) return false;
        if (headerSize == 12) {
            width = ReadUInt16(data, source.InfoOffset + 4);
            height = ReadInt16(data, source.InfoOffset + 6);
        } else {
            width = ReadInt32(data, source.InfoOffset + 4);
            height = ReadInt32(data, source.InfoOffset + 8);
            compression = ReadInt32(data, source.InfoOffset + 16);
        }
        // A negative height marks a top-down bitmap; int.MinValue has no positive counterpart.
        if (height == int.MinValue) return false;
        topDown = height < 0;
        height = Math.Abs(height);
        return width > 0 && height > 0;
    }

    private static string? CompressedBitmapUri(SvgCanvas canvas, BitmapSource source, int compression) =>
        ReadCompressedBitmap(canvas, source, compression, out byte[] image) == null ? null
            : "data:image/" + (compression == 4 ? "jpeg" : "png") + ";base64," + Convert.ToBase64String(image);

    private static OfficeRasterImage? ReadCompressedBitmap(SvgCanvas canvas, BitmapSource source, int compression, out byte[] image) {
        image = Array.Empty<byte>();
        if (!canvas.TryChargeBitmap(0, source.BitsSize)) return null;
        image = new byte[source.BitsSize];
        Buffer.BlockCopy(source.Data, source.BitsOffset, image, 0, source.BitsSize);
        // The SVG reader rejects the whole picture for an unreadable embedded image, so only a readable one is kept.
        OfficeImageFormat expected = compression == 4 ? OfficeImageFormat.Jpeg : OfficeImageFormat.Png;
        if (!OfficeImageReader.TryIdentifyByContent(image, null, out OfficeImageInfo? info) || info == null || info.Format != expected ||
            !OfficeRasterGuards.TryEnsurePixelCount(info.Width, info.Height, out _) ||
            !canvas.TryChargeBitmap((long)info.Width * info.Height, 0)) return null;
        // Valid chunks or markers can still carry pixel data that ends early, which later image preparation rejects.
        try {
            OfficeRasterImage? pixels;
            bool decodable = compression == 4 ? OfficeJpegCodec.TryDecode(image, canvas.CancellationToken, out pixels) : OfficePngReader.TryDecode(image, canvas.CancellationToken, out pixels);
            return decodable ? pixels : null;
        } catch (Exception exception) when (exception is NotSupportedException or InvalidOperationException or InvalidDataException) {
            return null;
        }
    }

    private static OfficeRasterImage? DecodeBitmap(SvgCanvas canvas, BitmapSource source) {
        if (!TryReadBitmapSize(source, out int width, out int height, out _, out int compression)) return null;
        if (compression is 4 or 5) return ReadCompressedBitmap(canvas, source, compression, out _);
        // The BMP reader refuses a larger bitmap from its header, so that costs nothing.
        if (!canvas.TryChargeBitmap(0, source.BitsSize) || OfficeRasterGuards.TryEnsurePixelCount(width, height, out int pixels) &&
            !canvas.TryChargeBitmap(pixels, source.InfoSize)) return null;
        var bitmap = new byte[14 + source.InfoSize + source.BitsSize];
        bitmap[0] = (byte)'B';
        bitmap[1] = (byte)'M';
        WriteInt32(bitmap, 2, bitmap.Length);
        WriteInt32(bitmap, 10, 14 + source.InfoSize);
        Buffer.BlockCopy(source.Data, source.InfoOffset, bitmap, 14, source.InfoSize);
        Buffer.BlockCopy(source.Data, source.BitsOffset, bitmap, 14 + source.InfoSize, source.BitsSize);
        // The bitmap is decoded here and carried as PNG, so a variant the drawing pipeline cannot read is left out
        // of the picture instead of failing the whole document.
        return OfficeBmpReader.TryDecode(bitmap, canvas.CancellationToken, out OfficeRasterImage? decoded) ? decoded : null;
    }

    /// <summary>Reads a 32-bit bitmap whose colours are already multiplied by the alpha in the fourth byte.</summary>
    private static OfficeRasterImage? ReadPremultipliedBitmap(SvgCanvas canvas, BitmapSource source, int width, int height, bool topDown) {
        if (ReadInt32(source.Data, source.InfoOffset) < 40 || ReadUInt16(source.Data, source.InfoOffset + 14) != 32 ||
            !OfficeRasterGuards.TryEnsurePixelCount(width, height, out int pixels) || (long)pixels * 4 > source.BitsSize ||
            !canvas.TryChargeBitmap(pixels, source.BitsSize)) return null;
        return ReadBgra(source.Data, source.BitsOffset, width * 4, width, height, topDown, alpha: true, premultiplied: true);
    }

    private static OfficeRasterImage ReadBgra(byte[] data, int offset, int stride, int width, int height, bool topDown, bool alpha, bool premultiplied) {
        var image = new OfficeRasterImage(width, height);
        byte[] target = image.PixelBuffer;
        for (int y = 0; y < height; y++) {
            int from = offset + (topDown ? y : height - 1 - y) * stride, to = y * width * 4;
            for (int x = 0; x < width; x++, from += 4, to += 4) {
                int opacity = alpha ? data[from + 3] : 255;
                if (opacity == 0) continue;
                for (int channel = 0; channel < 3; channel++) {
                    int value = data[from + 2 - channel];
                    target[to + channel] = (byte)(premultiplied ? Math.Min(255, value * 255 / opacity) : value);
                }
                target[to + 3] = (byte)opacity;
            }
        }
        return image;
    }

    /// <summary>The position attributes and the transform that place an element into a frame, turned and mirrored as the frame is.</summary>
    private static (string Position, string Transform)? PlaceMarkup(ImageFrame frame) {
        (double x0, double y0) = frame.Origin;
        (double xu, double yu) = frame.Right;
        (double xv, double yv) = frame.Down;
        if (Math.Abs(yu - y0) > 1e-6 || Math.Abs(xv - x0) > 1e-6) {
            // A rotated destination (a quarter turn or any other angle) maps the unit square through the full transform,
            // so the bitmap keeps its orientation instead of being mirrored into the rotated box.
            double determinant = (xu - x0) * (yv - y0) - (yu - y0) * (xv - x0);
            if (Math.Abs(determinant) < 1e-12) return null;
            // The image carries the device size of each edge, so the matrix holds only unit-length edge directions:
            // the SVG reader bounds transform coefficients, which a scaled unit square would exceed.
            double edgeWidth = Math.Sqrt((xu - x0) * (xu - x0) + (yu - y0) * (yu - y0));
            double edgeHeight = Math.Sqrt((xv - x0) * (xv - x0) + (yv - y0) * (yv - y0));
            return (Position(0, 0, edgeWidth, edgeHeight), " transform=\"matrix(" + Direction((xu - x0) / edgeWidth) + " " + Direction((yu - y0) / edgeWidth) + " " +
                Direction((xv - x0) / edgeHeight) + " " + Direction((yv - y0) / edgeHeight) + " " + Number(x0) + " " + Number(y0) + ")\"");
        }

        double left = Math.Min(x0, xu), right = Math.Max(x0, xu), top = Math.Min(y0, yv), bottom = Math.Max(y0, yv);
        if (right - left < 0.001D || bottom - top < 0.001D) return null;
        bool flipX = xu < x0, flipY = yv < y0;
        return (Position(left, top, right - left, bottom - top), flipX || flipY
            ? " transform=\"translate(" + Number(flipX ? left + right : 0) + " " + Number(flipY ? top + bottom : 0) +
              ") scale(" + (flipX ? "-1" : "1") + " " + (flipY ? "-1" : "1") + ")\""
            : string.Empty);

        static string Position(double x, double y, double width, double height) =>
            " x=\"" + Number(x) + "\" y=\"" + Number(y) + "\" width=\"" + Number(width) + "\" height=\"" + Number(height) + "\"";
    }

    /// <summary>The markup that draws part of an image into a frame.</summary>
    private static string? ImageMarkup(string href, int width, int height, double sourceX, double sourceY, double sourceWidth, double sourceHeight,
        ImageFrame frame, double opacity) {
        if (PlaceMarkup(frame) is not { } place) return null;
        string look = " preserveAspectRatio=\"none\"" + OpacityAttribute("opacity", opacity) + place.Transform;
        return sourceX == 0 && sourceY == 0 && sourceWidth == width && sourceHeight == height
            ? "<image" + place.Position + look + " href=\"" + href + "\"/>"
            : "<svg" + place.Position + " viewBox=\"" + Number(sourceX) + " " + Number(sourceY) + " " + Number(sourceWidth) + " " + Number(sourceHeight) + "\"" + look +
                "><image width=\"" + Number(width) + "\" height=\"" + Number(height) + "\" preserveAspectRatio=\"none\" href=\"" + href + "\"/></svg>";
    }
}
