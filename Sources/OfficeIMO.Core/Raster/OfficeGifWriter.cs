using System.Text;

namespace OfficeIMO.Drawing;

/// <summary>Writes GIF89a still images and animations from RGBA images.</summary>
/// <remarks>
/// Animation frames store only the rectangle that changes, with unchanged pixels transparent. A frame whose successor makes
/// pixels transparent again is cleared after display. Colors that fit one palette are shared by all frames without loss.
/// </remarks>
internal static class OfficeGifWriter {
    private const int MaximumDelay = ushort.MaxValue;
    private static readonly OfficeRasterFrameRectangle Unchanged = new OfficeRasterFrameRectangle(0, 0, 1, 1);

    internal static void EncodeTo(OfficeRasterImage image, Stream destination, OfficeGifEncodeOptions options, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(image);
        Validate(image, options);
        var encoder = new Encoder(destination, options, cancellationToken);
        bool transparent = HasTransparency(image, cancellationToken);
        OfficeColorHistogram colors = encoder.CountPainted(image, null, default, FullFrame(image));
        encoder.WriteHeader(image, colors, transparent);
        encoder.WriteFrame(image, null, default, FullFrame(image), colors, delay: 0, clearAfterDisplay: false, animated: false);
        encoder.WriteTrailer();
    }

    internal static void EncodeAnimationTo(OfficeRasterFrames frames, Stream destination, OfficeGifEncodeOptions options, CancellationToken cancellationToken) {
        OfficeRasterImage first = frames[0].Image;
        Validate(first, options);
        int[] delays = CreateDelays(frames);
        if (frames.PlayCount > ushort.MaxValue + 1) {
            throw new ArgumentException("GIF stores at most 65,536 plays. Use zero to repeat forever.", nameof(frames));
        }
        var encoder = new Encoder(destination, options, cancellationToken);
        OfficeColorHistogram? shared = encoder.CountShared(frames);
        OfficeRasterImage? previous = null;
        OfficeRasterFrameRectangle cleared = default;
        for (int index = 0; index < frames.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            OfficeRasterImage image = frames[index].Image;
            OfficeRasterFrameRectangle area = previous == null ? FullFrame(image) : FindChanged(image, previous, cleared, cancellationToken);
            // A repeating animation continues with its first frame, whose transparent pixels do not erase the last one.
            OfficeRasterFrameRectangle removed = index + 1 < frames.Count || frames.PlayCount != 1
                ? FindRemoved(image, frames[(index + 1) % frames.Count].Image, cancellationToken)
                : default;
            area = area.Union(removed);
            if (area.IsEmpty) area = Unchanged;
            OfficeColorHistogram colors = previous == null && shared != null ? shared : encoder.CountPainted(image, previous, cleared, area);
            if (previous == null) {
                encoder.WriteHeader(image, colors, transparent: true);
                encoder.WriteLoop(frames.PlayCount);
            }
            encoder.WriteFrame(image, previous, cleared, area, colors, delays[index], clearAfterDisplay: !removed.IsEmpty, animated: true);
            previous = image;
            cleared = removed.IsEmpty ? default : area;
        }
        encoder.WriteTrailer();
    }

    private static void Validate(OfficeRasterImage image, OfficeGifEncodeOptions options) {
        if (options.MaxColors < 2 || options.MaxColors > 256) {
            throw new ArgumentOutOfRangeException(nameof(options), "GIF MaxColors must be from 2 through 256.");
        }
        if (image.Width > OfficeRasterImageEncoder.GifMaximumDimension || image.Height > OfficeRasterImageEncoder.GifMaximumDimension) {
            throw new ArgumentOutOfRangeException(nameof(image), "GIF width and height cannot exceed 65,535 pixels.");
        }
    }

    /// <summary>Converts durations to hundredths of a second, carrying the rounding error so the total time stays right.</summary>
    private static int[] CreateDelays(OfficeRasterFrames frames) {
        const long ticksPerUnit = TimeSpan.TicksPerMillisecond * 10L;
        var delays = new int[frames.Count];
        long elapsed = 0L, written = 0L;
        for (int index = 0; index < delays.Length; index++) {
            long ticks = frames[index].Duration.Ticks;
            if (ticks > (MaximumDelay + 0L) * ticksPerUnit) {
                throw new ArgumentException("GIF frames can be shown for at most 655.35 seconds.", nameof(frames));
            }
            elapsed += ticks;
            long delay = ticks == 0L ? 0L : (elapsed + ticksPerUnit / 2L) / ticksPerUnit - written;
            // Browsers show frames with a delay of 0 or 1 far longer, so a longer duration must not round down to those.
            if (ticks > 0L) delay = Math.Min(MaximumDelay, Math.Max(ticks > ticksPerUnit ? 2L : 1L, delay));
            written += delay;
            delays[index] = (int)delay;
        }
        return delays;
    }

    private static OfficeRasterFrameRectangle FullFrame(OfficeRasterImage image) => new OfficeRasterFrameRectangle(0, 0, image.Width, image.Height);

    /// <summary>The stored color of a pixel: zero when transparent, otherwise 0x1RRGGBB.</summary>
    private static int StoredColor(byte[] pixels, int offset) =>
        pixels[offset + 3] < 128 ? 0 : 0x1000000 | pixels[offset] << 16 | pixels[offset + 1] << 8 | pixels[offset + 2];

    /// <summary>What the viewer shows before the frame: the previous image, or nothing where it was cleared.</summary>
    private static int ShownColor(OfficeRasterImage? previous, OfficeRasterFrameRectangle cleared, int x, int y) =>
        previous == null || cleared.Contains(x, y) ? 0 : StoredColor(previous.PixelBuffer, (y * previous.Width + x) * 4);

    private static bool HasTransparency(OfficeRasterImage image, CancellationToken cancellationToken) {
        byte[] pixels = image.PixelBuffer;
        for (int offset = 3; offset < pixels.Length; offset += 4) {
            if ((offset & 0xFFFF) == 3) cancellationToken.ThrowIfCancellationRequested();
            if (pixels[offset] < 128) return true;
        }
        return false;
    }

    private static OfficeRasterFrameRectangle FindChanged(OfficeRasterImage image, OfficeRasterImage previous, OfficeRasterFrameRectangle cleared,
        CancellationToken cancellationToken) {
        var bounds = new OfficeRasterFrameBounds();
        for (int y = 0; y < image.Height; y++) {
            cancellationToken.ThrowIfCancellationRequested();
            if ((cleared.IsEmpty || y < cleared.Y || y >= cleared.Bottom) && image.GetPixelRow(y).SequenceEqual(previous.GetPixelRow(y))) continue;
            int offset = y * image.Width * 4;
            for (int x = 0; x < image.Width; x++, offset += 4) {
                if (StoredColor(image.PixelBuffer, offset) != ShownColor(previous, cleared, x, y)) bounds.Include(x, y);
            }
        }
        return bounds.ToRectangle();
    }

    /// <summary>Finds visible pixels that the next frame makes transparent. GIF frames cannot erase, so this frame has to be cleared.</summary>
    private static OfficeRasterFrameRectangle FindRemoved(OfficeRasterImage image, OfficeRasterImage next, CancellationToken cancellationToken) {
        var bounds = new OfficeRasterFrameBounds();
        byte[] current = image.PixelBuffer, following = next.PixelBuffer;
        for (int y = 0; y < image.Height; y++) {
            cancellationToken.ThrowIfCancellationRequested();
            int offset = y * image.Width * 4 + 3;
            for (int x = 0; x < image.Width; x++, offset += 4) {
                if (following[offset] < 128 && current[offset] >= 128) bounds.Include(x, y);
            }
        }
        return bounds.ToRectangle();
    }

    private sealed class Encoder {
        private readonly Stream _destination;
        private readonly OfficeGifEncodeOptions _options;
        private readonly CancellationToken _cancellationToken;
        private OfficeColorHistogram _globalColors = null!;
        private Palette _global = null!;
        private bool _reserveTransparent;

        internal Encoder(Stream destination, OfficeGifEncodeOptions options, CancellationToken cancellationToken) {
            _destination = destination;
            _options = options;
            _cancellationToken = cancellationToken;
        }

        /// <summary>Counts the colors of all frames, or returns null when they do not fit one palette.</summary>
        internal OfficeColorHistogram? CountShared(OfficeRasterFrames frames) {
            var colors = new OfficeColorHistogram();
            for (int index = 0; index < frames.Count; index++) {
                OfficeRasterImage image = frames[index].Image;
                for (int y = 0; y < image.Height; y++) {
                    _cancellationToken.ThrowIfCancellationRequested();
                    if (index > 0 && image.GetPixelRow(y).SequenceEqual(frames[index - 1].Image.GetPixelRow(y))) continue;
                    Count(colors, image, null, default, new OfficeRasterFrameRectangle(0, y, image.Width, 1));
                    if (!colors.IsExact || colors.Count > _options.MaxColors - 1) return null;
                }
            }
            return colors;
        }

        /// <summary>Counts the colors a frame paints inside its rectangle.</summary>
        internal OfficeColorHistogram CountPainted(OfficeRasterImage image, OfficeRasterImage? previous, OfficeRasterFrameRectangle cleared,
            OfficeRasterFrameRectangle area) {
            var colors = new OfficeColorHistogram();
            Count(colors, image, previous, cleared, area);
            return colors;
        }

        private void Count(OfficeColorHistogram colors, OfficeRasterImage image, OfficeRasterImage? previous, OfficeRasterFrameRectangle cleared,
            OfficeRasterFrameRectangle area) {
            byte[] pixels = image.PixelBuffer;
            for (int y = area.Y; y < area.Bottom; y++) {
                _cancellationToken.ThrowIfCancellationRequested();
                int offset = (y * image.Width + area.X) * 4;
                int run = 0, runColor = 0;
                for (int x = area.X; x < area.Right; x++, offset += 4) {
                    int color = StoredColor(pixels, offset);
                    if (color == 0 || previous != null && color == ShownColor(previous, cleared, x, y)) continue;
                    if (color == runColor) {
                        run++;
                        continue;
                    }
                    if (run > 0) colors.Add(runColor & 0xFFFFFF, run);
                    runColor = color;
                    run = 1;
                }
                if (run > 0) colors.Add(runColor & 0xFFFFFF, run);
            }
        }

        internal void WriteHeader(OfficeRasterImage image, OfficeColorHistogram colors, bool transparent) {
            _reserveTransparent = transparent;
            _globalColors = colors;
            _global = CreatePalette(colors);
            WriteAscii("GIF89a");
            WriteUInt16(image.Width);
            WriteUInt16(image.Height);
            _destination.WriteByte((byte)(0xF0 | _global.Bits - 1));
            // Pointing the background at the transparent entry makes every reader start from, and clear to, an empty canvas.
            _destination.WriteByte((byte)Math.Max(0, _global.TransparentIndex));
            _destination.WriteByte(0);
            WriteColorTable(_global);
        }

        internal void WriteLoop(int playCount) {
            if (playCount == 1) return;
            _destination.WriteByte(0x21);
            _destination.WriteByte(0xFF);
            _destination.WriteByte(11);
            WriteAscii("NETSCAPE2.0");
            _destination.WriteByte(3);
            _destination.WriteByte(1);
            // The extension counts repeats after the first play, with zero for endless.
            WriteUInt16(playCount == 0 ? 0 : playCount - 1);
            _destination.WriteByte(0);
        }

        internal void WriteTrailer() => _destination.WriteByte(0x3B);

        internal void WriteFrame(OfficeRasterImage image, OfficeRasterImage? previous, OfficeRasterFrameRectangle cleared, OfficeRasterFrameRectangle area,
            OfficeColorHistogram colors, int delay, bool clearAfterDisplay, bool animated) {
            Palette palette = ReferenceEquals(colors, _globalColors) || _global.IsExact && colors.IsSubsetOf(_globalColors) ? _global : CreatePalette(colors);
            if (animated || palette.TransparentIndex >= 0) {
                _destination.WriteByte(0x21);
                _destination.WriteByte(0xF9);
                _destination.WriteByte(4);
                _destination.WriteByte((byte)((animated ? clearAfterDisplay ? 2 << 2 : 1 << 2 : 0) | (palette.TransparentIndex >= 0 ? 1 : 0)));
                WriteUInt16(delay);
                _destination.WriteByte((byte)Math.Max(0, palette.TransparentIndex));
                _destination.WriteByte(0);
            }
            _destination.WriteByte(0x2C);
            WriteUInt16(area.X);
            WriteUInt16(area.Y);
            WriteUInt16(area.Width);
            WriteUInt16(area.Height);
            bool local = !ReferenceEquals(palette, _global);
            _destination.WriteByte((byte)(local ? 0x80 | palette.Bits - 1 : 0));
            if (local) WriteColorTable(palette);
            WritePixels(image, previous, cleared, area, palette);
        }

        private void WritePixels(OfficeRasterImage image, OfficeRasterImage? previous, OfficeRasterFrameRectangle cleared, OfficeRasterFrameRectangle area,
            Palette palette) {
            byte[] pixels = image.PixelBuffer;
            var lzw = new OfficeGifLzwEncoder(_destination, Math.Max(2, palette.Bits));
            var row = new byte[area.Width];
            bool dither = _options.Dither && !palette.IsExact;
            // Errors are kept in sixteenths, with one spare pixel at both ends.
            int[] errors = dither ? new int[(area.Width + 2) * 3] : Array.Empty<int>();
            int[] nextErrors = dither ? new int[errors.Length] : Array.Empty<int>();
            for (int y = area.Y; y < area.Bottom; y++) {
                _cancellationToken.ThrowIfCancellationRequested();
                int step = dither && ((y - area.Y) & 1) != 0 ? -1 : 1;
                int column = step > 0 ? 0 : area.Width - 1;
                for (int count = 0; count < area.Width; count++, column += step) {
                    int offset = (y * image.Width + area.X + column) * 4;
                    int color = StoredColor(pixels, offset);
                    if (color == 0 || previous != null && color == ShownColor(previous, cleared, area.X + column, y)) {
                        row[column] = (byte)palette.TransparentIndex;
                        continue;
                    }
                    int red = pixels[offset], green = pixels[offset + 1], blue = pixels[offset + 2];
                    if (!dither) {
                        row[column] = (byte)palette.Map.Find(red, green, blue);
                        continue;
                    }
                    int error = (column + 1) * 3;
                    red = Adjust(red, errors[error]);
                    green = Adjust(green, errors[error + 1]);
                    blue = Adjust(blue, errors[error + 2]);
                    int entry = palette.Map.Find(red, green, blue);
                    row[column] = (byte)entry;
                    int stored = palette.Colors[entry];
                    Spread(errors, nextErrors, error, step * 3, red - (stored >> 16));
                    Spread(errors, nextErrors, error + 1, step * 3, green - ((stored >> 8) & 255));
                    Spread(errors, nextErrors, error + 2, step * 3, blue - (stored & 255));
                }
                lzw.Write(row);
                if (!dither) continue;
                int[] finished = errors;
                errors = nextErrors;
                nextErrors = finished;
                Array.Clear(nextErrors, 0, nextErrors.Length);
            }
            lzw.Finish();
        }

        private static int Adjust(int value, int error) {
            value += (error + (error >= 0 ? 8 : -8)) / 16;
            return value < 0 ? 0 : value > 255 ? 255 : value;
        }

        // Floyd-Steinberg weights: 7/16 ahead, and 3/16, 5/16 and 1/16 on the next row.
        private static void Spread(int[] errors, int[] nextErrors, int offset, int ahead, int error) {
            errors[offset + ahead] += error * 7;
            nextErrors[offset - ahead] += error * 3;
            nextErrors[offset] += error * 5;
            nextErrors[offset + ahead] += error;
        }

        private Palette CreatePalette(OfficeColorHistogram colors) =>
            new Palette(colors.CreatePalette(_options.MaxColors - (_reserveTransparent ? 1 : 0), out bool exact, _cancellationToken), exact, _reserveTransparent);

        private void WriteColorTable(Palette palette) {
            var table = new byte[3 << palette.Bits];
            for (int index = 0; index < palette.Colors.Length; index++) {
                table[index * 3] = (byte)(palette.Colors[index] >> 16);
                table[index * 3 + 1] = (byte)(palette.Colors[index] >> 8);
                table[index * 3 + 2] = (byte)palette.Colors[index];
            }
            _destination.Write(table, 0, table.Length);
        }

        private void WriteAscii(string text) {
            byte[] bytes = Encoding.ASCII.GetBytes(text);
            _destination.Write(bytes, 0, bytes.Length);
        }

        private void WriteUInt16(int value) {
            _destination.WriteByte((byte)value);
            _destination.WriteByte((byte)(value >> 8));
        }
    }

    private sealed class Palette {
        internal Palette(int[] colors, bool exact, bool reserveTransparent) {
            Colors = colors;
            IsExact = exact;
            Map = new OfficePaletteMap(colors);
            TransparentIndex = reserveTransparent ? colors.Length : -1;
            int entries = colors.Length + (reserveTransparent ? 1 : 0);
            Bits = 1;
            while (1 << Bits < entries) Bits++;
        }

        internal int[] Colors { get; }
        internal bool IsExact { get; }
        internal OfficePaletteMap Map { get; }
        internal int TransparentIndex { get; }
        internal int Bits { get; }
    }
}

/// <summary>Writes one GIF image-data block with variable-width LZW codes.</summary>
internal sealed class OfficeGifLzwEncoder {
    private const int MaximumCodes = 4096;
    private const int TableMask = 16383;
    private readonly Stream _destination;
    private readonly int _minimumCodeSize;
    private readonly int[] _keys = new int[TableMask + 1];
    private readonly short[] _codes = new short[TableMask + 1];
    private readonly byte[] _block = new byte[256];
    private int _blockLength;
    private int _codeSize;
    private int _nextCode;
    private int _prefix = -1;
    private uint _bits;
    private int _bitCount;

    internal OfficeGifLzwEncoder(Stream destination, int minimumCodeSize) {
        _destination = destination;
        _minimumCodeSize = minimumCodeSize;
        destination.WriteByte((byte)minimumCodeSize);
        _codeSize = minimumCodeSize + 1;
        WriteCode(1 << minimumCodeSize);
        ResetTable();
    }

    internal void Write(byte[] indices) {
        foreach (byte index in indices) {
            if (_prefix < 0) {
                _prefix = index;
                continue;
            }
            int key = (_prefix << 8 | index) + 1;
            int slot = (int)(((uint)key * 2654435761U) >> 18) & TableMask;
            while (_keys[slot] != 0 && _keys[slot] != key) slot = (slot + 1) & TableMask;
            if (_keys[slot] != 0) {
                _prefix = _codes[slot];
                continue;
            }
            WriteCode(_prefix);
            if (_nextCode == MaximumCodes) {
                WriteCode(1 << _minimumCodeSize);
                ResetTable();
            } else {
                _keys[slot] = key;
                _codes[slot] = (short)_nextCode;
                AdvanceCode();
            }
            _prefix = index;
        }
    }

    internal void Finish() {
        if (_prefix >= 0) {
            WriteCode(_prefix);
            // Readers add an entry for this code as well, which can widen the end code.
            if (_nextCode < MaximumCodes) AdvanceCode();
        }
        WriteCode((1 << _minimumCodeSize) + 1);
        if (_bitCount > 0) WriteByte((byte)_bits);
        FlushBlock();
        _destination.WriteByte(0);
    }

    // Readers build each entry one code later than this encoder, so the width grows after the first entry that needs it.
    private void AdvanceCode() {
        if (_nextCode == 1 << _codeSize && _codeSize < 12) _codeSize++;
        _nextCode++;
    }

    private void ResetTable() {
        Array.Clear(_keys, 0, _keys.Length);
        _codeSize = _minimumCodeSize + 1;
        _nextCode = (1 << _minimumCodeSize) + 2;
    }

    private void WriteCode(int code) {
        _bits |= (uint)code << _bitCount;
        _bitCount += _codeSize;
        while (_bitCount >= 8) {
            WriteByte((byte)_bits);
            _bits >>= 8;
            _bitCount -= 8;
        }
    }

    private void WriteByte(byte value) {
        _block[++_blockLength] = value;
        if (_blockLength == 255) FlushBlock();
    }

    private void FlushBlock() {
        if (_blockLength == 0) return;
        _block[0] = (byte)_blockLength;
        _destination.Write(_block, 0, _blockLength + 1);
        _blockLength = 0;
    }
}
