namespace OfficeIMO.Drawing;

internal static partial class OfficeWebpCodec {
    private const int MaximumWebpDuration = 0xFFFFFF;

    /// <summary>
    /// Composes animation frames up to <paramref name="frameIndex"/>. With <paramref name="sequence"/>, every composed canvas is
    /// kept in it; otherwise only the last one is returned.
    /// </summary>
    /// <remarks>
    /// The canvas starts, and is cleared to, transparent. The background color of the file is only a hint and is reported by inspection.
    /// </remarks>
    internal static bool TryDecodeAnimation(byte[] bytes, OfficeRasterContainerInfo container, int frameIndex, OfficeRasterImage[]? sequence,
        long retainedManagedBytes, CancellationToken cancellationToken, out OfficeRasterImage? image) {
        image = null;
        long canvasBytes = checked((long)container.CanvasWidth * container.CanvasHeight * 4L + 64L);
        long retained = checked(retainedManagedBytes + bytes.LongLength + container.Count * 128L + canvasBytes);
        if (retained > OfficeRasterGuards.MaxDecodedBytes) return false;
        try {
            var canvas = new OfficeRasterImage(container.CanvasWidth, container.CanvasHeight);
            int index = 0;
            int cursor = 12;
            while (cursor <= bytes.Length - 8 && index <= frameIndex) {
                cancellationToken.ThrowIfCancellationRequested();
                int length = ReadUInt32(bytes, cursor + 4);
                int data = cursor + 8;
                if (length > bytes.Length - data) return false;
                if (HasAscii(bytes, cursor, "ANMF")) {
                    OfficeRasterFrameInfo frame = container.Frames[index];
                    if (index > 0 && container.Frames[index - 1].Disposal == OfficeRasterFrameDisposal.Background) {
                        OfficeApngDecoder.Clear(canvas, container.Frames[index - 1], cancellationToken);
                    }
                    if (!TryDecodeAnimationFrame(bytes, data + 16, length - 16, frame.Width, frame.Height, retained, cancellationToken,
                            out byte[]? pixels) || pixels == null) return false;
                    OfficeApngDecoder.Composite(canvas, OfficeRasterImage.FromOwnedRgba32(frame.Width, frame.Height, pixels), frame, cancellationToken);
                    if (sequence != null) {
                        if (index == frameIndex) {
                            sequence[index] = canvas;
                        } else {
                            retained = checked(retained + canvasBytes);
                            if (retained > OfficeRasterGuards.MaxDecodedBytes) return false;
                            sequence[index] = canvas.Clone();
                        }
                    }
                    index++;
                }
                cursor = checked(data + length + (length & 1));
            }
            if (index != frameIndex + 1) return false;
            image = canvas;
            return true;
        } catch (Exception exception) when (
            exception is ArgumentException || exception is FormatException || exception is OverflowException ||
            exception is OutOfMemoryException) {
            return false;
        }
    }

    /// <summary>Decodes the image chunks of one animation frame. The chunks were already checked by container inspection.</summary>
    internal static bool TryDecodeAnimationFrame(byte[] bytes, int offset, int length, int expectedWidth, int expectedHeight,
        long retainedManagedBytes, CancellationToken cancellationToken, out byte[]? pixels) {
        try {
            return TryDecodeAnimationFrameChunks(bytes, offset, length, expectedWidth, expectedHeight, retainedManagedBytes, cancellationToken, out pixels);
        } catch (Exception exception) when (
            exception is ArgumentException || exception is FormatException || exception is OverflowException ||
            exception is IndexOutOfRangeException) {
            pixels = null;
            return false;
        }
    }

    private static bool TryDecodeAnimationFrameChunks(byte[] bytes, int offset, int length, int expectedWidth, int expectedHeight,
        long retainedManagedBytes, CancellationToken cancellationToken, out byte[]? pixels) {
        pixels = null;
        int end = checked(offset + length);
        int alphaOffset = 0, alphaLength = 0;
        for (int cursor = offset; cursor <= end - 8;) {
            int chunkLength = ReadUInt32(bytes, cursor + 4);
            int data = cursor + 8;
            if (chunkLength > end - data) return false;
            if (HasAscii(bytes, cursor, "ALPH")) {
                alphaOffset = data;
                alphaLength = chunkLength;
            } else if (HasAscii(bytes, cursor, "VP8L")) {
                if (chunkLength < 5 || bytes[data] != 0x2F) return false;
                var reader = new LsbBitReader(bytes, data + 1, chunkLength - 1);
                if (reader.ReadBits(14) + 1 != expectedWidth || reader.ReadBits(14) + 1 != expectedHeight) return false;
                reader.ReadBits(1);
                if (reader.ReadBits(3) != 0) return false;
                var budget = new Vp8lAllocationBudget();
                return budget.TryReserveBytes(retainedManagedBytes) &&
                       TryDecodeVp8lArgb(reader, expectedWidth, expectedHeight, budget, cancellationToken, writeRgba: true, out _, out pixels);
            } else if (HasAscii(bytes, cursor, "VP8 ")) {
                if (!OfficeVp8Decoder.TryDecode(new OfficeByteView(bytes).Slice(data, chunkLength), cancellationToken, retainedManagedBytes,
                        out byte[] rgba, out int width, out int height) || width != expectedWidth || height != expectedHeight) return false;
                if (alphaLength > 0 && !TryApplyVp8Alpha(bytes, alphaOffset, alphaLength, width, height, rgba,
                        checked(retainedManagedBytes + rgba.LongLength + 24L), cancellationToken)) return false;
                pixels = rgba;
                return true;
            }
            cursor = checked(data + chunkLength + (chunkLength & 1));
        }
        return false;
    }

    /// <summary>Encodes frames of equal size as an animated WebP file.</summary>
    /// <remarks>Each frame stores only the rectangle that changes and replaces it on the canvas.</remarks>
    internal static byte[] EncodeAnimation(OfficeRasterFrames frames, OfficeWebpEncodeOptions options, OfficeImageExportEncodingBudget budget,
        CancellationToken cancellationToken) {
        ValidateWebpOptions(options);
        OfficeRasterImage first = frames[0].Image;
        int maximumDimension = options.Mode == OfficeWebpEncodingMode.Lossy ? 16383 : OfficeRasterImageEncoder.WebpMaximumDimension;
        if (first.Width > maximumDimension || first.Height > maximumDimension) {
            throw new ArgumentOutOfRangeException(nameof(frames), "WebP width and height cannot exceed " + maximumDimension + " pixels in this mode.");
        }
        if (frames.PlayCount > ushort.MaxValue) {
            throw new ArgumentException("WebP stores at most 65,535 plays. Use zero to repeat forever.", nameof(frames));
        }
        int[] durations = CreateWebpDurations(frames);
        byte[]? exif = null;
        if (options.WritePhysicalResolution) {
            ValidateDpi(options.DpiX, nameof(options.DpiX));
            ValidateDpi(options.DpiY, nameof(options.DpiY));
            exif = CreateResolutionExif(first.Width, first.Height, options.DpiX, options.DpiY);
        }

        long callerRetained = options.RetainedManagedBytes;
        using var output = new OfficeImageExportEncodingMemoryStream(budget, cancellationToken, checked(callerRetained + first.PixelBuffer.LongLength + 24L));
        try {
            var header = new byte[30];
            WriteAscii(header, 0, "RIFF");
            WriteAscii(header, 8, "WEBP");
            WriteAscii(header, 12, "VP8X");
            WriteUInt32(header, 16, 10);
            WriteUInt24(header, 24, first.Width - 1);
            WriteUInt24(header, 27, first.Height - 1);
            output.Write(header, 0, header.Length);
            if (options.ColorProfile is { } profile) WriteLossyWebpChunk(output, "ICCP", profile, cancellationToken);
            var animation = new byte[14];
            WriteAscii(animation, 0, "ANIM");
            WriteUInt32(animation, 4, 6);
            WriteUInt16(animation, 12, frames.PlayCount);
            output.Write(animation, 0, animation.Length);

            bool hasAlpha = false;
            for (int index = 0; index < frames.Count; index++) {
                cancellationToken.ThrowIfCancellationRequested();
                OfficeRasterImage image = frames[index].Image;
                OfficeRasterFrameRectangle area = index == 0
                    ? new OfficeRasterFrameRectangle(0, 0, image.Width, image.Height)
                    : FindChangedArea(image, frames[index - 1].Image, cancellationToken);
                // A frame that repeats the previous one still needs an image. One transparent pixel leaves the canvas as it is.
                bool repeated = area.IsEmpty;
                if (repeated) area = new OfficeRasterFrameRectangle(0, 0, 1, 1);
                else if (options.Mode == OfficeWebpEncodingMode.Lossy) area = CoverBlocks(area, image);
                OfficeRasterImage tile = repeated ? new OfficeRasterImage(1, 1)
                    : area.Width == image.Width && area.Height == image.Height ? image : Crop(image, area);
                bool blend = repeated;
                if (index > 0 && !repeated && options.Mode == OfficeWebpEncodingMode.Lossless) {
                    OfficeRasterImage? overlay = CreateOverlay(image, frames[index - 1].Image, area, cancellationToken);
                    if (overlay != null) {
                        tile = overlay;
                        blend = true;
                    }
                }
                byte[] encoded = Encode(tile, new OfficeWebpEncodeOptions {
                    Mode = repeated ? OfficeWebpEncodingMode.Lossless : options.Mode,
                    Effort = options.Effort,
                    Quality = options.Quality,
                    RetainedManagedBytes = checked(callerRetained + output.Capacity + (ReferenceEquals(tile, image) ? 0L : image.PixelBuffer.LongLength))
                }, cancellationToken);
                hasAlpha |= WriteAnimationFrame(output, encoded, area, durations[index], blend);
            }
            if (exif != null) {
                var chunk = new byte[8 + exif.Length + (exif.Length & 1)];
                WriteAscii(chunk, 0, "EXIF");
                WriteUInt32(chunk, 4, exif.Length);
                Buffer.BlockCopy(exif, 0, chunk, 8, exif.Length);
                output.Write(chunk, 0, chunk.Length);
            }
            byte[] file = output.ToBoundedArray();
            WriteUInt32(file, 4, file.Length - 8);
            file[20] = (byte)(0x02 | (hasAlpha ? 0x10 : 0) | (exif != null ? 0x08 : 0) | (options.ColorProfile != null ? 0x20 : 0));
            return file;
        } catch {
            output.ReleaseReservation();
            throw;
        }
    }

    /// <summary>Moves the image chunks of a still file into an animation frame. Returns whether they carry alpha.</summary>
    private static bool WriteAnimationFrame(Stream output, byte[] still, OfficeRasterFrameRectangle area, int duration, bool blend) {
        int start = HasAscii(still, 12, "VP8X") ? 30 : 12;
        var header = new byte[24];
        WriteAscii(header, 0, "ANMF");
        WriteUInt32(header, 4, checked(16 + still.Length - start));
        WriteUInt24(header, 8, area.X / 2);
        WriteUInt24(header, 11, area.Y / 2);
        WriteUInt24(header, 14, area.Width - 1);
        WriteUInt24(header, 17, area.Height - 1);
        WriteUInt24(header, 20, duration);
        header[23] = (byte)(blend ? 0 : 2);
        output.Write(header, 0, header.Length);
        output.Write(still, start, still.Length - start);
        // The lossless header ends with 14-bit sizes and the alpha bit.
        return HasAscii(still, start, "ALPH") || HasAscii(still, start, "VP8L") && (still[start + 12] & 0x10) != 0;
    }

    /// <summary>Converts durations to milliseconds, carrying the rounding error so the total time stays right.</summary>
    private static int[] CreateWebpDurations(OfficeRasterFrames frames) {
        var durations = new int[frames.Count];
        long elapsed = 0L, written = 0L;
        for (int index = 0; index < durations.Length; index++) {
            long ticks = frames[index].Duration.Ticks;
            if (ticks > MaximumWebpDuration * TimeSpan.TicksPerMillisecond) {
                throw new ArgumentException("WebP frames can be shown for at most 16,777.215 seconds.", nameof(frames));
            }
            elapsed += ticks;
            long duration = ticks == 0L ? 0L : (elapsed + TimeSpan.TicksPerMillisecond / 2L) / TimeSpan.TicksPerMillisecond - written;
            if (ticks > 0L) duration = Math.Min(MaximumWebpDuration, Math.Max(1L, duration));
            written += duration;
            durations[index] = (int)duration;
        }
        return durations;
    }

    /// <summary>Finds the rectangle around all changed pixels. Its corner is even because the file stores half offsets.</summary>
    private static OfficeRasterFrameRectangle FindChangedArea(OfficeRasterImage image, OfficeRasterImage previous, CancellationToken cancellationToken) {
        var bounds = new OfficeRasterFrameBounds();
        for (int y = 0; y < image.Height; y++) {
            cancellationToken.ThrowIfCancellationRequested();
            Span<byte> row = image.GetPixelRow(y), before = previous.GetPixelRow(y);
            if (row.SequenceEqual(before)) continue;
            int left = 0, right = image.Width - 1;
            while (row.Slice(left * 4, 4).SequenceEqual(before.Slice(left * 4, 4))) left++;
            while (row.Slice(right * 4, 4).SequenceEqual(before.Slice(right * 4, 4))) right--;
            bounds.Include(left, y);
            bounds.Include(right, y);
        }
        OfficeRasterFrameRectangle changed = bounds.ToRectangle();
        if (changed.IsEmpty) return changed;
        int x = changed.X & ~1, top = changed.Y & ~1;
        return new OfficeRasterFrameRectangle(x, top, changed.Right - x, changed.Bottom - top);
    }

    /// <summary>
    /// Widens a lossy rectangle to whole 16-pixel blocks with a margin. Lossy errors spread through the block of an edge, so repainting
    /// only the changed pixels would leave traces of the old edge behind.
    /// </summary>
    private static OfficeRasterFrameRectangle CoverBlocks(OfficeRasterFrameRectangle area, OfficeRasterImage image) {
        const int margin = 8;
        int x = Math.Max(0, area.X - margin) & ~15, y = Math.Max(0, area.Y - margin) & ~15;
        int right = Math.Min(image.Width, (area.Right + margin + 15) & ~15), bottom = Math.Min(image.Height, (area.Bottom + margin + 15) & ~15);
        return new OfficeRasterFrameRectangle(x, y, right - x, bottom - y);
    }

    private static OfficeRasterImage Crop(OfficeRasterImage image, OfficeRasterFrameRectangle area) {
        var tile = new OfficeRasterImage(area.Width, area.Height);
        for (int y = 0; y < area.Height; y++) {
            Buffer.BlockCopy(image.PixelBuffer, ((area.Y + y) * image.Width + area.X) * 4, tile.PixelBuffer, y * area.Width * 4, area.Width * 4);
        }
        return tile;
    }

    /// <summary>
    /// Copies the changed pixels and leaves the others transparent, which compresses better when much of the rectangle stays the same.
    /// Returns null when little stays the same, or when a changed pixel is not opaque and so cannot be drawn over the canvas.
    /// </summary>
    private static OfficeRasterImage? CreateOverlay(OfficeRasterImage image, OfficeRasterImage previous, OfficeRasterFrameRectangle area,
        CancellationToken cancellationToken) {
        var tile = new OfficeRasterImage(area.Width, area.Height);
        long unchanged = 0L;
        for (int y = 0; y < area.Height; y++) {
            cancellationToken.ThrowIfCancellationRequested();
            ReadOnlySpan<int> source = System.Runtime.InteropServices.MemoryMarshal.Cast<byte, int>(image.GetPixelRow(area.Y + y)).Slice(area.X, area.Width);
            ReadOnlySpan<int> before = System.Runtime.InteropServices.MemoryMarshal.Cast<byte, int>(previous.GetPixelRow(area.Y + y)).Slice(area.X, area.Width);
            Span<int> target = System.Runtime.InteropServices.MemoryMarshal.Cast<byte, int>(tile.GetPixelRow(y));
            for (int x = 0; x < source.Length; x++) {
                if (source[x] == before[x]) unchanged++;
                else if (image.PixelBuffer[((area.Y + y) * image.Width + area.X + x) * 4 + 3] != 255) return null;
                else target[x] = source[x];
            }
        }
        return unchanged * 2L >= (long)area.Width * area.Height ? tile : null;
    }
}
