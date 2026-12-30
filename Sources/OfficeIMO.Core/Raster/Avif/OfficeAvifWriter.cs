namespace OfficeIMO.Drawing;

/// <summary>Managed AVIF still-image writer: 8-bit 4:2:0 color, or exact 4:4:4 color, with an optional alpha item.</summary>
internal static class OfficeAvifWriter {
    // BT.709 primaries and the sRGB curve, coded with the BT.601 matrix in full range.
    internal const int Primaries = 1, Transfer = 13, Matrix = 6;
    // AV1 allows 65536, but common readers such as libavif refuse larger sides than this.
    internal const int MaximumDimension = 32768;

    // Level 5.1, the highest that the AVIF baseline profile brand allows.
    private const int MaximumBaselineLevel = 13;
    // Level 6.0, the highest of the advanced profile, which also allows 4:4:4.
    private const int MaximumAdvancedLevel = 16;

    // Source, planes, reconstruction and block state take about ten bytes per pixel of the 256 MiB working memory.
    internal const long MaximumPixels = 24_000_000L;
    // Exact color has three full planes, which takes about fourteen bytes per pixel.
    internal const long MaximumLosslessPixels = 16_000_000L;
    private const int MainConfiguration = 0x0C, MonochromeConfiguration = 0x1C, FullColorConfiguration = 0x00;

    internal static byte[] Encode(OfficeRasterImage image, OfficeAvifEncodeOptions options, long maximumBytes, CancellationToken cancellation) {
        if (options.Quality < 1 || options.Quality > 100) throw new ArgumentOutOfRangeException(nameof(options), "AVIF quality must be from 1 through 100.");
        return Encode(image, options.Lossless ? 0 : Quantizer(options.Quality), OfficeAv1EncoderSettings.For(options.Effort), maximumBytes, cancellation, options.ColorProfile);
    }

    /// <summary>Follows the quality steps of JPEG: photos of equal quality have about the same structural similarity.</summary>
    internal static int Quantizer(int quality) => Math.Max(4, (int)Math.Round(255D * Math.Pow(1D - quality / 100D, 0.65D)));

    internal static byte[] Encode(OfficeRasterImage image, int quantizer, OfficeAv1EncoderSettings settings, long maximumBytes, CancellationToken cancellation, byte[]? colorProfile = null) {
        if (maximumBytes < 32) throw OfficeImageBatchLimit.Exceeded(nameof(OfficeImageExportOptions.MaxOutputBytes), 32, maximumBytes);
        int width = image.Width, height = image.Height;
        bool lossless = quantizer == 0;
        long maximumPixels = lossless ? MaximumLosslessPixels : MaximumPixels;
        if (width > MaximumDimension || height > MaximumDimension || (long)width * height > maximumPixels) {
            throw new InvalidOperationException($"AVIF encoding supports images up to {MaximumDimension} pixels in either direction and {maximumPixels / 1_000_000} million pixels in total.");
        }
        byte[] pixels = image.PixelBuffer;
        long padded = (long)((width + 63) & ~63) * ((height + 63) & ~63);
        var options = new OfficeRasterDecodeOptions { CancellationToken = cancellation }
            .WithAdditionalRetainedManagedBytes(checked(image.PixelBuffer.LongLength + (lossless ? padded * 3 : padded * 3 / 2)));
        byte[][] planes = Planes(pixels, width, height, lossless, cancellation, out bool transparent);
        byte[] color = OfficeAv1StillEncoder.Encode(planes, width, height, quantizer, settings, options, out int level, maximumBytes);
        byte[]? alpha = null;
        if (transparent) {
            byte[][] coverage = { Channel(pixels, 3, width, height) };
            alpha = OfficeAv1StillEncoder.Encode(coverage, width, height, lossless ? 0 : Math.Max(1, quantizer / 2), settings, options, out _, maximumBytes - color.LongLength);
        }
        return Container(width, height, color, planes.Length == 1 ? MonochromeConfiguration : lossless ? FullColorConfiguration : MainConfiguration,
            alpha, level, null, null, colorProfile, maximumBytes);
    }

    /// <summary>Rebuilds a file from this writer with an Exif item, an XMP item and an ICC profile, where given.</summary>
    internal static byte[] AddMetadata(byte[] encoded, byte[]? exif, byte[]? xmp, byte[]? icc, long retainedBytes, CancellationToken cancellation) {
        long length = encoded.LongLength + (exif?.LongLength ?? 0L) + (xmp?.LongLength ?? 0L) + (icc?.LongLength ?? 0L);
        if (length > OfficeRasterGuards.MaxEncodedBytes || checked(length * 4L + retainedBytes) > OfficeRasterGuards.MaxDecodedBytes) {
            throw new ArgumentException("Metadata encoding exceeds the managed working-memory limit.");
        }
        if (!OfficeAvifContainerReader.TryRead(encoded, new OfficeRasterDecodeOptions { CancellationToken = cancellation }, out OfficeAvifContainer? file)) {
            throw new FormatException("The encoded AVIF container is malformed or unsupported.");
        }
        OfficeAvifImageItem color = file!.Color;
        return Container(color.Width, color.Height, Item(color), color.Configuration[2], file.Alpha == null ? null : Item(file.Alpha), color.Configuration[1] & 31, exif, xmp, icc);

        byte[] Item(OfficeAvifImageItem item) => encoded.AsSpan(item.Offset, item.Length).ToArray();
    }

    private static byte[][] Planes(byte[] rgba, int width, int height, bool lossless, CancellationToken cancellation, out bool transparent) {
        int stride = (width + 63) & ~63, rows = (height + 63) & ~63;
        bool gray = true;
        transparent = false;
        for (int i = 0; i < rgba.Length; i += 4) {
            gray &= rgba[i] == rgba[i + 1] && rgba[i] == rgba[i + 2];
            transparent |= rgba[i + 3] != 255;
            if (!gray && transparent) break;
        }
        if (lossless && !gray) return new[] { Channel(rgba, 1, width, height), Channel(rgba, 2, width, height), Channel(rgba, 0, width, height) };
        var luma = new byte[stride * rows];
        for (int y = 0; y < height; y++) {
            cancellation.ThrowIfCancellationRequested();
            for (int x = 0, at = y * width * 4; x < width; x++, at += 4)
                luma[y * stride + x] = (byte)((19595 * rgba[at] + 38470 * rgba[at + 1] + 7471 * rgba[at + 2] + 32768) >> 16);
        }
        Pad(luma, stride, rows, width, height);
        if (gray) return new[] { luma };
        int chromaStride = stride / 2, chromaWidth = (width + 1) / 2, chromaHeight = (height + 1) / 2;
        var blue = new byte[chromaStride * rows / 2];
        var red = new byte[blue.Length];
        for (int y = 0; y < chromaHeight; y++) {
            cancellation.ThrowIfCancellationRequested();
            int top = y * 2 * width * 4, bottom = Math.Min(height - 1, y * 2 + 1) * width * 4;
            for (int x = 0; x < chromaWidth; x++) {
                int left = x * 8, right = Math.Min(width - 1, x * 2 + 1) * 4;
                int r = rgba[top + left] + rgba[top + right] + rgba[bottom + left] + rgba[bottom + right];
                int g = rgba[top + left + 1] + rgba[top + right + 1] + rgba[bottom + left + 1] + rgba[bottom + right + 1];
                int b = rgba[top + left + 2] + rgba[top + right + 2] + rgba[bottom + left + 2] + rgba[bottom + right + 2];
                blue[y * chromaStride + x] = Clip((-11058 * r - 21710 * g + 32768 * b + (128 << 18) + (1 << 17)) >> 18);
                red[y * chromaStride + x] = Clip((32768 * r - 27439 * g - 5329 * b + (128 << 18) + (1 << 17)) >> 18);
            }
        }
        Pad(blue, chromaStride, rows / 2, chromaWidth, chromaHeight);
        Pad(red, chromaStride, rows / 2, chromaWidth, chromaHeight);
        return new[] { luma, blue, red };
    }

    private static byte[] Channel(byte[] rgba, int channel, int width, int height) {
        int stride = (width + 63) & ~63, rows = (height + 63) & ~63;
        var plane = new byte[stride * rows];
        for (int y = 0; y < height; y++)
            for (int x = 0; x < width; x++) plane[y * stride + x] = rgba[(y * width + x) * 4 + channel];
        Pad(plane, stride, rows, width, height);
        return plane;
    }

    private static void Pad(byte[] plane, int stride, int rows, int width, int height) {
        for (int y = 0; y < height; y++) {
            byte last = plane[y * stride + width - 1];
            for (int x = width; x < stride; x++) plane[y * stride + x] = last;
        }
        for (int y = height; y < rows; y++) Buffer.BlockCopy(plane, (height - 1) * stride, plane, y * stride, stride);
    }

    private static byte Clip(int value) => (byte)Math.Max(0, Math.Min(255, value));

    /// <summary>One primary AV1 item, an auxiliary alpha item when needed, and metadata items (ISO/IEC 23008-12 and the AVIF specification).</summary>
    private static byte[] Container(int width, int height, byte[] color, int configuration, byte[]? alpha, int level, byte[]? exif, byte[]? xmp, byte[]? icc, long maximumBytes = long.MaxValue) {
        bool fullColor = configuration == FullColorConfiguration;
        var file = new OfficeBoxWriter(maximumBytes);
        var items = new List<(string Type, string Name, string? Relation, byte[] Data)> { ("av01", "Color", null, color) };
        if (alpha != null) items.Add(("av01", "Alpha", "auxl", alpha));
        if (exif != null) items.Add(("Exif", "Exif", "cdsc", new byte[4].Concat(exif).ToArray())); // the TIFF header follows the offset field
        if (xmp != null) items.Add(("mime", "XMP", "cdsc", xmp));
        var offsets = new int[items.Count];
        file.Box("ftyp", () => {
            file.Text("avif");
            file.Integer(0, 4);
            file.Text("avifmif1miaf");
            if (!fullColor && level <= MaximumBaselineLevel) file.Text("MA1B");
            else if (level <= MaximumAdvancedLevel) file.Text("MA1A");
        });
        file.FullBox("meta", 0, 0, () => {
            file.FullBox("hdlr", 0, 0, () => {
                file.Integer(0, 4);
                file.Text("pict");
                file.Integer(0, 12);
                file.Integer(0, 1);
            });
            file.FullBox("pitm", 0, 0, () => file.Integer(1, 2));
            file.FullBox("iloc", 0, 0, () => {
                file.Integer(0x4400, 2);
                file.Integer(items.Count, 2);
                for (int i = 0; i < items.Count; i++) {
                    file.Integer(i + 1, 2);
                    file.Integer(0, 2);
                    file.Integer(1, 2);
                    offsets[i] = file.Length;
                    file.Integer(0, 4);
                    file.Integer(items[i].Data.Length, 4);
                }
            });
            file.FullBox("iinf", 0, 0, () => {
                file.Integer(items.Count, 2);
                for (int i = 0; i < items.Count; i++) {
                    int item = i;
                    file.FullBox("infe", 2, 0, () => {
                        file.Integer(item + 1, 2);
                        file.Integer(0, 2);
                        file.Text(items[item].Type);
                        file.Text(items[item].Name + "\0");
                        if (items[item].Type == "mime") file.Text("application/rdf+xml\0");
                    });
                }
            });
            if (items.Count > 1) {
                file.FullBox("iref", 0, 0, () => {
                    for (int i = 1; i < items.Count; i++) {
                        int item = i;
                        file.Box(items[item].Relation!, () => {
                            file.Integer(item + 1, 2);
                            file.Integer(1, 2);
                            file.Integer(1, 2);
                        });
                    }
                });
            }
            file.Box("iprp", () => {
                file.Box("ipco", () => {
                    file.FullBox("ispe", 0, 0, () => {
                        file.Integer(width, 4);
                        file.Integer(height, 4);
                    });
                    Depth(configuration == MonochromeConfiguration ? 1 : 3);
                    Configuration(configuration);
                    file.Box("colr", () => {
                        file.Text("nclx");
                        file.Integer(Primaries, 2);
                        file.Integer(Transfer, 2);
                        file.Integer(fullColor ? 0 : Matrix, 2);
                        file.Integer(128, 1);
                    });
                    if (alpha != null) {
                        Depth(1);
                        Configuration(MonochromeConfiguration);
                        file.FullBox("auxC", 0, 0, () => {
                            file.Text("urn:mpeg:mpegB:cicp:systems:auxiliary:alpha");
                            file.Integer(0, 1);
                        });
                    }
                    // The code points keep the matrix; a reader takes the primaries and the curve from the profile.
                    if (icc == null) return;
                    file.Box("colr", () => {
                        file.Text("prof");
                        file.Bytes(icc);
                    });
                });
                file.FullBox("ipma", 0, 0, () => {
                    file.Integer(alpha == null ? 1 : 2, 4);
                    if (icc == null) Associate(1, 1, 2, 128 | 3, 4);
                    else Associate(1, 1, 2, 128 | 3, 4, alpha == null ? 5 : 8);
                    if (alpha != null) Associate(2, 1, 5, 128 | 6, 7);
                });
            });
        });
        file.Box("mdat", () => {
            for (int i = 0; i < items.Count; i++) {
                file.Patch(offsets[i], file.Length);
                file.Bytes(items[i].Data);
            }
        });
        return file.ToArray();

        void Depth(int channels) => file.FullBox("pixi", 0, 0, () => {
            file.Integer(channels, 1);
            for (int i = 0; i < channels; i++) file.Integer(8, 1);
        });
        void Configuration(int layout) => file.Box("av1C", () => {
            file.Integer(0x81, 1);
            file.Integer((layout == FullColorConfiguration ? 32 : 0) | level, 1);
            file.Integer(layout, 1);
            file.Integer(0, 1);
        });
        void Associate(int id, params int[] properties) {
            file.Integer(id, 2);
            file.Integer(properties.Length, 1);
            foreach (int property in properties) file.Integer(property, 1);
        }
    }
}

/// <summary>Writes nested ISO base media boxes and fills in their sizes.</summary>
internal sealed class OfficeBoxWriter {
    private readonly MemoryStream _output = new();
    private readonly long _limit;

    internal OfficeBoxWriter(long limit = long.MaxValue) => _limit = limit;

    private void Check(int count) {
        long end = _output.Position + count;
        if (end > _limit) throw OfficeImageBatchLimit.Exceeded(nameof(OfficeImageExportOptions.MaxOutputBytes), end, _limit);
    }

    internal int Length => checked((int)_output.Length);

    internal void Box(string type, Action content) {
        int start = Length;
        Integer(0, 4);
        Text(type);
        content();
        Patch(start, Length - start);
    }

    internal void FullBox(string type, int version, int flags, Action content) => Box(type, () => {
        Integer(version << 24 | flags, 4);
        content();
    });

    internal void Text(string value) {
        Check(value.Length);
        foreach (char character in value) _output.WriteByte((byte)character);
    }

    /// <summary>Writes a big-endian integer; widths above four bytes are padded with leading zeros.</summary>
    internal void Integer(int value, int bytes) {
        Check(bytes);
        for (int i = bytes - 1; i >= 0; i--) _output.WriteByte(i > 3 ? (byte)0 : (byte)(value >> (i * 8)));
    }

    internal void Bytes(byte[] value) {
        Check(value.Length);
        _output.Write(value, 0, value.Length);
    }

    internal void Patch(int position, int value) {
        _output.Position = position;
        Integer(value, 4);
        _output.Position = _output.Length;
    }

    internal byte[] ToArray() => _output.ToArray();
}
