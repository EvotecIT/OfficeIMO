using System.Globalization;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>
/// Recompresses the image XObjects of one document at a chosen resolution and JPEG quality. Images keep their colour space, object
/// number and place in the document. One-bit images and masks are only ever stored losslessly, because JPEG blurs their hard edges.
/// </summary>
internal sealed partial class PdfImageRecompressor {
    internal const string ActionKind = "RecompressImage";
    // A pixel count this close to the wanted one is not worth blurring the image for.
    private const double DownsampleThreshold = 1.1D;
    // Compressing a JPEG again loses detail each time, so the file must shrink by at least this share.
    private const double MinimumRecompressionSaving = 0.1D;
    // Few colours in a losslessly stored image mean a drawing, chart or screenshot, where JPEG shows as noise around the edges.
    private const int GraphicColorCount = 256;
    private const int GraphicGrayLevelCount = 16;
    private const int SampledImagesPerKind = 6;

    private readonly Dictionary<int, PdfIndirectObject> _objects;
    private readonly int _maximumDecodedBytes;
    private readonly IProgress<OfficeProgress>? _progress;
    private readonly CancellationToken _cancellationToken;
    private readonly List<Image> _images = new();
    private readonly List<PdfOptimizationSkippedAction> _skipped = new();
    private readonly Dictionary<(int ObjectNumber, int Step), Outcome> _outcomes = new();
    private readonly List<Image> _sample;
    private readonly PdfPageExtractor.SerializationContext _serialization;
    private int _encodedCount;

    internal PdfImageRecompressor(PdfReadDocument source, Dictionary<int, PdfIndirectObject> objects, Dictionary<int, int> replacedImages,
        PdfOptimizationOptions options) {
        _objects = objects;
        _maximumDecodedBytes = source.ReadOptions.Limits.MaxDecodedStreamBytes;
        _progress = options.Progress;
        _cancellationToken = options.CancellationToken;
        _serialization = PdfOptimizer.CreateSerializationContext(objects);
        CollectImages(MeasurePlacements(source, replacedImages));
        _sample = SelectSample();
    }

    /// <summary>True when the sample holds every image, so predicted sizes are measured ones.</summary>
    internal bool IsFullyMeasured => _sample.Count == _images.Count;

    /// <summary>Predicts the change in file size at one step from the sampled images.</summary>
    internal (long Expected, long Minimum, long Maximum) Predict(PdfImageCompressionStep step) {
        long expected = 0L, minimum = 0L, maximum = 0L;
        foreach (IGrouping<ImageKind, Image> kind in _images.GroupBy(static image => image.Kind)) {
            long sampledOriginal = 0L, sampledResult = 0L;
            double best = 1D, worst = 0D;
            foreach (Image image in _sample.Where(image => image.Kind == kind.Key)) {
                long length = GetLength(image, step);
                double ratio = length / (double)image.StoredLength;
                sampledOriginal += image.StoredLength;
                sampledResult += length;
                best = Math.Min(best, ratio);
                worst = Math.Max(worst, ratio);
            }
            long remaining = kind.Sum(static image => image.StoredLength) - sampledOriginal;
            long measured = sampledResult - sampledOriginal;
            double average = sampledResult / (double)sampledOriginal;
            expected += measured + (long)(remaining * (average - 1D));
            minimum += measured + (long)(remaining * (best - 1D));
            maximum += measured + (long)(remaining * (worst - 1D));
        }
        return (expected, minimum, maximum);
    }

    /// <summary>True when the step takes detail from a measured image, rather than only storing one-bit images better.</summary>
    internal bool ReducesDetail(PdfImageCompressionStep step) =>
        _images.Any(image => image.Kind != ImageKind.Bilevel && _outcomes.TryGetValue((image.ObjectNumber, step.Index), out Outcome? outcome) && outcome.Stream is not null);

    /// <summary>Compresses every image at one step and returns the change in file size, image dictionaries included.</summary>
    internal long Measure(PdfImageCompressionStep step) => _images.Sum(image => GetLength(image, step) - image.StoredLength);

    /// <summary>Returns the objects with every image that got smaller replaced, and records what happened to each one.</summary>
    internal Dictionary<int, PdfIndirectObject> Apply(PdfImageCompressionStep step, List<PdfOptimizationAction> actions,
        List<PdfOptimizationSkippedAction> skippedActions) {
        var result = new Dictionary<int, PdfIndirectObject>(_objects);
        skippedActions.AddRange(_skipped);
        foreach (Image image in _images) {
            Outcome outcome = GetOutcome(image, step);
            if (outcome.Stream is PdfStream stream) {
                PdfIndirectObject source = _objects[image.ObjectNumber];
                result[image.ObjectNumber] = new PdfIndirectObject(source.ObjectNumber, source.Generation, stream);
                actions.Add(new PdfOptimizationAction(ActionKind, image.ObjectNumber, image.Length, stream.Data.LongLength, outcome.Description));
            } else {
                skippedActions.Add(new PdfOptimizationSkippedAction(ActionKind, image.ObjectNumber, image.Length, outcome.Reason, outcome.Description));
            }
        }
        return result;
    }

    private long GetLength(Image image, PdfImageCompressionStep step) => GetOutcome(image, step) is { Stream: not null } outcome ? outcome.StoredLength : image.StoredLength;

    private long GetStoredLength(PdfStream stream) => PdfPageExtractor.CountSerializedObjectBytes(stream, _serialization, long.MaxValue);

    private Outcome GetOutcome(Image image, PdfImageCompressionStep step) {
        // Masks and one-bit images do not depend on the JPEG quality, but their resolution does.
        var key = (image.ObjectNumber, image.Kind == ImageKind.Bilevel ? -1 : step.Index);
        if (_outcomes.TryGetValue(key, out Outcome? known)) return known;
        _cancellationToken.ThrowIfCancellationRequested();
        Outcome outcome;
        try {
            outcome = image.Kind == ImageKind.Bilevel ? CompressBilevel(image) : Compress(image, step);
        } catch (Exception exception) when (exception is InvalidDataException or NotSupportedException or OfficeLimitExceededException or
                                            ArgumentException or FormatException or OverflowException) {
            // An image that cannot be read within the limits stays as it is; the document around it is still valid.
            outcome = Outcome.Kept("CannotDecode", "Kept the image because its samples could not be decoded within the configured limits.");
        }
        _outcomes[key] = outcome;
        _progress?.Report(new OfficeProgress(OfficeProgressStage.Rendering, ++_encodedCount, name: "Images"));
        return outcome;
    }

    private Outcome Compress(Image image, PdfImageCompressionStep step) {
        PdfDictionary dictionary = image.Stream.Dictionary;
        PdfObject? colorSpace = image.ColorSpace;
        int components = image.Components;
        if (!ResourceResolver.TryDecodeEightBitComponents(image.Stream, _objects, image.Width, image.Height, image.BitsPerComponent,
                _maximumDecodedBytes, ref colorSpace, ref components, out byte[] samples, _cancellationToken) ||
            (long)image.Width * image.Height > OfficeRasterGuards.MaxPixels) {
            return Outcome.Kept("CannotDecode", "Kept the image because its samples could not be decoded within the configured limits.");
        }
        if (components is not (1 or 3 or 4) || colorSpace is PdfArray declared && declared.Items.Any(static item => item is PdfStream)) {
            return Outcome.Kept("UnsupportedColorSpace", "Kept the image because its colour space cannot be recompressed.");
        }
        if (image.Kind == ImageKind.Lossless && IsGraphic(samples, components)) {
            return Outcome.Kept("Graphic", "Kept a drawing or screenshot with few colours lossless, so its edges stay sharp.");
        }

        (int width, int height) = GetTargetSize(image, step.Dpi);
        bool downsampled = width != image.Width || height != image.Height;
        // Four-component samples and masks have no lossy encoder here, so only a lower resolution can make them smaller.
        bool useJpeg = components != 4 && image.Kind != ImageKind.SoftMask;
        if (!useJpeg && !downsampled) {
            return image.Kind == ImageKind.SoftMask
                ? Outcome.Kept("SoftMask", "Kept a transparency mask at its resolution, because JPEG would show around the edges.")
                : Outcome.Kept("CmykResolution", "Kept a CMYK image that is already at the chosen resolution.");
        }

        PdfDictionary result = CloneDictionary(dictionary, width, height, colorSpace);
        // Viewers ignore Decode on JPEG 2000 images, so it must not start to apply now.
        if (GetLastFilter(dictionary) == "JPXDecode") result.Items.Remove("Decode");
        byte[] data;
        if (useJpeg) {
            data = EncodeJpeg(Resize(ToRgba(samples, components, 0, image.Width, image.Height), width, height), components, step.JpegQuality);
            result.Items["Filter"] = new PdfName("DCTDecode");
        } else {
            data = CompressSamples(ResizeSamples(samples, components, image, width, height), width, components, result);
        }
        var compressed = new PdfStream(result, data);
        long storedLength = GetStoredLength(compressed);
        double wanted = image.Kind == ImageKind.Jpeg && !downsampled ? image.StoredLength * (1D - MinimumRecompressionSaving) : image.StoredLength;
        if (storedLength >= wanted) {
            return Outcome.Kept("NotSmaller", "Kept the original image because compressing it again would not save enough.");
        }
        string size = downsampled
            ? string.Format(CultureInfo.InvariantCulture, "Reduced the image from {0} x {1} to {2} x {3} pixels", image.Width, image.Height, width, height)
            : "Kept the image resolution";
        return Outcome.Replaced(compressed, storedLength, useJpeg
            ? size + string.Format(CultureInfo.InvariantCulture, " and stored it as JPEG quality {0}.", step.JpegQuality)
            : size + " and stored it losslessly.");
    }

    private static (int Width, int Height) GetTargetSize(Image image, int dpi) {
        if (!image.CanDownsample) return (image.Width, image.Height);
        // One factor for both axes keeps square pixels; the axis that needs more detail decides.
        double scale = Math.Max(image.WidthInches * dpi / image.Width, image.HeightInches * dpi / image.Height);
        return scale * DownsampleThreshold >= 1D
            ? (image.Width, image.Height)
            : (Math.Max(1, (int)Math.Ceiling(image.Width * scale)), Math.Max(1, (int)Math.Ceiling(image.Height * scale)));
    }

    private byte[] EncodeJpeg(OfficeRasterImage image, int components, int quality) {
        var options = new OfficeJpegEncodeOptions {
            Quality = quality,
            // Coloured text keeps its edges at the qualities meant for reading closely.
            Subsampling = quality >= 80 ? OfficeJpegSubsampling.Y444 : OfficeJpegSubsampling.Y420,
            KeepColorComponents = components == 3
        };
        using var output = new MemoryStream();
        OfficeJpegWriter.WriteRgba(output, image.Width, image.Height, image.PixelBuffer, image.Width * 4, options, _cancellationToken);
        return output.ToArray();
    }

    private OfficeRasterImage Resize(OfficeRasterImage image, int width, int height) {
        if (width == image.Width && height == image.Height) return image;
        // Lanczos keeps letter edges crisp. Its float rows do not fit the working-set limit for very large scans.
        return OfficeRasterResampler.TryGetHighQualityWorkingSetBytes(image.Width, image.Height, width, height, OfficeRasterResamplingMode.Lanczos3, out _)
            ? OfficeRasterResampler.Resize(image, width, height, OfficeRasterResamplingMode.Lanczos3, cancellationToken: _cancellationToken)
            : OfficeRasterResampler.MinifyByStreamingArea(image, width, height, _cancellationToken);
    }

    private byte[] ResizeSamples(byte[] samples, int components, Image image, int width, int height) {
        var result = new byte[checked(width * height * components)];
        for (int first = 0; first < components; first += 3) {
            int count = Math.Min(3, components - first);
            byte[] pixels = Resize(ToRgba(samples, components, first, image.Width, image.Height), width, height).PixelBuffer;
            for (int pixel = 0, source = 0, target = first; pixel < width * height; pixel++, source += 4, target += components) {
                if ((pixel & 0xFFFF) == 0) _cancellationToken.ThrowIfCancellationRequested();
                for (int component = 0; component < count; component++) result[target + component] = pixels[source + component];
            }
        }
        return result;
    }

    /// <summary>Copies up to three components, starting at <paramref name="first"/>, into opaque RGBA pixels. A single one is repeated as grey.</summary>
    private OfficeRasterImage ToRgba(byte[] samples, int components, int first, int width, int height) {
        var rgba = new byte[checked(width * height * 4)];
        bool gray = components - first < 3;
        for (int source = first, target = 0; target < rgba.Length; source += components, target += 4) {
            if ((target & 0x3FFFF) == 0) _cancellationToken.ThrowIfCancellationRequested();
            rgba[target] = samples[source];
            rgba[target + 1] = samples[gray ? source : source + 1];
            rgba[target + 2] = samples[gray ? source : source + 2];
            rgba[target + 3] = byte.MaxValue;
        }
        return OfficeRasterImage.FromOwnedRgba32(width, height, rgba);
    }

    private byte[] CompressSamples(byte[] samples, int width, int components, PdfDictionary dictionary) {
        byte[] plain = PdfFlateEncoder.Compress(samples, _cancellationToken);
        int rowLength = width * components;
        // TIFF predictor: each sample is stored as its difference from the one to its left, which suits smooth images.
        for (int row = 0; row < samples.Length; row += rowLength) {
            for (int index = row + rowLength - 1; index >= row + components; index--) samples[index] -= samples[index - components];
        }
        byte[] predicted = PdfFlateEncoder.Compress(samples, _cancellationToken);
        dictionary.Items["Filter"] = new PdfName("FlateDecode");
        if (predicted.Length >= plain.Length) return plain;
        var parameters = new PdfDictionary();
        parameters.Items["Predictor"] = new PdfNumber(2);
        parameters.Items["Colors"] = new PdfNumber(components);
        parameters.Items["BitsPerComponent"] = new PdfNumber(8);
        parameters.Items["Columns"] = new PdfNumber(width);
        dictionary.Items["DecodeParms"] = parameters;
        return predicted;
    }

    private Outcome CompressBilevel(Image image) {
        int rowBytes = (image.Width + 7) / 8;
        if ((long)image.Width * image.Height > OfficeRasterGuards.MaxPixels ||
            !PdfImageStreamDecoder.TryDecode(image.Stream, _objects, out byte[] packed, _maximumDecodedBytes, _cancellationToken) ||
            packed.LongLength < (long)rowBytes * image.Height) {
            return Outcome.Kept("CannotDecode", "Kept the image because its samples could not be decoded within the configured limits.");
        }
        var rgba = new byte[checked(image.Width * image.Height * 4)];
        for (int y = 0, target = 0; y < image.Height; y++) {
            _cancellationToken.ThrowIfCancellationRequested();
            for (int x = 0; x < image.Width; x++, target += 4) {
                // CCITTFaxDecode returns 0 bits for black runs, so the samples keep their value and Decode still applies.
                byte value = (packed[y * rowBytes + (x >> 3)] & 0x80 >> (x & 7)) == 0 ? (byte)0 : byte.MaxValue;
                rgba[target] = rgba[target + 1] = rgba[target + 2] = value;
                rgba[target + 3] = byte.MaxValue;
            }
        }
        byte[] data = OfficeFaxEncoder.EncodeGroup4(OfficeRasterImage.FromOwnedRgba32(image.Width, image.Height, rgba), _cancellationToken);
        PdfDictionary result = CloneDictionary(image.Stream.Dictionary, image.Width, image.Height, colorSpace: null, bitsPerComponent: 1);
        result.Items["Filter"] = new PdfName("CCITTFaxDecode");
        var parameters = new PdfDictionary();
        parameters.Items["K"] = new PdfNumber(-1);
        parameters.Items["Columns"] = new PdfNumber(image.Width);
        parameters.Items["Rows"] = new PdfNumber(image.Height);
        result.Items["DecodeParms"] = parameters;
        var compressed = new PdfStream(result, data);
        long storedLength = GetStoredLength(compressed);
        if (storedLength >= image.StoredLength) return Outcome.Kept("NotSmaller", "Kept a one-bit image that is already well compressed.");
        return Outcome.Replaced(compressed, storedLength, "Stored a one-bit image losslessly with Group 4 compression.");
    }

    private bool IsGraphic(byte[] samples, int components) {
        int limit = components == 1 ? GraphicGrayLevelCount : GraphicColorCount;
        var colors = new HashSet<int>();
        for (int index = 0; index < samples.Length; index += components) {
            if ((index & 0xFFFFF) < components) _cancellationToken.ThrowIfCancellationRequested();
            int color = 0;
            for (int component = 0; component < components; component++) color = color << 8 | samples[index + component];
            if (colors.Add(color) && colors.Count > limit) return false;
        }
        return true;
    }

    private static PdfDictionary CloneDictionary(PdfDictionary source, int width, int height, PdfObject? colorSpace, int bitsPerComponent = 8) {
        var result = new PdfDictionary();
        foreach (KeyValuePair<string, PdfObject> entry in source.Items) {
            if (entry.Key is not ("Length" or "Filter" or "DecodeParms" or "DL" or "SMaskInData")) result.Items[entry.Key] = entry.Value;
        }
        result.Items["Width"] = new PdfNumber(width);
        result.Items["Height"] = new PdfNumber(height);
        result.Items["BitsPerComponent"] = new PdfNumber(bitsPerComponent);
        // Only a JPEG 2000 image may leave its colour space out.
        if (colorSpace is not null && !result.Items.ContainsKey("ColorSpace")) result.Items["ColorSpace"] = colorSpace;
        return result;
    }

    private enum ImageKind { Jpeg, Lossless, SoftMask, Bilevel }

    private sealed class Image {
        internal Image(int objectNumber, PdfStream stream, ImageKind kind, int width, int height, int bitsPerComponent, PdfObject? colorSpace,
            int components, long storedLength, (double Width, double Height)? inches) {
            ObjectNumber = objectNumber;
            Stream = stream;
            Kind = kind;
            Width = width;
            Height = height;
            BitsPerComponent = bitsPerComponent;
            ColorSpace = colorSpace;
            Components = components;
            StoredLength = storedLength;
            CanDownsample = inches is not null;
            WidthInches = inches?.Width ?? 0D;
            HeightInches = inches?.Height ?? 0D;
        }

        internal int ObjectNumber { get; }
        internal PdfStream Stream { get; }
        internal ImageKind Kind { get; }
        internal int Width { get; }
        internal int Height { get; }
        internal int BitsPerComponent { get; }
        internal PdfObject? ColorSpace { get; }
        internal int Components { get; }
        /// <summary>False when the image is used somewhere its printed size is not known, such as a pattern or an annotation.</summary>
        internal bool CanDownsample { get; }
        internal double WidthInches { get; }
        internal double HeightInches { get; }
        internal long Length => Stream.Data.LongLength;
        /// <summary>Length in the file, with the image dictionary.</summary>
        internal long StoredLength { get; }
    }

    private sealed class Outcome {
        private Outcome(PdfStream? stream, long storedLength, string reason, string description) {
            Stream = stream;
            StoredLength = storedLength;
            Reason = reason;
            Description = description;
        }

        internal PdfStream? Stream { get; }
        internal long StoredLength { get; }
        internal string Reason { get; }
        internal string Description { get; }
        internal static Outcome Replaced(PdfStream stream, long storedLength, string description) => new(stream, storedLength, string.Empty, description);
        internal static Outcome Kept(string reason, string description) => new(null, 0L, reason, description);
    }
}
