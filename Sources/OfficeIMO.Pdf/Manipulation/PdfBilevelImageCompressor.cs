using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf.Filters;

namespace OfficeIMO.Pdf;

/// <summary>
/// Stores one-bit images and masks in the smallest of the lossless forms PDF has for them. Every pixel, the polarity, the colour
/// space and the masks stay as they are, and an image is only replaced when its stream and dictionary together get smaller.
/// </summary>
internal sealed class PdfBilevelImageCompressor : PdfImageRewriter {
    // The simpler JBIG2 templates learn faster, which only pays off for small images.
    private const long SmallImagePixels = 1_000_000L;
    private readonly bool _useJbig2;
    private readonly IProgress<OfficeProgress>? _progress;

    internal PdfBilevelImageCompressor(PdfReadDocument source, Dictionary<int, PdfIndirectObject> objects, PdfOptimizationOptions options)
        : base(source, objects, options.CancellationToken) {
        // PDF/X-1a and PDF/X-3 forbid the JBIG2 filter.
        _useJbig2 = options.UseJbig2 && source.UncheckedXmpMetadata?.HasPdfXIdentification != true && string.IsNullOrEmpty(source.Metadata.PdfXVersion);
        _progress = options.Progress;
    }

    internal void Apply(HashSet<PdfStream> preservedStreams, List<PdfOptimizationAction> actions, List<PdfOptimizationSkippedAction> skippedActions) {
        HashSet<int> stencils = FindStencils();
        int completed = 0;
        foreach (int objectNumber in _objects.Keys.OrderBy(static key => key).ToArray()) {
            _cancellationToken.ThrowIfCancellationRequested();
            PdfIndirectObject indirect = _objects[objectNumber];
            if (indirect.Value is not PdfStream stream || ReadName(stream.Dictionary, "Subtype") != "Image" || preservedStreams.Contains(stream) ||
                !IsBilevel(objectNumber, stream.Dictionary, stencils)) continue;
            string reason, description;
            if (GetLastFilter(stream.Dictionary) == "JBIG2Decode") {
                (reason, description) = ("AlreadyBilevelCompressed", "Kept a one-bit image that already uses JBIG2.");
            } else if (TryDecode(stream, out byte[] packed, out int width, out int height)) {
                (PdfStream? smallest, string form) = Compress(stream, packed, width, height);
                _progress?.Report(new OfficeProgress(OfficeProgressStage.Rendering, ++completed, name: "Images"));
                if (smallest is not null) {
                    _objects[objectNumber] = new PdfIndirectObject(indirect.ObjectNumber, indirect.Generation, smallest);
                    actions.Add(new PdfOptimizationAction(ActionKind, objectNumber, stream.Data.LongLength, smallest.Data.LongLength,
                        "Stored a one-bit image losslessly with " + form + " compression."));
                    continue;
                }
                (reason, description) = ("NotSmaller", "Kept a one-bit image that is already well compressed.");
            } else {
                (reason, description) = ("CannotDecode", "Kept the image because its samples could not be decoded within the configured limits.");
            }
            skippedActions.Add(new PdfOptimizationSkippedAction(ActionKind, objectNumber, stream.Data.LongLength, reason, description));
        }
    }

    private bool TryDecode(PdfStream stream, out byte[] packed, out int width, out int height) {
        width = ReadInteger(stream.Dictionary, "Width");
        height = ReadInteger(stream.Dictionary, "Height");
        packed = Array.Empty<byte>();
        // The samples of an external file are not in this document.
        if (width == 0 || height == 0 || (long)width * height > OfficeRasterGuards.MaxPixels || stream.Dictionary.Items.ContainsKey("F")) return false;
        try {
            return PdfImageStreamDecoder.TryDecode(stream, _objects, out packed, _maximumDecodedBytes, _cancellationToken) &&
                packed.LongLength >= ((long)width + 7) / 8 * height;
        } catch (Exception exception) when (exception is NotSupportedException or OfficeLimitExceededException or ArgumentException or FormatException or OverflowException) {
            // An image that cannot be read stays as it is; the document around it is still valid.
            return false;
        }
    }

    private (PdfStream? Smallest, string Form) Compress(PdfStream source, byte[] packed, int width, int height) {
        PdfStream? smallest = null;
        string form = string.Empty;
        long smallestLength = GetStoredLength(source);

        var group4 = new PdfDictionary();
        group4.Items["K"] = new PdfNumber(-1);
        group4.Items["Columns"] = new PdfNumber(width);
        group4.Items["Rows"] = new PdfNumber(height);
        Consider("Group 4", "CCITTFaxDecode", group4, OfficeFaxEncoder.EncodeGroup4(packed, width, height, _cancellationToken));
        Consider("Flate", "FlateDecode", null, PdfFlateEncoder.Compress(packed, (width + 7) / 8 * height, _cancellationToken));
        if (_useJbig2) {
            int templates = (long)width * height <= SmallImagePixels ? Jbig2Encoder.TemplateCount : 2;
            for (int template = 0; template < templates; template++) {
                Consider("JBIG2", "JBIG2Decode", null, Jbig2Encoder.Encode(packed, width, height, template, _cancellationToken));
            }
        }
        return (smallest, form);

        void Consider(string name, string filter, PdfDictionary? parameters, byte[] data) {
            PdfDictionary dictionary = CloneDictionary(source.Dictionary, width, height, colorSpace: null, bitsPerComponent: 1);
            dictionary.Items["Filter"] = new PdfName(filter);
            if (parameters is not null) dictionary.Items["DecodeParms"] = parameters;
            var stream = new PdfStream(dictionary, data);
            long length = GetStoredLength(stream);
            if (length >= smallestLength) return;
            (smallest, form, smallestLength) = (stream, name, length);
        }
    }
}
