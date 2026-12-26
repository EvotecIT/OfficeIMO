using OfficeIMO.Drawing;
using OfficeIMO.Pdf.Filters;

namespace OfficeIMO.Pdf;

internal sealed partial class PdfAConverter {
    private readonly HashSet<PdfObject> _checkedImageData = new(ReferenceComparer.Instance);

    /// <summary>Checks the sample format of a painted image, before its colour space is.</summary>
    private void CheckImageData(PdfStream image, bool isMask, bool isSoftMask, string location) {
        PdfDictionary dictionary = image.Dictionary;
        if (!_painted || !_checkedImageData.Add(dictionary)) return;
        string? filter = LastFilterName(dictionary);
        if (filter == "JPXDecode") {
            RepairJpeg2000(image, isSoftMask, location);
            filter = LastFilterName(dictionary);
        }
        if (!isMask && ReadNumber(dictionary, "BitsPerComponent") is double bits && !IsAllowedSampleSize(bits)) {
            if (filter is "JPXDecode" or "DCTDecode") {
                if (Change(PdfAConversionChangeKind.XObjectUpdated, location, "Corrected the image's BitsPerComponent, which its own data decides.", image)) {
                    if (filter == "DCTDecode") dictionary.Items["BitsPerComponent"] = new PdfNumber(8);
                    else dictionary.Items.Remove("BitsPerComponent");
                }
            } else {
                AddViolation(PdfAConversionRefusalReason.ForbiddenXObject, location, "The image has a sample size this PDF/A part does not allow; it allows " + AllowedSampleSizes + " bits.", image);
            }
        }
        if (Resolve(dictionary.Items.TryGetValue("Mask", out PdfObject? mask) ? mask : null) is PdfStream stencil &&
            ReadNumber(stencil.Dictionary, "BitsPerComponent") is double stencilBits && stencilBits != 1D) {
            if (ReadBoolean(stencil.Dictionary, "ImageMask") == true) {
                if (Change(PdfAConversionChangeKind.XObjectUpdated, location, "Corrected the BitsPerComponent of the image's stencil mask, which always has one bit.", stencil)) {
                    stencil.Dictionary.Items["BitsPerComponent"] = new PdfNumber(1);
                }
            } else {
                AddViolation(PdfAConversionRefusalReason.ForbiddenXObject, location, "The image's stencil mask has more than one bit per sample, which PDF/A forbids.", stencil);
            }
        }
    }

    private bool IsAllowedSampleSize(double bits) => bits is 1D or 2D or 4D or 8D || bits == 16D && _part != 1;

    private string AllowedSampleSizes => _part == 1 ? "1, 2, 4 and 8" : "1, 2, 4, 8 and 16";

    private string? LastFilterName(PdfDictionary dictionary) => Resolve(dictionary.Items.TryGetValue("Filter", out PdfObject? value) ? value : null) switch {
        PdfName name => name.Name,
        PdfArray { Items.Count: > 0 } array => NameOf(Resolve(array.Items[array.Items.Count - 1])),
        _ => null
    };

    /// <summary>
    /// PDF/A allows JPEG 2000 images only as JP2 files with one, three or four channels of one depth and one colour
    /// specification, and PDF/A-1 none. A bare codestream is wrapped in such a file; other images are stored as the samples they decode to.
    /// </summary>
    private void RepairJpeg2000(PdfStream image, bool isSoftMask, string location) {
        PdfDictionary dictionary = image.Dictionary;
        int limit = _document.ReadOptions.Limits.MaxDecodedStreamBytes;
        if (!ResourceResolver.TryDecodeJpxPrefix(image, _objects, limit, out byte[] data, _cancellationToken)) {
            AddViolation(PdfAConversionRefusalReason.UnsupportedStream, location, "The JPEG 2000 image data cannot be read.", image);
            return;
        }
        PdfObject? space = Resolve(dictionary.Items.TryGetValue("ColorSpace", out PdfObject? declared) ? declared : null);
        if (space is PdfNull) space = null;
        var info = new Jpeg2000Info(data);
        if (_part != 1 && info.IsAllowed(space is not null)) return;
        if (_part != 1 && info.TryWrapCodestream(data) is byte[] wrapped) {
            if (!Change(PdfAConversionChangeKind.StreamReencoded, location,
                    "Wrapped a bare JPEG 2000 codestream in a JP2 file, as PDF/A requires; the compressed image is unchanged.", image)) return;
            dictionary.Items.Remove("DecodeParms");
            ReplaceStreamData(image, ObjectNumberOf(image), wrapped, new PdfName("JPXDecode"));
            return;
        }

        if (isSoftMask && info.Channels > 1) {
            AddViolation(PdfAConversionRefusalReason.UnsupportedStream, location,
                "The soft mask is a JPEG 2000 image with more than one channel. PDF/A forbids that, and viewers do not agree on what it hides.", image);
            return;
        }
        bool indexed = space is not null && PdfIndexedImageNormalizer.IsIndexedColorSpace(space, _objects);
        if (info.UsesCieJab && space is null || !ResourceResolver.TryNormalizeJpxImage(image, _objects, space, space is null ? 0 : GetComponentCount(space), indexed, limit,
                out PdfStream samples, out _, _cancellationToken)) {
            AddViolation(PdfAConversionRefusalReason.UnsupportedStream, location,
                "The JPEG 2000 image has channels or a colour specification PDF/A forbids, and it cannot be decoded to store it another way.", image);
            return;
        }
        if (!Change(PdfAConversionChangeKind.StreamReencoded, location,
                "Stored a JPEG 2000 image that PDF/A forbids as the samples it decodes to.", image,
                info.MaximumDepth > 8 ? OfficeConversionLossKind.Approximation : OfficeConversionLossKind.None)) return;
        foreach (string key in new[] { "DecodeParms", "SMaskInData", "Decode" }) dictionary.Items.Remove(key);
        foreach (string key in new[] { "Width", "Height", "BitsPerComponent" }) dictionary.Items[key] = samples.Dictionary.Items[key];
        if (space is null) {
            PdfObject written = samples.Dictionary.Items["ColorSpace"];
            if (written is PdfArray { Items.Count: 2 } iccBased && iccBased.Items[1] is PdfStream profile) iccBased.Items[1] = AddObject(Compressed(profile));
            dictionary.Items["ColorSpace"] = written;
        }
        if (samples.Dictionary.Items.TryGetValue("SMask", out PdfObject? opacity) && opacity is PdfStream opacityStream) {
            dictionary.Items["SMask"] = AddObject(Compressed(opacityStream));
        }
        ReplaceStreamData(image, ObjectNumberOf(image), PdfFlateEncoder.Compress(samples.Data, _cancellationToken), new PdfName("FlateDecode"));
    }

    private PdfStream Compressed(PdfStream stream) {
        stream.Dictionary.Items["Filter"] = new PdfName("FlateDecode");
        return new PdfStream(stream.Dictionary, PdfFlateEncoder.Compress(stream.Data, _cancellationToken));
    }

    /// <summary>What PDF/A looks at in JPEG 2000 data: the channels, depth and colour specifications its JP2 boxes declare.</summary>
    private sealed class Jpeg2000Info {
        private readonly int _channels;
        private readonly int _depth;
        private readonly bool _hasVaryingDepth;
        private readonly bool _isContainer;
        private readonly List<(int Method, int Approximation, long Enumerated)> _colorSpecifications = new();

        internal Jpeg2000Info(byte[] data) {
            _isContainer = OfficeJpeg2000Header.IsJp2Container(data);
            if (_isContainer) {
                foreach ((string type, int start, int end) in ReadBoxes(data, 0, data.Length)) {
                    if (type != "jp2h") continue;
                    foreach ((string inner, int at, int stop) in ReadBoxes(data, start, end)) {
                        if (inner == "ihdr" && stop - at >= 11) {
                            _channels = data[at + 8] << 8 | data[at + 9];
                            _depth = data[at + 10] == 255 ? 0 : (data[at + 10] & 0x7F) + 1;
                            MaximumDepth = Math.Max(MaximumDepth, _depth);
                        } else if (inner == "bpcc") {
                            _hasVaryingDepth = true;
                            for (int index = at; index < stop; index++) MaximumDepth = Math.Max(MaximumDepth, (data[index] & 0x7F) + 1);
                        } else if (inner == "colr" && stop - at >= 3) {
                            _colorSpecifications.Add((data[at], data[at + 2], data[at] == 1 && stop - at >= 7 ? Read32(data, at + 3) : -1));
                        }
                    }
                }
            } else if (data.Length > 42 && data[0] == 0xFF && data[1] == 0x4F && data[2] == 0xFF && data[3] == 0x51) {
                // A codestream starts with its SIZ marker segment.
                _channels = data[40] << 8 | data[41];
                Width = Read32(data, 8) - Read32(data, 16);
                Height = Read32(data, 12) - Read32(data, 20);
                for (int channel = 0; channel < _channels && 42 + channel * 3 + 2 < data.Length; channel++) {
                    int at = 42 + channel * 3;
                    int depth = data[at];
                    if (channel == 0) _depth = depth;
                    _hasVaryingDepth |= depth != _depth || data[at + 1] != 1 || data[at + 2] != 1;
                    MaximumDepth = Math.Max(MaximumDepth, (depth & 0x7F) + 1);
                }
            }
        }

        private long Width { get; }
        private long Height { get; }
        internal int Channels => _channels;
        internal int MaximumDepth { get; }
        internal bool UsesCieJab => _colorSpecifications.Any(static specification => specification.Enumerated == 19);

        internal bool IsAllowed(bool hasColorSpace) {
            if (!_isContainer || _channels is not (1 or 3 or 4) || _hasVaryingDepth || _depth is < 1 or > 38) return false;
            if (hasColorSpace) return true;
            if (_colorSpecifications.Count == 0) return false;
            var best = _colorSpecifications.Count == 1 ? _colorSpecifications : _colorSpecifications.Where(static specification => specification.Approximation == 1).ToList();
            return best.Count == 1 && best[0].Method is 1 or 2 or 3 && best[0].Enumerated != 19;
        }

        internal byte[]? TryWrapCodestream(byte[] data) {
            if (_isContainer || _channels is not (1 or 3 or 4) || _hasVaryingDepth || Width is < 1 or > int.MaxValue || Height is < 1 or > int.MaxValue) return null;
            using var output = new MemoryStream(data.Length + 96);
            WriteBox(output, "jP  ", 0x0D, 0x0A, 0x87, 0x0A);
            WriteBox(output, "ftyp", (byte)'j', (byte)'p', (byte)'2', (byte)' ', 0, 0, 0, 0, (byte)'j', (byte)'p', (byte)'2', (byte)' ');
            using var header = new MemoryStream();
            WriteBox(header, "ihdr", (byte)(Height >> 24), (byte)(Height >> 16), (byte)(Height >> 8), (byte)Height,
                (byte)(Width >> 24), (byte)(Width >> 16), (byte)(Width >> 8), (byte)Width, 0, (byte)_channels, (byte)_depth, 7, 0, 0);
            // sRGB, greyscale or CMYK, which is how a codestream without a colour specification is drawn.
            WriteBox(header, "colr", 1, 0, 0, 0, 0, 0, (byte)(_channels == 1 ? 17 : _channels == 3 ? 16 : 12));
            WriteBox(output, "jp2h", header.ToArray());
            WriteBox(output, "jp2c", data);
            return output.ToArray();
        }

        private static void WriteBox(Stream output, string type, params byte[] content) {
            int length = content.Length + 8;
            output.Write(new[] { (byte)(length >> 24), (byte)(length >> 16), (byte)(length >> 8), (byte)length,
                (byte)type[0], (byte)type[1], (byte)type[2], (byte)type[3] }, 0, 8);
            output.Write(content, 0, content.Length);
        }

        private static IEnumerable<(string Type, int Start, int End)> ReadBoxes(byte[] data, int start, int end) {
            for (int at = start; at + 8 <= end;) {
                long length = Read32(data, at);
                string type = Encoding.ASCII.GetString(data, at + 4, 4);
                int content = at + 8;
                if (length == 1) {
                    if (at + 16 > end || Read32(data, at + 8) != 0) yield break;
                    length = Read32(data, at + 12);
                    content = at + 16;
                } else if (length == 0) {
                    length = end - at;
                }
                if (length < content - at || at + length > end) yield break;
                yield return (type, content, (int)(at + length));
                at = (int)(at + length);
            }
        }

        private static long Read32(byte[] data, int at) => (uint)(data[at] << 24 | data[at + 1] << 16 | data[at + 2] << 8 | data[at + 3]);
    }
}
