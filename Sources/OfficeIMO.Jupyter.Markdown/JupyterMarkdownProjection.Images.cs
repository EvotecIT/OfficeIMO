using System.Text;
using System.Text.Json;
using OfficeIMO.Drawing;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Jupyter.Markdown;

internal sealed partial class JupyterMarkdownProjection {
    private const int MaxImagePixels = 16_000_000;
    private static readonly string[] PreferredImageTypes = { "image/svg+xml", "image/png", "image/jpeg", "image/webp", "image/gif" };

    private sealed class CellImages {
        private const string AttachmentPrefix = "attachment:";
        private readonly JupyterMarkdownProjection _projection;
        private readonly JupyterCell? _cell;
        private readonly string _location;
        private readonly Dictionary<string, string?> _resolved = new(StringComparer.Ordinal);

        internal CellImages(JupyterMarkdownProjection projection, JupyterCell? cell, string location) {
            _projection = projection;
            _cell = cell;
            _location = location;
        }

        internal string? Resolve(string source) {
            _projection._cancellationToken.ThrowIfCancellationRequested();
            if (_resolved.TryGetValue(source, out string? cached)) return cached;
            string? result = source.StartsWith(AttachmentPrefix, StringComparison.OrdinalIgnoreCase)
                ? ResolveAttachment(source.Substring(AttachmentPrefix.Length))
                : source.StartsWith("data:", StringComparison.OrdinalIgnoreCase) ? ResolveData(source) : RejectReference();
            _resolved.Add(source, result);
            // Mixed Markdown and HTML is resolved twice, so a resolved image stands for itself.
            if (result != null) _resolved[result] = result;
            return result;
        }

        private string? RejectReference() {
            _projection.AddUnsupported("notebook-image-reference", _location,
                "The image has no supported cell-local attachment. External image references are not resolved.");
            return null;
        }

        private string? ResolveData(string source) {
            if (_projection.TryReadDataUri(source, out string imageUri)) return imageUri;
            _projection.AddUnsupported("notebook-embedded-image", _location, "An embedded image is unsupported, invalid, or exceeds the conversion limit.");
            return null;
        }

        private string? ResolveAttachment(string name) {
            IReadOnlyDictionary<string, JsonElement>? representations = null;
            if (_cell != null && !_cell.Attachments.TryGetValue(name, out representations)) {
                _cell.Attachments.TryGetValue(Uri.UnescapeDataString(name), out representations);
            }
            if (representations != null) {
                foreach (string mime in PreferredImageTypes) {
                    if (!representations.TryGetValue(mime, out JsonElement value)) continue;
                    if (_projection.TryGetImageUri(mime, value, out string imageUri)) return imageUri;
                    _projection.AddUnsupported("notebook-attachment-representation", _location,
                        "The referenced " + mime + " attachment representation is invalid or exceeds the conversion limit.");
                }
            }
            _projection.AddUnsupported("notebook-attachment-unavailable", _location,
                "The referenced attachment has no supported image representation in this cell.");
            return null;
        }
    }

    private bool TryGetImageUri(string mime, JsonElement item, out string uri) {
        uri = string.Empty;
        if (mime == "image/svg+xml") {
            if (!TryReadMultiline(item, _options.MaxImageBytes, out string svg)
                || Encoding.UTF8.GetByteCount(svg) > _options.MaxImageBytes) return false;
            return TryGetImageUri(mime, Encoding.UTF8.GetBytes(svg), out uri);
        }

        long base64Limit = (_options.MaxImageBytes + 2L) / 3L * 4L;
        if (!TryReadMultiline(item, (int)Math.Min(base64Limit, int.MaxValue), out string encoded)) return false;
        try {
            return TryGetImageUri(mime, OfficeBase64.FromBase64String(encoded), out uri);
        } catch (FormatException) {
            return false;
        }
    }

    private bool TryReadDataUri(string source, out string uri) {
        uri = string.Empty;
        int comma = source.IndexOf(',');
        if (comma < 0) return false;
        string[] header = source.Substring(5, comma - 5).Split(';');
        string mime = header[0].Trim().ToLowerInvariant();
        if (mime == "image/jpg") mime = "image/jpeg";
        bool base64 = header.Length > 1 && string.Equals(header[header.Length - 1].Trim(), "base64", StringComparison.OrdinalIgnoreCase);
        // Every byte takes at least 4/3 characters as base64 and at most 3 characters with percent signs.
        long maximum = base64 ? (_options.MaxImageBytes + 2L) / 3L * 4L : _options.MaxImageBytes * 3L;
        if (Array.IndexOf(PreferredImageTypes, mime) < 0 || source.Length - comma - 1L > maximum) return false;
        try {
            byte[] bytes = base64 ? OfficeBase64.FromBase64String(source, comma + 1)
                : Encoding.UTF8.GetBytes(Uri.UnescapeDataString(source.Substring(comma + 1)));
            return TryGetImageUri(mime, bytes, out uri);
        } catch (FormatException) {
            return false;
        }
    }

    private bool TryGetImageUri(string mime, byte[] bytes, out string uri) {
        uri = string.Empty;
        if (bytes.Length > _options.MaxImageBytes) return false;
        if (mime == "image/svg+xml") {
            var svgOptions = new OfficeSvgDrawingReaderOptions { CancellationToken = _cancellationToken };
            if (!OfficeSvgDrawingReader.TryRead(bytes, svgOptions, out OfficeDrawing? drawing, out int omissions)
                || drawing == null || drawing.Elements.Count == 0 || omissions != 0) return false;
            // Re-export the bounded drawing rather than letting its original XML flow into
            // downloadable HTML or office documents as a data-URI resource.
            byte[] safeSvg = OfficeDrawingSvgExporter.ToSvgBytes(drawing);
            if (safeSvg.Length > _options.MaxImageBytes) return false;
            uri = "data:image/svg+xml;base64," + Convert.ToBase64String(safeSvg);
            return true;
        }

        if (!OfficeImageReader.TryIdentifyByContent(bytes, null, out OfficeImageInfo info)
            || info.Width < 1 || info.Height < 1 || (long)info.Width * info.Height > MaxImagePixels
            || !string.Equals(info.ContentType, mime, StringComparison.Ordinal)) return false;
        if (!_options.WebTarget && (mime is "image/gif" or "image/webp")) {
            // PDF and Word documents hold PNG and JPEG pictures.
            if (!OfficeImagePngConverter.TryConvertToPng(bytes, out bytes) || bytes.Length > _options.MaxImageBytes) return false;
            mime = "image/png";
        }
        uri = "data:" + mime + ";base64," + Convert.ToBase64String(bytes);
        return true;
    }
}
