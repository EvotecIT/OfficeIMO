using System.Xml;
using System.Xml.Linq;
using AngleSharp.Dom;
using OfficeIMO.Core.Internal;
using OfficeIMO.Epub;

namespace OfficeIMO.Mobi;

public static partial class MobiReader {
    private sealed partial class Projection {
        private const string EmbedPrefix = "kindle:embed:";
        private const string FlowPrefix = "kindle:flow:";
        private readonly Dictionary<int, EpubManifestItem> _fonts = new();
        private readonly Dictionary<int, EpubManifestItem?> _flowItems = new();
        private Kf8Content? _kindle;
        private EpubPublication? _flowBook;

        private static bool KindleResourceNumber(string? reference, string prefix, out int index) {
            index = 0;
            if (reference == null || !reference.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)) return false;
            ReadOnlySpan<char> tail = reference.AsSpan(prefix.Length);
            int end = tail.IndexOfAny('?', '#');
            return TryBase32(end < 0 ? tail : tail.Slice(0, end), out index) && index > 0;
        }

        private EpubManifestItem? GetFlow(string? reference, string mediaType, int depth = 0) {
            if (_kindle == null || !KindleResourceNumber(reference, FlowPrefix, out int index) || index >= _kindle.FlowCount)
                return null;
            if (_flowItems.TryGetValue(index, out EpubManifestItem? item))
                return item?.MediaType == mediaType ? item : null;
            if (depth >= 32) return null;

            string id = "flow-" + Number(index);
            var bytes = _kindle.Flow(index);
            if (!MobiHeader.TryDecode(selected.Encoding, bytes, out string text)) {
                Warn("MOBI_FLOW_ENCODING_OMITTED", "A Kindle flow could not be decoded.", id);
                return null;
            }

            // An in-progress entry prevents recursion through cyclic imports.
            _flowItems[index] = null;
            if (mediaType == "text/css") {
                string css = RewriteCss(text, id, depth: depth + 1);
                item = _flowBook!.AddStylesheet(id, "EPUB/" + id + ".css", css);
            } else if (mediaType == "image/svg+xml") {
                if (ReadSvg(text, id, depth + 1) is { } svg) {
                    if (svg.Attribute(XNamespace.Xml + "lang") == null)
                        svg.SetAttributeValue(XNamespace.Xml + "lang", _flowBook!.Language);
                    item = _flowBook!.AddResource(id, "EPUB/" + id + ".svg", mediaType,
                        Kf8Binary.Utf8.GetBytes(svg.ToString(SaveOptions.DisableFormatting)));
                }
            }
            _flowItems[index] = item;
            return item;
        }

        private string RewriteCss(string css, string location, bool inline = false, int depth = 0, bool localFragments = true) {
            return new Kf8ReadStyles(Resolve, () => Warn("MOBI_STYLE_OMITTED",
                "A Kindle stylesheet contains unsupported syntax or an unavailable resource.", location), token).Rewrite(css, inline);

            string? Resolve(string reference, bool stylesheet) {
                if (stylesheet) return GetFlow(reference, "text/css", depth)?.Href;
                if (localFragments && reference.Length > 1 && reference[0] == '#' &&
                    IsXmlId(reference.Substring(1))) return reference;
                if (KindleResourceNumber(reference, EmbedPrefix, out int index)) {
                    if (_fonts.TryGetValue(index, out EpubManifestItem? font)) return font.Href;
                    if (_images.TryGetValue(index, out EpubManifestItem? image)) return image.Href;
                }
                return GetFlow(reference, "image/svg+xml", depth)?.Href;
            }
        }

        internal static bool IsXmlId(string value) {
            if (value.Length == 0 || value.Length > 512) return false;
            try { XmlConvert.VerifyNCName(value); return true; }
            catch (XmlException) { return false; }
        }

        private XElement[] ReadChapterStyles(IElement? head, string location) {
            if (head == null) return Array.Empty<XElement>();
            var result = new List<XElement>();
            foreach (IElement element in head.Children) {
                token.ThrowIfCancellationRequested();
                if (element.LocalName == "link" && (element.GetAttribute("rel") ?? "").Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)
                    .Contains("stylesheet", StringComparer.OrdinalIgnoreCase)) {
                    string? href = element.GetAttribute("href");
                    if (GetFlow(href, "text/css") is { } style) {
                        var link = new XElement(EpubPublication.Html + "link",
                            new XAttribute("rel", "stylesheet"), new XAttribute("href", style.Href));
                        if (element.GetAttribute("media") is { Length: > 0 } media) link.SetAttributeValue("media", XmlText(media));
                        result.Add(link);
                    } else if (!string.IsNullOrWhiteSpace(href)) {
                        Warn("MOBI_STYLE_OMITTED", "A Kindle stylesheet link could not be resolved.", href);
                    }
                } else if (element.LocalName == "style" && !string.IsNullOrWhiteSpace(element.TextContent)) {
                    string css = RewriteCss(element.TextContent, location);
                    if (css.Length != 0) result.Add(new XElement(EpubPublication.Html + "style", XmlText(css)));
                }
            }
            return result.ToArray();
        }

        private void ApplyKindlePresentation(IElement source, XElement target, string location) {
            if (source.GetAttribute("class") is { Length: > 0 } classes)
                target.SetAttributeValue("class", XmlText(classes));
            if (source.GetAttribute("style") is { Length: > 0 } inline) {
                string css = RewriteCss(inline, location, inline: true);
                if (css.Length != 0) target.SetAttributeValue("style", XmlText(css));
            }
        }

        private int _fontBytes;

        private void AddFont(EpubPublication book, int index, ReadOnlySpan<byte> record) {
            string id = "font-" + Number(index);
            try {
                int length = PalmDatabase.Number(record, 4);
                int budget = 32 * 1024 * 1024 - _fontBytes;
                // Corrupt font records also spend the aggregate decode budget.
                if (length <= budget && length <= Kf8FontRecord.MaximumFontBytes) _fontBytes += length;
                byte[] bytes = Kf8FontRecord.Read(record, budget, token);
                if (Kf8FontRecord.MediaType(bytes) is not { } mediaType) {
                    Warn("MOBI_FONT_OMITTED", "The Kindle FONT record does not contain a supported TrueType or OpenType font.", id);
                    return;
                }
                _fonts.Add(index, book.AddResource(id, "EPUB/" + id + (mediaType == "font/ttf" ? ".ttf" : ".otf"), mediaType, bytes));
            } catch (Exception error) when (error is InvalidDataException or NotSupportedException or OfficeDecompressionSizeLimitException) {
                Warn("MOBI_FONT_OMITTED", "The Kindle FONT record could not be decoded. " + error.Message, id);
            }
        }
    }
}
