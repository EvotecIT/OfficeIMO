using System.Xml;
using System.Xml.Linq;
using AngleSharp.Dom;
using OfficeIMO.Core.Internal;
using OfficeIMO.Epub;
using OfficeIMO.Html;

namespace OfficeIMO.Mobi;

internal static partial class MobiReader {
    private sealed partial class Projection {
        private readonly Dictionary<string, string> _remappedIds = new(StringComparer.Ordinal);
        private readonly HashSet<string> _replacementIds = new(StringComparer.Ordinal);
        private static readonly char[] IdWhitespace = { ' ', '\t', '\n', '\r', '\f' };

        private void InitializeMarkupAnchors(MarkupPart[] parts, bool preserveIds) {
            var reserved = new HashSet<string>(StringComparer.Ordinal);
            if (preserveIds) {
                var normalize = new SortedSet<string>(StringComparer.Ordinal);
                foreach (MarkupPart part in parts) {
                    if (part.Body.ParentElement is { } root) Collect(root);
                    foreach (IElement element in part.Elements) Collect(element);
                }
                // A linked stylesheet can be shared by multiple chapters. Give
                // each nonconforming authored ID one collision-free replacement.
                int generated = 0;
                foreach (string original in normalize) {
                    token.ThrowIfCancellationRequested();
                    string replacement;
                    do { replacement = "mobi-id-" + Number(++generated); }
                    while (!reserved.Add(replacement));
                    _remappedIds.Add(original, replacement);
                    _replacementIds.Add(replacement);
                }

                void Collect(IElement element) {
                    token.ThrowIfCancellationRequested();
                    if (element.GetAttribute("id") is not { Length: > 0 } id) return;
                    reserved.Add(id);
                    if (!(element.NamespaceUri == Svg.NamespaceName ? IsXmlId(id) : IsContentId(id)))
                        normalize.Add(id);
                }
            }

            foreach (MarkupPart part in parts)
                part.InitializeAnchors(preserveIds ? _remappedIds : null, reserved, token);
        }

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

            // Cache invalid encodings and also break recursive references to an in-progress flow.
            _flowItems[index] = null;
            string id = "flow-" + Number(index);
            var bytes = _kindle.Flow(index);
            if (!MobiHeader.TryDecode(selected.Encoding, bytes, out string text)) {
                Warn("MOBI_FLOW_ENCODING_OMITTED", "A Kindle flow could not be decoded.", id);
                return null;
            }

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

        private string RewriteCss(string css, string location, bool inline = false, int depth = 0, MarkupPart? part = null, bool remapIds = true) {
            Func<string, string>? selectorRewrite = remapIds && _remappedIds.Count != 0 ? RewriteSelector : null;
            return new Kf8ReadStyles(Resolve, () => Warn("MOBI_STYLE_OMITTED",
                "A Kindle stylesheet contains unsupported syntax or an unavailable resource.", location), token,
                selectorRewrite).Rewrite(css, inline);

            string RewriteSelector(string selector) {
                try {
                    // Rewrite one rule at a time so unsupported selectors do not undo other ID edits.
                    string rule = HtmlCssIdSelectorRewriter.Rewrite(selector + "{}", _remappedIds, token,
                        RewriteAttribute, MobiHeader.MaximumExpandedText, _replacementIds);
                    return rule.Substring(0, rule.Length - 2);
                } catch (NotSupportedException) {
                    Warn("MOBI_STYLE_OMITTED", "Some Kindle stylesheet selectors could not be matched to normalized IDs.", location);
                    return selector;
                }
            }

            HtmlCssAttributeSelectorEdit RewriteAttribute(string name, string operation, string value, string? elementType) {
                if (operation.Length == 0) return HtmlCssAttributeSelectorEdit.Operand(value);
                if (name.Equals("id", StringComparison.OrdinalIgnoreCase) && operation == "=")
                    return HtmlCssAttributeSelectorEdit.Operand(_remappedIds.TryGetValue(value, out string? target) ? target : value);
                throw new NotSupportedException("The attribute selector needs source-to-EPUB relationship mapping.");
            }

            string? Resolve(string reference, bool stylesheet) {
                if (stylesheet) return GetFlow(reference, "text/css", depth)?.Href;
                if (reference.Length > 1 && reference[0] == '#') {
                    string id = reference.Substring(1);
                    string decoded = Uri.UnescapeDataString(id);
                    string target = part?.ResolveFragment(decoded) ??
                        (remapIds && _remappedIds.TryGetValue(decoded, out string? replacement) ? replacement : decoded);
                    if (IsContentId(target)) return "#" + Uri.EscapeDataString(target);
                }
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

        internal static bool IsContentId(string value) =>
            value.Length is > 0 and <= 512 && value.IndexOfAny(IdWhitespace) < 0 && XmlText(value) == value;

        private XElement? ProjectKindleStyle(IElement source, MarkupPart part) {
            string css = RewriteCss(source.TextContent, part.File, part: part);
            if (css.Length == 0) return null;
            var style = new XElement(EpubPublication.Html + "style", XmlText(css));
            if (source.GetAttribute("media") is { Length: > 0 } media) style.SetAttributeValue("media", XmlText(media));
            return style;
        }

        private XElement[] ReadChapterStyles(IElement? head, MarkupPart part) {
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
                    if (ProjectKindleStyle(element, part) is { } style) result.Add(style);
                }
            }
            return result.ToArray();
        }

        private void ApplyKindlePresentation(IElement source, XElement target, MarkupPart part) {
            if (source.GetAttribute("class") is { Length: > 0 } classes)
                target.SetAttributeValue("class", XmlText(classes));
            if (source.GetAttribute("style") is { Length: > 0 } inline) {
                string css = RewriteCss(inline, part.File, inline: true, part: part);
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
            } catch (Exception error) when (error is OfficeLimitExceededException or InvalidDataException or NotSupportedException or OfficeDecompressionSizeLimitException) {
                Warn("MOBI_FONT_OMITTED", "The Kindle FONT record could not be decoded. " + error.Message, id);
            }
        }
    }
}
