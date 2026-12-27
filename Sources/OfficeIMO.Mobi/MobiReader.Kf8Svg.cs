using System.Xml;
using System.Xml.Linq;
using AngleSharp.Dom;
using OfficeIMO.Epub;

namespace OfficeIMO.Mobi;

internal static partial class MobiReader {
    private static readonly XNamespace Svg = "http://www.w3.org/2000/svg";
    private static readonly XNamespace XLink = "http://www.w3.org/1999/xlink";
    private static readonly HashSet<string> StaticSvgElements = new(StringComparer.Ordinal) {
        "svg", "g", "defs", "symbol", "use", "image", "path", "rect", "circle", "ellipse", "line",
        "polyline", "polygon", "text", "tspan", "textPath", "title", "desc", "linearGradient", "radialGradient",
        "stop", "clipPath", "mask", "pattern", "marker", "style"
    };
    private static readonly HashSet<string> StaticSvgAttributes = new(StringComparer.Ordinal) {
        "id", "class", "role", "aria-label", "aria-labelledby", "aria-describedby",
        "width", "height", "x", "y", "x1", "x2", "y1", "y2", "cx", "cy", "r", "rx", "ry", "fx", "fy",
        "viewBox", "preserveAspectRatio", "transform", "opacity", "display", "visibility", "overflow",
        "d", "points", "fill", "fill-opacity", "fill-rule", "stroke", "stroke-opacity", "stroke-width",
        "stroke-dasharray", "stroke-dashoffset", "stroke-linecap", "stroke-linejoin", "stroke-miterlimit",
        "clip-path", "clip-rule", "clipPathUnits", "mask", "maskUnits", "maskContentUnits",
        "gradientUnits", "gradientTransform", "spreadMethod", "offset", "stop-color", "stop-opacity",
        "patternUnits", "patternContentUnits", "patternTransform", "marker-start", "marker-mid", "marker-end",
        "markerWidth", "markerHeight", "markerUnits", "refX", "refY", "orient",
        "font-family", "font-size", "font-weight", "font-style", "text-anchor", "dx", "dy", "rotate",
        "textLength", "lengthAdjust", "startOffset", "color", "dominant-baseline"
    };

    private sealed partial class Projection {
        private XElement? ReadSvg(string text, string location, int depth) {
            try {
                using var reader = XmlReader.Create(new StringReader(text.TrimStart('\uFEFF')), new XmlReaderSettings {
                    DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = MobiHeader.MaximumExpandedText
                });
                reader.MoveToContent();
                if (reader.LocalName != "svg" || (reader.NamespaceURI.Length != 0 && reader.NamespaceURI != Svg.NamespaceName))
                    throw new XmlException("Expected an SVG document.");
                // Read bounded elements iteratively before handing the tree to the recursive projection.
                using var subtree = reader.ReadSubtree();
                int elements = 0;
                while (subtree.Read()) {
                    token.ThrowIfCancellationRequested();
                    if (subtree.Depth > MaximumBodyDepth || (subtree.NodeType == XmlNodeType.Element && ++elements > 150_000))
                        throw new XmlException("The SVG exceeds the node or depth limit.");
                }
                using var input = XmlReader.Create(new StringReader(text.TrimStart('\uFEFF')), reader.Settings!);
                XElement svg = XElement.Load(input, LoadOptions.PreserveWhitespace);
                return ProjectSvg(svg, location, depth);
            } catch (XmlException error) {
                Warn("MOBI_SVG_OMITTED", "A Kindle SVG flow could not be read. " + error.Message, location);
                return null;
            }
        }

        private XElement ProjectSvg(XElement source, string location, int depth = 0, MarkupPart? part = null) {
            bool omitted = false;
            XElement projected = Copy(source)!;
            var ids = new HashSet<string>(StringComparer.Ordinal);
            foreach (XElement element in projected.DescendantsAndSelf()) {
                if (element.Attribute("id") is { } id && !ids.Add(id.Value)) {
                    id.Remove();
                    omitted = true;
                }
            }
            if (part == null) {
                ReconcileSvgReferences(projected, ids, location);
            }
            if (omitted) Warn("MOBI_SVG_CONTENT_OMITTED", "A Kindle SVG contained unsupported content or a missing resource.", location);
            return projected;

            XElement? Copy(XElement element) {
                token.ThrowIfCancellationRequested();
                string name = element.Name.LocalName;
                if ((element.Name.Namespace != Svg && element.Name.Namespace != XNamespace.None) || !StaticSvgElements.Contains(name)) {
                    omitted = true;
                    return null;
                }
                var target = new XElement(Svg + name);
                foreach (XAttribute attribute in element.Attributes()) {
                    if (attribute.IsNamespaceDeclaration) continue;
                    string local = attribute.Name.LocalName;
                    string value = XmlText(attribute.Value);
                    if ((attribute.Name.Namespace == XLink || attribute.Name.Namespace == XNamespace.None) && local == "href") {
                        string? targetHref = name == "image" ? ResolveImage(value, depth)?.Href
                            : value.Length > 1 && value[0] == '#' && (part != null || IsXmlId(value.Substring(1))) ? value : null;
                        if (targetHref != null) target.SetAttributeValue(XLink + "href", targetHref);
                        else omitted = true;
                    } else if ((attribute.Name == XNamespace.Xml + "lang" || attribute.Name == "lang") &&
                        EpubLanguageTag.IsWellFormed(value)) {
                        target.SetAttributeValue(XNamespace.Xml + "lang", value);
                    } else if (name == "style" && attribute.Name == "media") {
                        target.SetAttributeValue("media", value);
                    } else if (attribute.Name.Namespace == XNamespace.None && local == "style") {
                        string css = RewriteCss(value, location, inline: true, depth: depth, part: part, remapIds: part != null);
                        if (css.Length != 0) target.SetAttributeValue("style", XmlText(css));
                    } else if (attribute.Name.Namespace == XNamespace.None && StaticSvgAttributes.Contains(local) &&
                        (local != "id" || IsXmlId(value))) {
                        if (local is "fill" or "stroke" or "clip-path" or "mask" or "marker-start" or "marker-mid" or "marker-end") {
                            // Presentation attributes can carry CSS url() references as well.
                            CopyPresentationAttribute(target, local, value);
                        } else {
                            target.SetAttributeValue(local, value);
                        }
                    } else {
                        omitted = true;
                    }
                }
                if (name == "style") {
                    target.Value = XmlText(RewriteCss(element.Value, location, depth: depth, part: part, remapIds: part != null));
                } else {
                    foreach (XNode node in element.Nodes()) {
                        if (node is XElement child) target.Add(Copy(child));
                        else if (node is XText textNode) target.Add(new XText(XmlText(textNode.Value)));
                    }
                }
                return target;
            }

            void CopyPresentationAttribute(XElement target, string name, string value) {
                // Use the CSS tokenizer on a single declaration. A semicolon cannot be part
                // of a supported SVG presentation attribute and must not introduce another declaration.
                if (value.IndexOf(';') >= 0) { omitted = true; return; }
                string rewritten = RewriteCss(name + ":" + value, location, inline: true, depth: depth, part: part, remapIds: part != null);
                if (rewritten.Length > name.Length + 2)
                    target.SetAttributeValue(name, XmlText(rewritten.Substring(name.Length + 1, rewritten.Length - name.Length - 2)));
            }
        }

        private void ReconcileSvgReferences(XElement root, HashSet<string> ids, string location, MarkupPart? part = null) {
            foreach (XElement element in root.DescendantsAndSelf().Where(element => element.Name.Namespace == Svg)) {
                token.ThrowIfCancellationRequested();
                if (element.Attribute(XLink + "href") is { } href && href.Value.StartsWith("#", StringComparison.Ordinal)) {
                    if (Resolve(Uri.UnescapeDataString(href.Value.Substring(1)), fragment: true) is { } target)
                        href.Value = "#" + Uri.EscapeDataString(target);
                    else Remove(href);
                }
                foreach (XAttribute relationship in EpubContentIdentifiers.GetReferenceAttributes(element).ToArray()) {
                    var targets = new List<string>();
                    foreach (string original in EpubContentIdentifiers.GetReferenceIds(relationship)) {
                        token.ThrowIfCancellationRequested();
                        if (Resolve(original) is { } target) targets.Add(target);
                        else WarnMissingTarget();
                    }
                    if (targets.Count == 0) relationship.Remove();
                    else relationship.Value = string.Join(" ", targets);
                }
            }

            string? Resolve(string original, bool fragment = false) {
                string target = (fragment ? part?.ResolveFragment(original) : part?.ResolveId(original)) ?? original;
                return ids.Contains(target) ? target : null;
            }

            void Remove(XAttribute attribute) {
                attribute.Remove();
                WarnMissingTarget();
            }

            void WarnMissingTarget() =>
                Warn("MOBI_SVG_CONTENT_OMITTED", "An SVG identifier reference could not be resolved.", location);
        }

        private EpubManifestItem? ResolveImage(string? reference, int depth = 0) {
            if (KindleResourceNumber(reference, EmbedPrefix, out int index) && _images.TryGetValue(index, out EpubManifestItem? image)) {
                _usedImages.Add(index);
                return image;
            }
            return GetFlow(reference, "image/svg+xml", depth);
        }

        private object RenderInlineSvg(IElement source, MarkupPart part) {
            XElement markup = CopyDom(source);
            XElement result = ProjectSvg(markup, part.File, part: part);
            // Keep stable IDs for inbound links, including targets on omitted SVG elements.
            var retained = new HashSet<string>(result.DescendantsAndSelf().Attributes("id").Select(a => a.Value), StringComparer.Ordinal);
            var anchors = source.QuerySelectorAll("*").Prepend(source).Select(part.Anchor)
                .OfType<string>().Where(id => !retained.Contains(id));
            return new object[] { result, anchors.Select(id => new XElement("span", new XAttribute("id", id))) };

            XElement CopyDom(IElement element) {
                token.ThrowIfCancellationRequested();
                var svgNode = new XElement(XName.Get(IsXmlId(element.LocalName) ? element.LocalName : XmlConvert.EncodeLocalName(element.LocalName), element.NamespaceUri ?? string.Empty));
                foreach (IAttr attribute in element.Attributes) {
                    if (!IsXmlId(attribute.LocalName) || attribute.Name == "xmlns" || attribute.LocalName == "id") continue;
                    svgNode.SetAttributeValue(XName.Get(attribute.LocalName, attribute.NamespaceUri ?? string.Empty), XmlText(attribute.Value));
                }
                if (part.Anchor(element) is { } id) svgNode.SetAttributeValue("id", id);
                foreach (INode child in element.ChildNodes) {
                    if (child is IElement nested) svgNode.Add(CopyDom(nested));
                    else if (child is IText data) svgNode.Add(new XText(XmlText(data.Data)));
                }
                return svgNode;
            }
        }
    }
}
