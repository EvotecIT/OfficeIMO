using System.Xml;
using System.Xml.Linq;
using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private Dictionary<string, IElement>? _documentSvgTargets;

    /// <summary>
    /// Adds the parts of other inline drawings that a drawing refers to, such as the symbols of an icon sprite or a
    /// shared gradient. A reference stays inside the HTML document, but the drawing is read on its own.
    /// </summary>
    private void AppendReferencedDocumentSvg(IElement element, XElement svg) {
        var known = new HashSet<string>(svg.DescendantsAndSelf().Select(item => (string?)item.Attribute("id")).OfType<string>(), StringComparer.Ordinal);
        var pending = new Queue<string>(ReadSvgReferences(svg));
        XElement? definitions = null;
        while (pending.Count > 0) {
            string id = pending.Dequeue();
            if (!known.Add(id) || !DocumentSvgTargets().TryGetValue(id, out IElement? target) || ContainsElementOrSelf(target, element)) continue;
            IElement[] sources = new[] { target }.Concat(target.QuerySelectorAll("*")).ToArray();
            ChargeLayoutOperations(sources.Length, "shared inline SVG content");
            XElement copy = ParseInlineSvg(target.OuterHtml);
            XElement[] copies = copy.DescendantsAndSelf().ToArray();
            for (int index = 0; index < Math.Min(sources.Length, copies.Length); index++) {
                if (!_computedStyles.Elements.TryGetValue(sources[index], out HtmlComputedStyle? computed)) continue;
                // Inherited values come from where the content is used, not from where it is defined.
                string style = BuildInlineSvgComputedStyle(computed, null, includeInherited: false);
                if (style.Length > 0) copies[index].SetAttributeValue("style", style);
            }
            foreach (XElement item in copies) {
                if ((string?)item.Attribute("id") is { } childId) known.Add(childId);
            }
            if (definitions == null) svg.AddFirst(definitions = new XElement(svg.Name.Namespace + "defs"));
            definitions.Add(copy);
            foreach (string reference in ReadSvgReferences(copy)) pending.Enqueue(reference);
        }
    }

    /// <summary>HTML needs no declaration for the xlink prefix, so serialized drawings can use it without one.</summary>
    private static XElement ParseInlineSvg(string source) {
        var names = new XmlNamespaceManager(new NameTable());
        names.AddNamespace("xlink", "http://www.w3.org/1999/xlink");
        using var text = new StringReader(source);
        using XmlReader reader = XmlReader.Create(text, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null },
            new XmlParserContext(null, names, null, XmlSpace.None));
        return XElement.Load(reader, LoadOptions.PreserveWhitespace);
    }

    private Dictionary<string, IElement> DocumentSvgTargets() {
        if (_documentSvgTargets != null) return _documentSvgTargets;
        var targets = new Dictionary<string, IElement>(StringComparer.Ordinal);
        foreach (IElement target in _document.QuerySelectorAll("svg [id]")) {
            if (target.Id is { Length: > 0 } id && !targets.ContainsKey(id)) targets[id] = target;
        }
        return _documentSvgTargets = targets;
    }

    private static IEnumerable<string> ReadSvgReferences(XElement root) {
        foreach (XElement item in root.DescendantsAndSelf()) {
            foreach (XAttribute attribute in item.Attributes()) {
                string value = attribute.Value;
                if (attribute.Name.LocalName == "href") {
                    if (item.Name.LocalName != "a" && value.Length > 1 && value[0] == '#') yield return value.Substring(1);
                    continue;
                }
                for (int start = value.IndexOf("url(", StringComparison.OrdinalIgnoreCase); start >= 0;
                     start = value.IndexOf("url(", start + 4, StringComparison.OrdinalIgnoreCase)) {
                    int end = value.IndexOf(')', start);
                    if (end < 0) break;
                    string target = value.Substring(start + 4, end - start - 4).Trim().Trim('"', '\'');
                    if (target.Length > 1 && target[0] == '#') yield return target.Substring(1);
                }
            }
        }
    }
}
