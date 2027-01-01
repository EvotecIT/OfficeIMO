using System.Xml;
using System.Xml.Linq;
using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private const string SharedSvgWork = "shared inline SVG content";
    private Dictionary<string, IElement>? _documentSvgTargets;
    private readonly Dictionary<IElement, SharedSvgContent> _sharedSvgContent = new();

    /// <summary>
    /// Adds the parts of other inline drawings that a drawing refers to, such as the symbols of an icon sprite or a
    /// shared gradient. A reference stays inside the HTML document, but the drawing is read on its own.
    /// </summary>
    /// <returns>Whether a link in the added parts was resolved.</returns>
    private bool AppendReferencedDocumentSvg(IElement element, XElement svg) {
        var pending = new Queue<string>(ReadSvgReferences(svg));
        if (pending.Count == 0) return false;
        var known = new HashSet<string>(ReadSvgIds(svg), StringComparer.Ordinal);
        XElement? definitions = null;
        bool resolvesLinks = false;
        while (pending.Count > 0) {
            string id = pending.Dequeue();
            if (!known.Add(id) || !DocumentSvgTargets().TryGetValue(id, out IElement? target) || ContainsElementOrSelf(target, element)) continue;
            SharedSvgContent shared;
            try {
                shared = ReadSharedSvgContent(target);
            } catch (XmlException) {
                // The drawing is still painted, with its links resolved, without a part that is not well-formed XML.
                continue;
            }
            // Every use adds the whole part to its drawing.
            ChargeLayoutOperations(shared.Work, SharedSvgWork);
            resolvesLinks |= shared.ResolvesLinks;
            known.UnionWith(shared.Ids);
            if (definitions == null) svg.AddFirst(definitions = new XElement(svg.Name.Namespace + "defs"));
            definitions.Add(new XElement(shared.Content));
            foreach (string reference in shared.References) pending.Enqueue(reference);
        }
        return resolvesLinks;
    }

    private SharedSvgContent ReadSharedSvgContent(IElement target) {
        HtmlRenderStyleResolver.LengthContext context = _styleResolver.CurrentLengthContext;
        if (_sharedSvgContent.TryGetValue(target, out SharedSvgContent? known) && known.Context.Equals(context)) return known;
        string source = target.OuterHtml;
        IElement[] sources = new[] { target }.Concat(target.QuerySelectorAll("*")).ToArray();
        long work = sources.Length + source.Length / SvgCharactersPerOperation;
        ChargeLayoutOperations(work, SharedSvgWork);
        XElement content = ParseInlineSvg(source);
        XElement[] elements = content.DescendantsAndSelf().ToArray();
        bool resolvesLinks = false;
        for (int index = 0; index < Math.Min(sources.Length, elements.Length); index++) {
            resolvesLinks |= ResolveInlineSvgLinks(sources[index], elements[index]);
            if (!_computedStyles.Elements.TryGetValue(sources[index], out HtmlComputedStyle? computed)) continue;
            // Inherited values come from where the content is used, not from where it is defined.
            string style = BuildInlineSvgComputedStyle(computed, null, includeInherited: false);
            string? fontSize = ReadSharedSvgFontSize(computed);
            if (fontSize != null) style += (style.Length > 0 ? ";" : string.Empty) + "font-size:" + fontSize;
            if (style.Length > 0) elements[index].SetAttributeValue("style", style);
        }
        var shared = new SharedSvgContent(content, work, context, resolvesLinks, ReadSvgIds(content).ToArray(), ReadSvgReferences(content).ToArray());
        // Resolving a link can report a diagnostic, so content with links is read again each time.
        if (!resolvesLinks) _sharedSvgContent[target] = shared;
        return shared;
    }

    /// <summary>The font size that shared content sets itself. Sizes relative to the text around it depend on where it is used.</summary>
    private string? ReadSharedSvgFontSize(HtmlComputedStyle computed) {
        if (!HasSpecifiedSvgFontSize(computed) || computed.IsInheritedValue("font-size")) return null;
        string value = computed.GetValue("font-size").Trim().ToLowerInvariant();
        bool relative = value.EndsWith("%", StringComparison.Ordinal) || value is "smaller" or "larger"
            || value.EndsWith("em", StringComparison.Ordinal) && !value.EndsWith("rem", StringComparison.Ordinal);
        if (relative) return value;
        double size = computed.IsResetValue("font-size") ? _options.DefaultFontSize
            : _styleResolver.ResolveFontSize(value, _styleResolver.RootFontSize, _styleResolver.RootFontSize);
        return OfficeIMO.Core.Internal.OfficeRoundTripText.Format(size, System.Globalization.CultureInfo.InvariantCulture) + "px";
    }

    private sealed record SharedSvgContent(XElement Content, long Work, HtmlRenderStyleResolver.LengthContext Context, bool ResolvesLinks,
        IReadOnlyList<string> Ids, IReadOnlyList<string> References);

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

    private static IEnumerable<string> ReadSvgIds(XElement root) =>
        root.DescendantsAndSelf().Select(item => (string?)item.Attribute("id")).OfType<string>();

    private const int SvgCharactersPerOperation = 256;

    private IEnumerable<string> ReadSvgReferences(XElement root) {
        foreach (XElement item in root.DescendantsAndSelf()) {
            CheckCancellation();
            foreach (XAttribute attribute in item.Attributes()) {
                string value = attribute.Value;
                if (attribute.Name.LocalName == "href") {
                    if (item.Name.LocalName != "a" && OfficeSvgDrawingReader.TryReadLocalElementReference(value, out string id)) yield return id;
                    continue;
                }
                ChargeLayoutOperations(value.Length / SvgCharactersPerOperation, SharedSvgWork);
                int start = 0;
                while ((start = value.IndexOf("url(", start, StringComparison.OrdinalIgnoreCase)) >= 0) {
                    int end = value.IndexOf(')', start);
                    if (end < 0) break;
                    if (OfficeSvgDrawingReader.TryReadLocalUrlReference(value.Substring(start, end - start + 1), out string target)) yield return target;
                    start = end + 1;
                }
            }
        }
    }
}
