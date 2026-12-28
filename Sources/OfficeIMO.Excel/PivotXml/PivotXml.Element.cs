using System.Xml;
using System.Xml.Linq;

namespace OfficeIMO.Excel.PivotXml;

/// <summary>Spreadsheet pivot markup backed by a single XML tree, including extension and unfamiliar nodes.</summary>
internal partial class Element {
    internal static readonly XNamespace Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    internal static readonly XNamespace Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    internal static readonly XNamespace Excel2010 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
    private const string CompatibilityUri = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    internal static readonly XNamespace Compatibility = CompatibilityUri;
    internal static readonly XNamespace Excel2013 = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main";

    private XElement? _node;
    private bool? _standalone;
    private readonly XName _name;
    internal Action<Element>? Persist { get; set; }

    internal Element(XName name) => _name = name;

    internal XElement Node {
        get => _node ??= new XElement(_name);
        set => _node = value;
    }

    internal string LocalName => _name.LocalName;
    internal string NamespaceUri => _name.NamespaceName;
    internal virtual string[] AttributeOrder => Array.Empty<string>();
    internal virtual string[] ChildOrder => Array.Empty<string>();
    internal ChildCollection ChildElements => new(Node);

    internal readonly struct ChildCollection : IEnumerable<Element> {
        private readonly XElement _parent;
        internal ChildCollection(XElement parent) => _parent = parent;
        internal int Count => ProjectedChildren(_parent).Count();
        public IEnumerator<Element> GetEnumerator() => ProjectedChildren(_parent).Select(Wrap).GetEnumerator();
        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
    }
    internal string OuterXml {
        get {
            using var buffer = new StringWriter(System.Globalization.CultureInfo.InvariantCulture);
            using (XmlWriter writer = XmlWriter.Create(buffer, new XmlWriterSettings { OmitXmlDeclaration = true })) WriteTo(writer);
            return buffer.ToString();
        }
    }

    internal static T Wrap<T>(XElement element) where T : Element, new() => new T { Node = element };

    private static class ElementName<T> where T : Element, new() {
        internal static readonly XName Value = new T()._name;
    }

    internal IEnumerable<T> Elements<T>() where T : Element, new() =>
        ProjectedChildren(Node).Where(child => child.Name == ElementName<T>.Value).Select(Wrap<T>);
    internal IEnumerable<T> Descendants<T>() where T : Element, new() =>
        Node.Descendants(ElementName<T>.Value).Where(child => IsProjectedDescendant(child, Node, excludeExtensions: false)).Select(Wrap<T>);

    internal IEnumerable<T> ContentDescendants<T>() where T : Element, new() =>
        Node.Descendants(ElementName<T>.Value).Where(child => IsProjectedDescendant(child, Node, excludeExtensions: true)).Select(Wrap<T>);
    internal IEnumerable<Element> Descendants() =>
        Node.Descendants().Where(child => IsProjectedDescendant(child, Node, excludeExtensions: false)).Select(Wrap);
    internal T? GetFirstChild<T>() where T : Element, new() =>
        ProjectedChildren(Node).FirstOrDefault(child => child.Name == ElementName<T>.Value) is XElement child ? Wrap<T>(child) : null;

    internal void Append(params Element[] children) {
        foreach (Element child in children) Node.Add(child.Node);
    }

    internal T AppendChild<T>(T child) where T : Element {
        Node.Add(child.Node);
        return child;
    }

    protected void SetChild<T>(T? value) where T : Element, new() {
        XName name = ElementName<T>.Value;
        XElement? current = ProjectedChildren(Node).FirstOrDefault(child => child.Name == name);
        if (current != null) {
            if (value == null) current.Remove();
            else if (!ReferenceEquals(current, value.Node)) current.ReplaceWith(value.Node);
            return;
        }

        if (value == null) return;
        int rank = Array.IndexOf(ChildOrder, name.LocalName);
        XElement? preceding = null;
        if (rank >= 0) {
            foreach (XElement following in ProjectedChildren(Node)) {
                if (following.Name.Namespace != name.Namespace) continue;
                int followingRank = Array.IndexOf(ChildOrder, following.Name.LocalName);
                if (followingRank > rank) {
                    // A group belongs to the branch whose shared items were used to build it.
                    if (name == Main + "fieldGroup" && preceding?.Name == Main + "sharedItems"
                        && preceding.Parent is { } itemsParent && itemsParent != Node
                        && !following.Ancestors().Contains(itemsParent)) {
                        preceding.AddAfterSelf(value.Node);
                        return;
                    }
                    // When a branch contains both neighbors, insert between them inside that branch.
                    XElement parent = preceding?.Ancestors().FirstOrDefault(ancestor => following.Ancestors().Contains(ancestor)) ?? Node;
                    XElement anchor = following;
                    while (anchor.Parent != parent) anchor = anchor.Parent!;
                    anchor.AddBeforeSelf(value.Node);
                    return;
                }
                if (followingRank >= 0) preceding = following;
            }
        }
        (preceding?.Parent ?? Node).Add(value.Node);
    }

    internal void InsertAt(Element child, int index) {
        XElement? next = Node.Elements().ElementAtOrDefault(index);
        if (next == null) Node.Add(child.Node);
        else next.AddBeforeSelf(child.Node);
    }

    internal void InsertBefore<T>(T child, Element? reference) where T : Element {
        if (reference == null) Node.Add(child.Node);
        else reference.Node.AddBeforeSelf(child.Node);
    }
    internal void Remove() => Node.Remove();
    internal void RemoveAllChildren<T>() where T : Element, new() =>
        ProjectedChildren(Node).Where(child => child.Name == ElementName<T>.Value).Remove();
    internal Element CloneNode(bool deep) {
        XElement copy = deep ? new XElement(Node) : new XElement(_name, Node.Attributes());
        if (CompatibilitySupport(Node) is { } supportsNamespace) copy.AddAnnotation(supportsNamespace);
        return Wrap(copy);
    }
    internal void Save() => Persist?.Invoke(this);

    internal IReadOnlyList<XAttribute> GetAttributes() => Node.Attributes().Where(attribute => !attribute.IsNamespaceDeclaration).ToArray();

    internal string? Text(XName name) => (string?)Node.Attribute(name);
    protected bool? ReadBool(XName name) => Text(name) is string value ? XmlConvert.ToBoolean(value) : null;
    protected byte? ReadByte(XName name) => Text(name) is string value ? XmlConvert.ToByte(value) : null;
    protected int? ReadInt(XName name) => Text(name) is string value ? XmlConvert.ToInt32(value) : null;
    protected uint? ReadUint(XName name) => Text(name) is string value ? XmlConvert.ToUInt32(value) : null;
    protected long? ReadLong(XName name) => Text(name) is string value ? XmlConvert.ToInt64(value) : null;
    protected double? ReadDouble(XName name) => Text(name) is string value ? XmlConvert.ToDouble(value) : null;
    protected DateTime? ReadDateTime(XName name) => Text(name) is string value ? XmlConvert.ToDateTime(value, XmlDateTimeSerializationMode.RoundtripKind) : null;
    internal void Set(XName name, string? value) => Node.SetAttributeValue(name, value);
    protected void Set(XName name, bool? value) => Set(name, value.HasValue ? (value.Value ? "1" : "0") : null);
    protected void Set(XName name, byte? value) => Set(name, value.HasValue ? XmlConvert.ToString(value.Value) : null);
    protected void Set(XName name, int? value) => Set(name, value.HasValue ? XmlConvert.ToString(value.Value) : null);
    protected void Set(XName name, uint? value) => Set(name, value.HasValue ? XmlConvert.ToString(value.Value) : null);
    protected void Set(XName name, long? value) => Set(name, value.HasValue ? XmlConvert.ToString(value.Value) : null);
    protected void Set(XName name, double? value) => Set(name, value.HasValue ? XmlConvert.ToString(value.Value) : null);
    protected void Set(XName name, DateTime? value) => Set(name, value.HasValue ? XmlConvert.ToString(value.Value, XmlDateTimeSerializationMode.RoundtripKind) : null);

    private static string? DefaultPrefix(XNamespace ns) {
        if (ns == Main) return "x";
        if (ns == Relationships) return "r";
        if (ns == Excel2010) return "x14";
        if (ns == Excel2013) return "x15";
        if (ns == XNamespace.Xml) return "xml";
        return null;
    }

    internal void WriteTo(XmlWriter writer) {
        // Keep unfamiliar payloads scoped to their existing declarations. The part root also declares
        // descendant prefixes that have one unambiguous meaning across the entire part.
        var hoisted = new Dictionary<string, string>(StringComparer.Ordinal);
        var conflicts = new HashSet<string>(StringComparer.Ordinal);
        foreach (XAttribute declaration in Node.Descendants().SelectMany(node => node.Attributes()).Where(IsPrefixedDeclaration)) {
            string prefix = declaration.Name.LocalName;
            if (hoisted.TryGetValue(prefix, out string? previous) && previous != declaration.Value) conflicts.Add(prefix);
            else if (!hoisted.ContainsKey(prefix)) hoisted.Add(prefix, declaration.Value);
        }
        foreach (string conflict in conflicts) hoisted.Remove(conflict);
        foreach (XAttribute declaration in Node.Attributes().Where(IsPrefixedDeclaration)) hoisted.Remove(declaration.Name.LocalName);

        WriteStart(writer, hoisted);
        var parents = new Stack<XElement>();
        if (!Node.IsEmpty) parents.Push(Node);
        XNode? next = Node.FirstNode;
        while (parents.Count > 0) {
            if (next == null) {
                XElement parent = parents.Pop();
                writer.WriteFullEndElement();
                next = parent.NextNode;
                continue;
            }
            if (next is XElement child) {
                Wrap(child).WriteStart(writer, hoisted: null);
                if (!child.IsEmpty) {
                    parents.Push(child);
                    next = child.FirstNode;
                    continue;
                }
            } else {
                next.WriteTo(writer);
            }
            next = next.NextNode;
        }
    }

    private static bool IsPrefixedDeclaration(XAttribute attribute) => attribute.Name.Namespace == XNamespace.Xmlns;

    private void WriteStart(XmlWriter writer, Dictionary<string, string>? hoisted) {
        XElement node = Node;
        string? Prefix(XNamespace ns) {
            if (ns == XNamespace.None) return "";
            if (node.GetPrefixOfNamespace(ns) is { } prefix) return prefix;
            string? canonical = DefaultPrefix(ns);
            if (canonical != null && IsUsablePrefix(canonical, ns)) return canonical;
            string? inherited = writer.LookupPrefix(ns.NamespaceName);
            if (inherited != null && IsUsablePrefix(inherited, ns)) return inherited;
            if (canonical == null && inherited == null) return null;
            if (node.GetDefaultNamespace() == ns) return "";
            string stem = canonical ?? "ns";
            for (int suffix = 1; ; suffix++) {
                string generated = stem + suffix.ToString(System.Globalization.CultureInfo.InvariantCulture);
                if (IsUsablePrefix(generated, ns)) return generated;
            }
        }

        bool IsUsablePrefix(string prefix, XNamespace ns) {
            XNamespace? declared = prefix.Length == 0 ? (XNamespace?)node.GetDefaultNamespace() : node.GetNamespaceOfPrefix(prefix);
            return declared == null || declared == XNamespace.None || declared == ns;
        }
        string? elementPrefix = Prefix(node.Name.Namespace);
        writer.WriteStartElement(elementPrefix, node.Name.LocalName, node.Name.NamespaceName);
        if (hoisted != null) {
            foreach (var declaration in hoisted) {
                if (declaration.Key == elementPrefix && declaration.Value != node.Name.NamespaceName) continue;
                if (node.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration
                    && attribute.Name.NamespaceName != declaration.Value && Prefix(attribute.Name.Namespace) == declaration.Key)) continue;
                writer.WriteAttributeString("xmlns", declaration.Key, XNamespace.Xmlns.NamespaceName, declaration.Value);
            }
        }
        foreach (XAttribute declaration in node.Attributes().Where(attribute => attribute.IsNamespaceDeclaration)) {
            if (IsPrefixedDeclaration(declaration)) {
                writer.WriteAttributeString("xmlns", declaration.Name.LocalName, XNamespace.Xmlns.NamespaceName, declaration.Value);
            } else if (declaration.Value != Main.NamespaceName || string.IsNullOrEmpty(Prefix(Main))) {
                writer.WriteAttributeString("xmlns", declaration.Value);
            }
        }
        foreach (XAttribute attribute in node.Attributes().Where(a => !a.IsNamespaceDeclaration).OrderBy(AttributeRank))
            writer.WriteAttributeString(Prefix(attribute.Name.Namespace), attribute.Name.LocalName, attribute.Name.NamespaceName, attribute.Value);
        if (node.IsEmpty) writer.WriteEndElement();
    }

    private int AttributeRank(XAttribute attribute) {
        if (attribute.Name.Namespace == Compatibility) return int.MaxValue;
        int rank = attribute.Name.Namespace == XNamespace.None || attribute.Name.Namespace == Relationships
            ? Array.IndexOf(AttributeOrder, attribute.Name.LocalName) : -1;
        return rank < 0 ? int.MaxValue - 1 : rank;
    }

    internal static T? Read<T>(Stream stream, long maximumCharacters, Func<string, bool>? supportsNamespace = null) where T : Element, new() {
        if (stream.CanSeek && stream.Length == 0) return null;
        using var reader = XmlReader.Create(stream, ReadSettings(maximumCharacters));
        return Read<T>(reader, supportsNamespace);
    }

    internal static T? Read<T>(string markup, long maximumCharacters, Func<string, bool>? supportsNamespace = null) where T : Element, new() {
        if (markup.Length == 0) return null;
        using var input = new StringReader(markup);
        using var reader = XmlReader.Create(input, ReadSettings(maximumCharacters));
        return Read<T>(reader, supportsNamespace);
    }

    private static XmlReaderSettings ReadSettings(long maximumCharacters) =>
        new() { DtdProcessing = DtdProcessing.Prohibit, MaxCharactersInDocument = maximumCharacters };

    private static T? Read<T>(XmlReader reader, Func<string, bool>? supportsNamespace) where T : Element, new() {
        XDocument document = XDocument.Load(reader, LoadOptions.PreserveWhitespace);
        if (document.Root is not { } root) return null;
        NormalizeStrictNamespaces(root);
        if (root.Name != ElementName<T>.Value) return null;
        if (supportsNamespace != null) {
            ValidateRequiredNamespaces(root, supportsNamespace);
            root.AddAnnotation(supportsNamespace);
        }
        T result = Wrap<T>(root);
        result._standalone = document.Declaration?.Standalone switch {
            "yes" => true,
            "no" => false,
            _ => null
        };
        return result;
    }

    internal byte[] ToBytes() {
        using var bytes = new MemoryStream();
        Write(bytes);
        return bytes.ToArray();
    }

    internal void Write(Stream stream) {
        using XmlWriter writer = XmlWriter.Create(stream, new XmlWriterSettings { Encoding = new UTF8Encoding(false), NewLineHandling = NewLineHandling.Entitize });
        if (_standalone.HasValue) writer.WriteStartDocument(_standalone.Value);
        else writer.WriteStartDocument();
        WriteTo(writer);
        writer.WriteEndDocument();
    }
}
