using System.Xml;

namespace OfficeIMO.Reporting.Rdl;

/// <summary>Rejects excessive XML nesting before it reaches the in-memory report definition.</summary>
internal sealed class RdlXmlDepthReader(XmlReader reader, CancellationToken token) : XmlReader, IXmlLineInfo {
    internal const int MaximumDepth = 96;

    public override bool Read() {
        token.ThrowIfCancellationRequested();
        bool available = reader.Read();
        if (available && reader.Depth > MaximumDepth) {
            throw new XmlException($"The RDL exceeds the XML depth limit of {MaximumDepth}.");
        }
        return available;
    }

    public override int AttributeCount => reader.AttributeCount;
    public override string BaseURI => reader.BaseURI;
    public override int Depth => reader.Depth;
    public override bool EOF => reader.EOF;
    public override bool IsEmptyElement => reader.IsEmptyElement;
    public override string LocalName => reader.LocalName;
    public override string NamespaceURI => reader.NamespaceURI;
    public override XmlNameTable NameTable => reader.NameTable;
    public override XmlNodeType NodeType => reader.NodeType;
    public override string Prefix => reader.Prefix;
    public override ReadState ReadState => reader.ReadState;
    public override string Value => reader.Value;
    public override string GetAttribute(int i) => reader.GetAttribute(i);
    public override string? GetAttribute(string name) => reader.GetAttribute(name);
    public override string? GetAttribute(string name, string? namespaceURI) => reader.GetAttribute(name, namespaceURI);
    public override string? LookupNamespace(string prefix) => reader.LookupNamespace(prefix);
    public override bool MoveToAttribute(string name) => reader.MoveToAttribute(name);
    public override bool MoveToAttribute(string name, string? ns) => reader.MoveToAttribute(name, ns);
    public override bool MoveToElement() => reader.MoveToElement();
    public override bool MoveToFirstAttribute() => reader.MoveToFirstAttribute();
    public override bool MoveToNextAttribute() => reader.MoveToNextAttribute();
    public override bool ReadAttributeValue() => reader.ReadAttributeValue();
    public override void ResolveEntity() => reader.ResolveEntity();
    public bool HasLineInfo() => reader is IXmlLineInfo info && info.HasLineInfo();
    public int LineNumber => (reader as IXmlLineInfo)?.LineNumber ?? 0;
    public int LinePosition => (reader as IXmlLineInfo)?.LinePosition ?? 0;
}
