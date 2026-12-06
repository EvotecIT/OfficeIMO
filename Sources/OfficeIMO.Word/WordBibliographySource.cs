using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word;

/// <summary>Represents a bibliographic source within a Word document.</summary>
[PowerForge.Fluent.Fluent]
public sealed class WordBibliographySource {
    private const int B = OfficeXmlNamespaces.Bibliography;
    internal OfficeXmlNode Node { get; }

    /// <summary>Initializes a new source with the given tag and type.</summary>
    public WordBibliographySource(string tag, WordBibliographySourceType type) {
        OfficeXmlTree tree = OfficeXmlTree.Create(new OfficeXmlNamespaces.Table(), B, "Source", 16);
        Node = new OfficeXmlNode(tree, tree.Root);
        Tag = tag;
        SourceType = type;
    }

    internal WordBibliographySource(OfficeXmlNode node) => Node = node;

    /// <summary>Gets or sets the tag used to reference the source in citation fields.</summary>
    public string? Tag {
        get => Read("Tag");
        set {
            if (string.IsNullOrEmpty(value)) Node.Child(B, "Tag").Remove();
            else Write("Tag", value);
        }
    }

    /// <summary>Gets or sets the type of the source.</summary>
    public WordBibliographySourceType SourceType {
        get {
            string? token = Read("SourceType");
            if (string.IsNullOrWhiteSpace(token)) return WordBibliographySourceType.Miscellaneous;
            if (WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token!, out WordBibliographySourceType type)) return type;
            throw new InvalidOperationException($"Unknown bibliography source type '{token}'.");
        }
        set => Write("SourceType", value.ToOpenXmlToken());
    }

    /// <summary>Gets or sets the title of the source.</summary>
    public string? Title {
        get => Read("Title");
        set => Write("Title", value);
    }

    /// <summary>Gets or sets the corporate author of the source.</summary>
    public string? Author {
        get => Node.Child(B, "Author").Child(B, "Author").ChildText(B, "Corporate");
        set => EnsureChild(EnsureChild(EnsureChild(Node, "Author"), "Author"), "Corporate").SetInnerText(value ?? string.Empty);
    }

    /// <summary>Gets or sets the publication year of the source.</summary>
    public string? Year {
        get => Read("Year");
        set => Write("Year", value);
    }

    private string? Read(string child) => Node.ChildText(B, child);

    private void Write(string child, string? value) => EnsureChild(Node, child).SetInnerText(value ?? string.Empty);

    private static OfficeXmlNode EnsureChild(OfficeXmlNode parent, string name) {
        OfficeXmlNode node = parent.Child(B, name);
        return node.Exists ? node : parent.Append(parent.CreateElement(B, name));
    }
}
