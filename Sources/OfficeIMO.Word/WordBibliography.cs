using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using System.Xml;

namespace OfficeIMO.Word;

/// <summary>Projects a bibliography while retaining producer markup and live source handles.</summary>
internal sealed class WordBibliography {
    private const int B = OfficeXmlNamespaces.Bibliography;
    private static readonly string BibliographyNamespace = OfficeXmlNamespaces.KnownUri(B)!;
    private const string BibliographyMediaType = "application/bibliography+xml";
    private readonly OfficeXmlNode _root;
    private readonly List<int> _sourceSlots = new();
    private string? _partName;
    private (WordBibliographySource Source, int Version)[] _saved;

    private WordBibliography(OfficeXmlNode root, string? partName) {
        _root = root;
        _partName = partName;
        int slot = 0;
        foreach (OfficeXmlNode node in root.Children(B, "Source")) {
            var source = new WordBibliographySource(node);
            if (source.Tag is { Length: > 0 } tag) {
                Sources[tag] = source;
                _sourceSlots.Add(slot);
            }
            slot++;
        }
        _saved = CaptureSources();
    }

    internal Dictionary<string, WordBibliographySource> Sources { get; } = new();

    internal static WordBibliography Read(WordDocument document) {
        WordPartView? main = WordPackageView.For(document).Main;
        if (main != null) {
            long maxCharacters = document.PackageMaxCharactersInPart;
            WordBibliography? emptyBibliography = null;
            foreach (WordPartView part in main.Parts(WordPackageView.CustomXmlRelationshipType)
                .OrderByDescending(part => IsBibliographyType(part.ContentType))) {
                bool explicitType = IsBibliographyType(part.ContentType);
                if (!explicitType && !IsSourcesXml(part)) continue;
                if (maxCharacters > 0) ValidateXmlLength(part, maxCharacters);
                byte[] bytes = part.ReadBytes();
                OfficeXmlTree xml = OfficeXmlTree.Parse(bytes, bytes.Length, new OfficeXmlNamespaces.Table());
                if (!xml.IsElement(xml.Root, B, "Sources")) continue;
                var bibliography = new WordBibliography(new OfficeXmlNode(xml, xml.Root), part.PartName);
                if (explicitType || bibliography.Sources.Count != 0) return bibliography;
                emptyBibliography ??= bibliography;
            }
            if (emptyBibliography != null) return emptyBibliography;
        }
        OfficeXmlTree empty = OfficeXmlTree.Create(new OfficeXmlNamespaces.Table(), B, "Sources", 16);
        return new WordBibliography(new OfficeXmlNode(empty, empty.Root), partName: null);
    }

    /// <summary>Whether the document cites in APA style, which is Word's default.</summary>
    internal static bool UsesDefaultStyle(WordDocument document) {
        _ = document.BibliographySourceValues;
        string? style = document.Bibliography!._root.Attribute("SelectedStyle");
        return string.IsNullOrEmpty(style) || style!.IndexOf("APA", StringComparison.OrdinalIgnoreCase) >= 0;
    }

    private static bool IsBibliographyType(string? type) =>
        string.Equals(type, BibliographyMediaType, StringComparison.OrdinalIgnoreCase);

    private static bool IsSourcesXml(WordPartView part) {
        using Stream content = part.OpenRead();
        using XmlReader reader = XmlReader.Create(content, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null });
        try {
            return reader.MoveToContent() == XmlNodeType.Element && reader.LocalName == "Sources" &&
                string.Equals(reader.NamespaceURI, BibliographyNamespace, StringComparison.Ordinal);
        } catch (XmlException) {
            // Unrelated custom XML parts are opaque and can have their own format.
            return false;
        }
    }

    private static void ValidateXmlLength(WordPartView part, long maxCharacters) {
        using Stream content = part.OpenRead();
        using XmlReader reader = XmlReader.Create(content, new XmlReaderSettings {
            DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null,
            MaxCharactersInDocument = maxCharacters
        });
        while (reader.Read()) { }
    }

    internal void Write(WordDocument document) {
        (WordBibliographySource Source, int Version)[] current = CaptureSources();
        if (!_saved.SequenceEqual(current)) {
            _partName = WritePart(document, current);
            _saved = current;
        }
    }

    internal void WriteSnapshot(WordDocument copy) {
        (WordBibliographySource Source, int Version)[] current = CaptureSources();
        if (!_saved.SequenceEqual(current)) WritePart(copy, current);
    }

    private string? WritePart(WordDocument document, (WordBibliographySource Source, int Version)[] current) {
        WordPartView? main = WordPackageView.For(document).Main;
        if (main == null) return _partName;

        byte[] content = BuildPackagePart(current);
        WordPartView? part = _partName != null
            ? main.Parts(WordPackageView.CustomXmlRelationshipType).FirstOrDefault(candidate => candidate.PartName == _partName)
            : null;
        if (part != null) {
            part.ReplaceContent(content);
            return part.PartName;
        }
        return main.AddBibliographyPart(content);
    }

    private (WordBibliographySource Source, int Version)[] CaptureSources() =>
        Sources.Values.Select(source => (source, source.Node.Tree!.Version)).ToArray();

    private byte[] BuildPackagePart((WordBibliographySource Source, int Version)[] current) {
        byte[] bytes = Encode(_root.Tree!);
        OfficeXmlTree tree = OfficeXmlTree.Parse(bytes, bytes.Length, new OfficeXmlNamespaces.Table());
        var root = new OfficeXmlNode(tree, tree.Root);
        List<OfficeXmlNode> slots = root.Children(B, "Source").ToList();
        int index = 0;
        foreach (int slot in _sourceSlots) {
            OfficeXmlNode previous = slots[slot];
            if (index < current.Length) AddSource(current[index++].Source, previous);
            previous.RemoveKeepingLeadingMarkup();
        }
        for (; index < current.Length; index++) AddSource(current[index].Source, default);
        return Encode(tree);

        void AddSource(WordBibliographySource source, OfficeXmlNode before) {
            byte[] markup = source.Node.OuterXmlPreservingMarkup();
            OfficeXmlTree fragment = OfficeXmlTree.Parse(markup, markup.Length, tree.Namespaces);
            root.InsertFragment(fragment, before, default);
        }
    }

    private static byte[] Encode(OfficeXmlTree tree) {
        using var output = new MemoryStream();
        var writer = new OfficeXmlUtf8Writer { Target = output };
        tree.WriteTo(writer);
        writer.Flush();
        return output.ToArray();
    }
}
