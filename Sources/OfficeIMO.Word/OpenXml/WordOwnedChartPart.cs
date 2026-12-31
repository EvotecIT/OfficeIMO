using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word.OpenXml;

/// <summary>A chart part of OfficeIMO's own Word package, for the shared chart reader and writer.</summary>
internal sealed class WordOwnedChartPart : IOfficeChartPart {

    private readonly WordPartView _part;
    private readonly WordDocument _document;

    private WordOwnedChartPart(WordPartView part, WordDocument document) {
        _part = part;
        _document = document;
    }

    /// <summary>The part of an Office 2016 chart, which has another content than a classic chart part.</summary>
    internal static WordOwnedChartPart ForReading(WordDocument document, WordPartView part) => new(part, document);

    /// <summary>The chart part the chart reference <paramref name="relationshipId"/> names from the part that holds <paramref name="drawing"/>, or null.</summary>
    internal static WordOwnedChartPart? Resolve(WordDocument document, OfficeXmlNode drawing, string? relationshipId) {
        if (string.IsNullOrWhiteSpace(relationshipId)) return null;
        WordPartView? owner = WordPackageView.OwnedPartContaining(drawing);
        if (owner == null || !string.Equals(owner.PartRelationshipType(relationshipId!), OfficeOpcRelationshipTypes.Chart, StringComparison.Ordinal)) return null;
        WordPartView? part = owner.GetPartById(relationshipId!);
        if (part == null) return null;
        var chartPart = new WordOwnedChartPart(part, document);
        // Text read from the chart space then resolves its color map and chart styles through this part.
        if (chartPart.ChartSpace.Tree is { } tree) OfficeOpenXmlChartTextReader.AttachChartPart(tree, chartPart);
        return chartPart;
    }

    /// <summary>
    /// Adds an empty chart part under <paramref name="owner"/>, the story part that will reference it, and returns the
    /// relationship id and the part.
    /// </summary>
    internal static (string RelationshipId, WordOwnedChartPart Part) Create(WordDocument document, WordPartView owner) {
        OfficeOpcEditablePackage package = owner.Package.OwnedPackage;
        string partName = package.NumberedPartName("/word/charts/chart", ".xml");
        OfficeXmlTree tree = package.CreateXmlPart(partName, OfficeOpcContentTypes.Chart, OfficeXmlNamespaces.Chart, "chartSpace");
        DeclareChartNamespaces(new OfficeXmlNode(tree, tree.Root));
        string id = package.AddRelationship(owner.PartName, OfficeOpcRelationshipTypes.Chart, partName);
        document._ownedModel?.MarkChanged();
        var chartPart = new WordOwnedChartPart(owner.Package.OwnedPart(partName), document);
        OfficeOpenXmlChartTextReader.AttachChartPart(tree, chartPart);
        return (id, chartPart);
    }

    internal string PartName => _part.PartName;

    /// <summary>Empties the chart space, as the shared chart writer fills a fresh root. Its relationships stay.</summary>
    internal void ResetChartSpace() {
        OfficeXmlNode space = ChartSpace;
        if (space.IsNone) throw new InvalidOperationException("The chart has no native chart space.");
        while (!space.FirstChild.IsNone) space.FirstChild.Remove();
        DeclareChartNamespaces(space);
        MarkEdited();
    }

    /// <summary>Adds an empty embedded package of <paramref name="contentType"/> to the chart part and returns its relationship id.</summary>
    internal string AddEmbeddedPackage(string contentType, string extension) {
        OfficeOpcEditablePackage package = _part.Package.OwnedPackage;
        string partName = package.NumberedPartName("/word/embeddings/Microsoft_Excel_Worksheet", extension);
        package.CreateBinaryPart(partName, contentType, Array.Empty<byte>());
        string id = package.AddRelationship(PartName, OfficeOpcRelationshipTypes.Package, partName);
        MarkEdited();
        return id;
    }

    /// <summary>Replaces the bytes of the embedded package <paramref name="relationshipId"/> names.</summary>
    internal void WriteEmbeddedPackage(string relationshipId, byte[] data) {
        WordPartView package = _part.GetPartById(relationshipId)
            ?? throw new InvalidOperationException("The chart has no embedded package '" + relationshipId + "'.");
        package.ReplaceContent(data);
        MarkEdited();
    }

    private static void DeclareChartNamespaces(OfficeXmlNode space) {
        space.DeclareNamespace("c", "http://schemas.openxmlformats.org/drawingml/2006/chart");
        space.DeclareNamespace("a", "http://schemas.openxmlformats.org/drawingml/2006/main");
        space.DeclareNamespace("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
    }

    public OfficeXmlNode ChartSpace => _part.RootNamed(OfficeXmlNamespaces.Chart, "chartSpace");

    public IReadOnlyList<Func<Stream>> ChartStyles(int limit) => OpenRelated(OfficeOpcRelationshipTypes.ChartStyle, limit);

    public IReadOnlyList<Func<Stream>> ChartColors(int limit) => OpenRelated(OfficeOpcRelationshipTypes.ChartColorStyle, limit);

    private IReadOnlyList<Func<Stream>> OpenRelated(string relationshipType, int limit) {
        var styles = new List<Func<Stream>>();
        if (limit <= 0) return styles;
        foreach (WordPartView style in _part.Parts(relationshipType)) {
            styles.Add(style.OpenRead);
            if (styles.Count >= limit) break;
        }
        return styles;
    }

    // A Word chart's scheme colors go through the document settings' color scheme mapping.
    public OfficeXmlNode HostColorMap => MainPartRoot(WordPackageView.SettingsRelationshipType, WordXml.W, "settings")
        .Child(WordXml.W, "clrSchemeMapping");

    public OfficeXmlNode HostFontScheme => ThemeElements.Child(WordXml.A, "fontScheme");

    /// <summary>The document theme's color scheme, or none.</summary>
    internal OfficeXmlNode ThemeColorScheme => ThemeElements.Child(WordXml.A, "clrScheme");

    private OfficeXmlNode ThemeElements => MainPartRoot(WordPackageView.ThemeRelationshipType, WordXml.A, "theme")
        .Child(WordXml.A, "themeElements");

    private OfficeXmlNode MainPartRoot(string relationshipType, int namespaceId, string localName) =>
        _part.Package.Main?.FirstPart(relationshipType)?.RootNamed(namespaceId, localName) ?? default;

    public IReadOnlyList<IOfficeChartEmbeddedPackage> EmbeddedPackages(int limit) {
        var packages = new List<IOfficeChartEmbeddedPackage>();
        foreach (WordPartRelationship relationship in _part.Relationships) {
            if (packages.Count >= limit) break;
            if (!string.Equals(relationship.Type, OfficeOpcRelationshipTypes.Package, StringComparison.Ordinal)) continue;
            if (_part.GetPartById(relationship.Id) is { } package) packages.Add(new EmbeddedPackage(relationship.Id, package));
        }
        return packages;
    }

    public bool IsExternalRelationship(string? id) => _part.Relationships.Any(relationship => relationship.IsExternal && relationship.Id == id);

    public Stream? OpenImage(string id) => _part.GetPartById(id)?.OpenRead();

    public void MarkEdited() => _document._ownedModel?.MarkChanged();

    private sealed class EmbeddedPackage : IOfficeChartEmbeddedPackage {
        private readonly WordPartView _package;

        internal EmbeddedPackage(string relationshipId, WordPartView package) {
            RelationshipId = relationshipId;
            _package = package;
        }

        public string RelationshipId { get; }

        public string ContentType => _package.ContentType ?? string.Empty;

        public Stream OpenRead() => _package.OpenRead();

        public void Replace(byte[] data) => _package.ReplaceContent(data);
    }
}
