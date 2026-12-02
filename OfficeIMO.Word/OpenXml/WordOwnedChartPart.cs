using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word.OpenXml;

/// <summary>A chart part of OfficeIMO's own Word package, for the shared chart reader and writer.</summary>
internal sealed class WordOwnedChartPart : IOfficeChartPart {
    internal const string ChartRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "chart";
    private const string ChartStyleRelationshipType = "http://schemas.microsoft.com/office/2011/relationships/chartStyle";
    private const string PackageRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "package";

    private readonly WordPartView _part;
    private readonly WordDocument _document;

    private WordOwnedChartPart(WordPartView part, WordDocument document) {
        _part = part;
        _document = document;
    }

    /// <summary>The chart part the chart reference <paramref name="relationshipId"/> names from the part that holds <paramref name="drawing"/>, or null.</summary>
    internal static WordOwnedChartPart? Resolve(WordDocument document, OfficeXmlNode drawing, string? relationshipId) {
        if (string.IsNullOrWhiteSpace(relationshipId)) return null;
        WordPartView? owner = WordPackageView.OwnedPartContaining(drawing);
        if (owner == null || !string.Equals(owner.PartRelationshipType(relationshipId!), ChartRelationshipType, StringComparison.Ordinal)) return null;
        WordPartView? part = owner.GetPartById(relationshipId!);
        if (part == null) return null;
        var chartPart = new WordOwnedChartPart(part, document);
        // Text read from the chart space then resolves its color map and chart styles through this part, as an SDK chart part's does.
        if (chartPart.ChartSpace.Tree is { } tree) OfficeOpenXmlChartTextReader.AttachChartPart(tree, chartPart);
        return chartPart;
    }

    internal string PartName => _part.PartName;

    public OfficeXmlNode ChartSpace => _part.RootNamed(OfficeXmlNamespaces.Chart, "chartSpace");

    public IReadOnlyList<Func<Stream>> ChartStyles(int limit) {
        var styles = new List<Func<Stream>>();
        if (limit <= 0) return styles;
        foreach (WordPartView style in _part.Parts(ChartStyleRelationshipType)) {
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
        WordPackageView.For(_document).Main?.FirstPart(relationshipType)?.RootNamed(namespaceId, localName) ?? default;

    public IReadOnlyList<IOfficeChartEmbeddedPackage> EmbeddedPackages(int limit) {
        var packages = new List<IOfficeChartEmbeddedPackage>();
        foreach (WordPartRelationship relationship in _part.Relationships) {
            if (packages.Count >= limit) break;
            if (!string.Equals(relationship.Type, PackageRelationshipType, StringComparison.Ordinal)) continue;
            if (_part.GetPartById(relationship.Id) is { } package) packages.Add(new EmbeddedPackage(relationship.Id, package));
        }
        return packages;
    }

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
