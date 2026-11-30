using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.SpreadsheetXml;

/// <summary>Reads the workbook and directly related parts from an immutable export snapshot.</summary>
internal sealed class SpreadsheetXmlPackage : IDisposable {
    internal const int Main = OfficeXmlNamespaces.SpreadsheetML;
    private const string RelationshipPrefix = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix;
    private readonly OfficeOpcPackage _package;
    private readonly List<OfficePooledBytes> _parts = new();
    private readonly SpreadsheetXmlSnapshotPreflight _preflight;
    private readonly HashSet<string> _validatedNonXmlMembers = new(OfficeAsciiIgnoreCaseComparer.Instance);

    internal SpreadsheetXmlPackage(OfficeOpcPackage package, SpreadsheetXmlSnapshotPreflight preflight) {
        _package = package;
        _preflight = preflight;
        WorkbookName = package.GetRelatedPartName(null, OfficeOpcPackage.OfficeDocumentRelationshipType)
            ?? throw new InvalidDataException("Workbook snapshot has no main part.");
    }

    internal string WorkbookName { get; }

    internal IReadOnlyList<OfficeOpcRelationship> Relationships(string? partName) => _package.GetRelationships(partName);

    internal string? ContentType(string partName) => _package.GetContentType(partName);

    internal string? RelatedPart(string? source, string relationship) =>
        _package.GetRelatedPartName(source, RelationshipPrefix + relationship);

    internal OfficeXmlNode Read(string? partName) {
        if (partName == null) return default;
        // OPC content types and relationships do not require worksheet part names to end in .xml.
        bool needsValidation = !SpreadsheetXmlSnapshotPreflight.IsXmlMember(partName) && !_validatedNonXmlMembers.Contains(partName);
        if (needsValidation) _preflight.Reserve(_package.GetPartLength(partName));
        OfficePooledBytes bytes = _package.ReadPart(partName);
        try {
            if (needsValidation) {
                using var stream = new MemoryStream(bytes.Array, 0, bytes.Length, writable: false);
                _preflight.ValidateXml(stream);
                _validatedNonXmlMembers.Add(partName);
            }
            OfficeXmlTree tree = OfficeXmlTree.Parse(bytes.Array, bytes.Length, _package.Namespaces);
            _parts.Add(bytes);
            return new OfficeXmlNode(tree, tree.Root);
        } catch {
            bytes.Dispose();
            throw;
        }
    }

    internal OfficeXmlNode Styles() => Read(RelatedPart(WorkbookName, "styles"));

    internal OfficeXmlNode ColorScheme() {
        const int drawing = OfficeXmlNamespaces.DrawingML;
        return Read(RelatedPart(WorkbookName, "theme")).Child(drawing, "themeElements").Child(drawing, "clrScheme");
    }

    internal bool HasCoreProperties() {
        OfficeXmlNode properties = Read(_package.GetRelatedPartName(null, OfficeOpcPackage.CorePropertiesRelationshipType));
        const int dc = OfficeXmlNamespaces.DublinCore;
        return properties.Child(dc, "title").Exists || properties.Child(dc, "creator").Exists
            || properties.Child(dc, "subject").Exists || properties.Child(dc, "description").Exists
            || properties.Child(OfficeXmlNamespaces.CoreProperties, "keywords").Exists;
    }

    public void Dispose() {
        foreach (OfficePooledBytes bytes in _parts) bytes.Dispose();
        _parts.Clear();
    }
}
