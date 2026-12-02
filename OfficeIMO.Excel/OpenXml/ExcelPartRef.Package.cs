using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.OpenXml;

// Package capabilities worksheet copies, workbook merges, styles and external links use.
internal readonly partial struct ExcelPartRef {
    /// <summary>The workbook part of the opened package, or none when the package has no workbook part.</summary>
    internal static ExcelPartRef WorkbookIfPresent(ExcelDocument document) => document.OpenWorkbookPartOrNone;

    /// <summary>The package that holds the part, as an identity, or null.</summary>
    internal object? PackageIdentity => _part?.Package;

    /// <summary>The package's limit on characters in one part, or 0 for none.</summary>
    internal long MaxCharactersInPart => _part?.Package.MaxCharactersInPart ?? 0;

    /// <summary>The part kind under the name earlier versions reported for parts feature reports don't model.</summary>
    internal string PartTypeName => _part == null ? string.Empty : Kind switch {
        ExcelPartKind.Workbook => "WorkbookPart",
        ExcelPartKind.Worksheet => "WorksheetPart",
        ExcelPartKind.Chartsheet => "ChartsheetPart",
        ExcelPartKind.DialogSheet => "DialogsheetPart",
        ExcelPartKind.MacroSheet => "MacroSheetPart",
        ExcelPartKind.InternationalMacroSheet => "InternationalMacroSheetPart",
        ExcelPartKind.Drawings => "DrawingsPart",
        ExcelPartKind.Chart => "ChartPart",
        ExcelPartKind.ExtendedChart => "ExtendedChartPart",
        ExcelPartKind.ChartStyle => "ChartStylePart",
        ExcelPartKind.ChartColorStyle => "ChartColorStylePart",
        ExcelPartKind.ChartDrawing => "ChartDrawingPart",
        ExcelPartKind.Image => "ImagePart",
        ExcelPartKind.EmbeddedPackage => "EmbeddedPackagePart",
        ExcelPartKind.EmbeddedObject => "EmbeddedObjectPart",
        ExcelPartKind.Theme => "ThemePart",
        ExcelPartKind.ThemeOverride => "ThemeOverridePart",
        ExcelPartKind.Pivot => "PivotTablePart",
        ExcelPartKind.PivotCacheDefinition => "PivotTableCacheDefinitionPart",
        ExcelPartKind.PivotCacheRecords => "PivotTableCacheRecordsPart",
        ExcelPartKind.SlicerCache => "SlicerCachePart",
        ExcelPartKind.TimelineCache => "TimeLineCachePart",
        ExcelPartKind.Slicers => "SlicersPart",
        ExcelPartKind.Timeline => "TimeLinePart",
        ExcelPartKind.Table => "TableDefinitionPart",
        ExcelPartKind.SingleCellTable => "SingleCellTablePart",
        ExcelPartKind.QueryTable => "QueryTablePart",
        ExcelPartKind.WorksheetComments => "WorksheetCommentsPart",
        ExcelPartKind.ThreadedComments => "WorksheetThreadedCommentsPart",
        ExcelPartKind.WorkbookPeople => "WorkbookPersonPart",
        ExcelPartKind.VmlDrawing => "VmlDrawingPart",
        ExcelPartKind.ExternalWorkbook => "ExternalWorkbookPart",
        ExcelPartKind.Connections => "ConnectionsPart",
        ExcelPartKind.CustomXml => "CustomXmlPart",
        ExcelPartKind.CustomXmlMappings => "CustomXmlMappingsPart",
        ExcelPartKind.CustomXmlProperties => "CustomXmlPropertiesPart",
        ExcelPartKind.ApplicationProperties => "ExtendedFilePropertiesPart",
        ExcelPartKind.CustomProperties => "CustomFilePropertiesPart",
        ExcelPartKind.CoreProperties => "CoreFilePropertiesPart",
        ExcelPartKind.ControlProperties => "ControlPropertiesPart",
        ExcelPartKind.WorkbookRevisionHeader => "WorkbookRevisionHeaderPart",
        ExcelPartKind.VbaProject => "VbaProjectPart",
        ExcelPartKind.WorkbookStyles => "WorkbookStylesPart",
        ExcelPartKind.SharedStrings => "SharedStringTablePart",
        ExcelPartKind.CellMetadata => "CellMetadataPart",
        ExcelPartKind.RichValues => "RdRichValuePart",
        ExcelPartKind.RichValueStructures => "RdRichValueStructurePart",
        ExcelPartKind.DiagramColors => "DiagramColorsPart",
        ExcelPartKind.DiagramData => "DiagramDataPart",
        ExcelPartKind.DiagramLayout => "DiagramLayoutDefinitionPart",
        ExcelPartKind.DiagramStyle => "DiagramStylePart",
        ExcelPartKind.DiagramPersistLayout => "DiagramPersistLayoutPart",
        ExcelPartKind.CalculationChain => "CalculationChainPart",
        ExcelPartKind.NamedSheetViews => "NamedSheetViewsPart",
        ExcelPartKind.PrinterSettings => "SpreadsheetPrinterSettingsPart",
        ExcelPartKind.WebExtension => "WebExtensionPart",
        ExcelPartKind.DigitalSignatureOrigin => "DigitalSignatureOriginPart",
        ExcelPartKind.DigitalSignature => "XmlSignaturePart",
        ExcelPartKind.Thumbnail => "ThumbnailPart",
        _ => "ExtendedPart"
    };

    /// <summary>Adds the workbook's styles part, related under a new or given id.</summary>
    internal ExcelPartRef AddWorkbookStylesPart(string? id = null) => AddNewPart(ExcelPartKind.WorkbookStyles, id);

    /// <summary>Adds an empty external workbook link part related to this part.</summary>
    internal ExcelPartRef AddExternalWorkbookPart() => AddNewPart(ExcelPartKind.ExternalWorkbook);

    /// <summary>Adds an external relationship of the given type and returns its new id.</summary>
    internal string AddExternalReference(string relationshipType, Uri target) =>
        Required.Package.AddRelationship(Required.Name, relationshipType, target.OriginalString, external: true);

    /// <summary>Makes a detached worksheet root, such as a clone from <see cref="CloneSnapshotRoot"/>, this worksheet part's root.</summary>
    internal void AttachWorksheetRoot(OfficeXmlNode root) => AttachSnapshotRoot(root);

    /// <summary>The external relationships of the part, without its hyperlinks, in relationship order.</summary>
    internal IEnumerable<(string Id, string Type, Uri Target)> ExternalRelationships() {
        if (_part == null) yield break;
        foreach (ExcelRelationship relationship in _part.Package.Relationships(_part.Name)) {
            if (relationship.IsExternal && !ExcelPackage.IsReferenceRelationship(relationship))
                yield return (relationship.Id, relationship.Type, new Uri(relationship.Target, UriKind.RelativeOrAbsolute));
        }
    }

    /// <summary>
    /// Writes the parsed root element, with its edits, as the content of <paramref name="target"/>; false, leaving the
    /// target untouched, when the root has not been read.
    /// </summary>
    internal bool TrySaveLoadedRootTo(ExcelPartRef target) {
        if (_part == null || _part.Package.ParsedTree(_part) is not { } tree) return false;
        target.Feed(tree.WriteElement(tree.Root) is { } markup ? WithDeclaration(markup) : Array.Empty<byte>());
        return true;
    }

    /// <summary>The part's current markup, starting with an XML declaration as a saved root element does.</summary>
    internal byte[] ReadRootWithDeclaration() {
        byte[] bytes = ReadAllBytes();
        int start = bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF ? 3 : 0;
        if (bytes.AsSpan(start).StartsWith("<?xml"u8)) return bytes;
        return WithDeclaration(start == 0 ? bytes : bytes.AsSpan(start).ToArray());
    }

    private static byte[] WithDeclaration(byte[] markup) {
        byte[] declaration = Encoding.UTF8.GetBytes("<?xml version=\"1.0\" encoding=\"utf-8\"?>");
        var result = new byte[declaration.Length + markup.Length];
        Buffer.BlockCopy(declaration, 0, result, 0, declaration.Length);
        Buffer.BlockCopy(markup, 0, result, declaration.Length, markup.Length);
        return result;
    }

    /// <summary>
    /// Sets an attribute in a namespace outside the fixed ones, keeping the prefix the element already uses for it. The
    /// node API names fixed namespaces only.
    /// </summary>
    internal static void SetQualifiedAttribute(OfficeXmlNode element, string namespaceUri, string localName, string value) {
        if (namespaceUri.Length == 0) {
            element.SetAttribute(localName, value);
            return;
        }

        OfficeXmlNamespaces.Table namespaces = element.Tree?.Namespaces
            ?? throw new InvalidOperationException("There is no element to set the attribute on.");
        element.SetAttribute(namespaces.GetId(namespaceUri), localName, value);
    }

    /// <summary>
    /// Adds an empty part of the same kind and content type as <paramref name="source"/>, which can belong to another
    /// package, under <paramref name="relationshipId"/>. A kind without a naming rule of its own is added as an extended
    /// part with the source's relationship type and extension.
    /// </summary>
    internal ExcelPartRef AddPartLike(ExcelPartRef source, string? relationshipId) {
        ExcelPackagePart owner = _part ?? throw new InvalidOperationException("There is no part to add a part to.");
        if (source._part == null) throw new ArgumentException("There is no part to copy.", nameof(source));
        string contentType = source.ContentType;
        ExcelPartKind kind = source.Kind;
        switch (kind) {
            case ExcelPartKind.Drawings:
            case ExcelPartKind.Chart:
            case ExcelPartKind.ExtendedChart:
            case ExcelPartKind.ChartDrawing:
            case ExcelPartKind.ChartStyle:
            case ExcelPartKind.ChartColorStyle:
            case ExcelPartKind.ThemeOverride:
            case ExcelPartKind.Image:
            case ExcelPartKind.EmbeddedPackage:
            case ExcelPartKind.EmbeddedObject:
            case ExcelPartKind.DiagramColors:
            case ExcelPartKind.DiagramData:
            case ExcelPartKind.DiagramLayout:
            case ExcelPartKind.DiagramPersistLayout:
            case ExcelPartKind.DiagramStyle:
            case ExcelPartKind.VmlDrawing:
            case ExcelPartKind.WorksheetComments:
            case ExcelPartKind.ThreadedComments:
            case ExcelPartKind.WebExtension:
            case ExcelPartKind.CustomXml:
            case ExcelPartKind.ExternalWorkbook:
            case ExcelPartKind.Worksheet:
            case ExcelPartKind.Table:
            case ExcelPartKind.WorkbookStyles:
            case ExcelPartKind.Theme:
                return new ExcelPartRef(owner.Package.AddPart(owner.Name, ExcelPackagePartTypes.Get(kind), contentType, relationshipId,
                    relationshipType: source.RelationshipType ?? ExcelPackagePartTypes.RelationshipTypeOf(kind)));
            default:
                string extension = Path.GetExtension(source.Name);
                return AddExtendedPart(source.RelationshipType ?? string.Empty, contentType,
                    string.IsNullOrEmpty(extension) ? ".bin" : extension, relationshipId);
        }
    }
}
