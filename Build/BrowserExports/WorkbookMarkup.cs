using System.IO.Packaging;
using System.Xml.Linq;

/// <summary>Reads workbook markup and OPC relationships for the browser artifact checks.</summary>
internal sealed class WorkbookMarkup : IDisposable {
    internal static readonly XNamespace Sheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static readonly XNamespace Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private readonly Package _package;

    internal WorkbookMarkup(string path) {
        _package = Package.Open(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        try {
            WorkbookPart = Resolve(_package.GetRelationshipsByType(Relationships.NamespaceName + "/officeDocument").Single());
            Workbook = Read(WorkbookPart);
        } catch {
            _package.Close();
            throw;
        }
    }

    internal PackagePart WorkbookPart { get; }
    internal XDocument Workbook { get; }
    internal XElement[] Sheets => Workbook.Root!.Element(Sheet + "sheets")!.Elements(Sheet + "sheet").ToArray();
    internal XElement Styles => Read(Parts(WorkbookPart, "styles").Single()).Root!;

    internal string[] SharedStrings => Parts(WorkbookPart, "sharedStrings").Take(1).SelectMany(part =>
        Read(part).Root!.Elements(Sheet + "si").Select(item => string.Concat(item.Descendants(Sheet + "t").Select(text => text.Value)))).ToArray();

    internal PackagePart Worksheet(XElement sheet) =>
        Resolve(WorkbookPart.GetRelationship((string)sheet.Attribute(Relationships + "id")!));

    internal IEnumerable<PackagePart> Parts(PackagePart source, string kind) =>
        source.GetRelationshipsByType(Relationships.NamespaceName + "/" + kind).Select(Resolve);

    internal PackagePart[] Charts(PackagePart worksheet) =>
        Parts(worksheet, "drawing").SelectMany(drawing => Parts(drawing, "chart")).ToArray();

    internal static string ExternalHyperlink(PackagePart worksheet, XElement hyperlink) {
        string id = (string)hyperlink.Attribute(Relationships + "id")!;
        PackageRelationship link = worksheet.GetRelationship(id);
        if (link.TargetMode != TargetMode.External || link.RelationshipType != Relationships.NamespaceName + "/hyperlink")
            throw new InvalidDataException("Expected an external worksheet hyperlink: " + id);
        return link.TargetUri.AbsoluteUri;
    }

    internal static XDocument Read(PackagePart part) {
        using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
        return XDocument.Load(stream, LoadOptions.PreserveWhitespace);
    }

    private PackagePart Resolve(PackageRelationship relationship) {
        if (relationship.TargetMode != TargetMode.Internal) throw new InvalidDataException("Expected an internal workbook relationship.");
        return _package.GetPart(PackUriHelper.ResolvePartUri(relationship.SourceUri, relationship.TargetUri));
    }

    public void Dispose() => _package.Close();
}
