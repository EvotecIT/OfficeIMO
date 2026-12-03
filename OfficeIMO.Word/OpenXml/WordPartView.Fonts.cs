using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Word.OpenXml;

internal sealed partial class WordPartView {
    private const string FontRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "font";
    private const string FontTableContentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml";

    internal WordPartView EnsureFontTablePart() {
        if (FirstPart(WordPackageView.FontTableRelationshipType) is { } existing) return existing;

        OfficeOpcEditablePackage package = Package.OwnedPackage;
        string folder = PartName.Substring(0, PartName.LastIndexOf('/') + 1);
        string name = package.FreePartName(folder + "fontTable", ".xml");
        package.CreateXmlPart(name, FontTableContentType, WordXml.W, "fonts");
        Added(package.AddRelationship(PartName, WordPackageView.FontTableRelationshipType, name,
            id: OfficeOpcEditablePackage.RandomRelationshipId()));
        Package.Document?._ownedModel?.MarkChanged();
        return Package.OwnedPart(name);
    }

    internal string AddTrueTypeFont(byte[] content) {
        const string contentType = "application/x-font-ttf";
        OfficeOpcEditablePackage package = Package.OwnedPackage;
        string folder = PartName.Substring(0, PartName.LastIndexOf('/') + 1);
        string name = package.FreePartName(folder + "fonts/font", ".ttf");
        package.AddDefaultContentType("ttf", contentType);
        package.CreateBinaryPart(name, package.GetContentType(name) == contentType ? null : contentType, content);
        Package.Document?._ownedModel?.MarkChanged();
        return Added(package.AddRelationship(PartName, FontRelationshipType, name,
            id: OfficeOpcEditablePackage.RandomRelationshipId()));
    }
}
