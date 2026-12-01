using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Word.OpenXml;

internal sealed partial class WordPartView {
    private const string FontTableRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "fontTable";
    private const string FontRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "font";
    private const string FontTableContentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml";

    internal WordPartView EnsureFontTablePart() {
        if (SdkPart != null) return Package.SdkPart(WordPackageView.SdkEnsureFontTablePart(SdkPart));
        if (FirstPart(FontTableRelationshipType) is { } existing) return existing;

        OfficeOpcEditablePackage package = Package.OwnedPackage;
        string folder = PartName.Substring(0, PartName.LastIndexOf('/') + 1);
        string name = AvailableFontPartName(package, folder + "fontTable", ".xml");
        package.CreateXmlPart(name, FontTableContentType, WordXml.W, "fonts");
        Added(package.AddRelationship(PartName, FontTableRelationshipType, name,
            id: "R" + Guid.NewGuid().ToString("N").Substring(0, 16)));
        Package.Document?._ownedModel?.MarkChanged();
        return Package.OwnedPart(name);
    }

    internal string AddTrueTypeFont(byte[] content) {
        if (SdkPart != null) return Added(WordPackageView.SdkAddTrueTypeFont(SdkPart, content));
        const string contentType = "application/x-font-ttf";
        OfficeOpcEditablePackage package = Package.OwnedPackage;
        string folder = PartName.Substring(0, PartName.LastIndexOf('/') + 1);
        string name = AvailableFontPartName(package, folder + "fonts/font", ".ttf");
        package.AddDefaultContentType("ttf", contentType);
        package.CreateBinaryPart(name, package.GetContentType(name) == contentType ? null : contentType, content);
        Package.Document?._ownedModel?.MarkChanged();
        return Added(package.AddRelationship(PartName, FontRelationshipType, name,
            id: "R" + Guid.NewGuid().ToString("N").Substring(0, 16)));
    }

    private static string AvailableFontPartName(OfficeOpcEditablePackage package, string prefix, string extension) {
        string partName = prefix + extension;
        for (int index = 2; package.PartExists(partName); index++)
            partName = prefix + index.ToString(CultureInfo.InvariantCulture) + extension;
        return partName;
    }
}
