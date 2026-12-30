using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Word.OpenXml;

internal sealed partial class WordPartView {
    private const string FontRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "font";
    private const string FontTableContentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml";
    private const string ThemeContentType = "application/vnd.openxmlformats-officedocument.theme+xml";
    private const string SettingsContentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml";

    internal WordPartView EnsureFontTablePart() =>
        FirstPart(WordPackageView.FontTableRelationshipType) ??
        AddXmlPart("fontTable", FontTableContentType, WordPackageView.FontTableRelationshipType, WordXml.W, "fonts");

    /// <summary>Adds an empty theme part, for the caller to fill.</summary>
    internal WordPartView AddThemePart() =>
        AddXmlPart("theme/theme", ThemeContentType, WordPackageView.ThemeRelationshipType, WordXml.A, "theme");

    internal WordPartView EnsureSettingsPart() =>
        FirstPart(WordPackageView.SettingsRelationshipType) ??
        AddXmlPart("settings", SettingsContentType, WordPackageView.SettingsRelationshipType, WordXml.W, "settings");

    private WordPartView AddXmlPart(string partName, string contentType, string relationshipType, int namespaceId, string rootName) {
        OfficeOpcEditablePackage package = Package.OwnedPackage;
        string folder = PartName.Substring(0, PartName.LastIndexOf('/') + 1);
        string name = package.FreePartName(folder + partName, ".xml");
        package.CreateXmlPart(name, contentType, namespaceId, rootName);
        Added(package.AddRelationship(PartName, relationshipType, name, id: OfficeOpcEditablePackage.RandomRelationshipId()));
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
