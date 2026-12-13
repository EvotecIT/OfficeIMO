using System.Xml.Linq;

namespace OfficeIMO.Visio;

public partial class VisioDocument {
    private static readonly HashSet<string> ModelledContentTypes = new(StringComparer.OrdinalIgnoreCase) {
        VisioPackageFormat.DrawingContentType, VisioPackageFormat.TemplateContentType, VisioPackageFormat.StencilContentType,
        VisioPackageFormat.MacroDrawingContentType, VisioPackageFormat.MacroTemplateContentType, VisioPackageFormat.MacroStencilContentType,
        PagesContentType, PageContentType, "application/vnd.ms-visio.masters+xml", "application/vnd.ms-visio.master+xml",
        WindowsContentType, ThemeContentType, CommentsContentType,
        OfficeOpcContentTypes.CoreProperties, OfficeOpcContentTypes.ExtendedProperties, OfficeOpcContentTypes.CustomProperties,
        SignatureOriginContentType, SignaturePartContentType
    };

    // Document properties this model does not edit, written back as they were loaded. The extended properties keep only what a
    // person enters, because the rest describes the application and the pages of the file that was read.
    private IReadOnlyList<XElement> _loadedCoreProperties = Array.Empty<XElement>();
    private IReadOnlyList<XElement> _loadedExtendedProperties = Array.Empty<XElement>();
    private XElement? _loadedCustomProperties;
    private IReadOnlyList<UnmodelledPart> _unmodelledParts = Array.Empty<UnmodelledPart>();

    /// <summary>Keeps the document properties and notes the package parts a save has to report because it can't write them.</summary>
    private void CaptureUnmodelledContent(VisioPackage package, CancellationToken cancellationToken) {
        if (ReadProperties(OfficeOpcRelationshipTypes.ExtendedProperties, "Visio extended properties") is { } extended) {
            _loadedExtendedProperties = extended.Elements()
                .Where(element => element.Name.LocalName is "Company" or "Manager" or "HyperlinkBase" && element.Value.Length > 0).ToArray();
        }
        _loadedCustomProperties = ReadProperties(OfficeOpcRelationshipTypes.CustomProperties, "Visio custom properties");
        // Pictures are either loaded with the shapes that use them or are previews of the file.
        _unmodelledParts = package.Parts
            .Where(part => !ModelledContentTypes.Contains(part.ContentType) && !_preservedVbaParts.ContainsKey(part.Name)
                && !part.ContentType.StartsWith("image/", StringComparison.OrdinalIgnoreCase))
            .Select(part => new UnmodelledPart(part.Name, part.ContentType)).ToArray();

        XElement? ReadProperties(string relationshipType, string description) {
            OfficeOpcRelationship? relationship = package.GetRelationships(null, relationshipType).FirstOrDefault();
            return relationship?.TargetPartName is { } name && package.PartExists(name)
                ? LoadPackageXml(package.GetPart(name), description, cancellationToken, preserveWhitespace: true).Root
                : null;
        }
    }

    private sealed class UnmodelledPart(string name, string contentType) {
        internal string Name { get; } = name;
        internal string ContentType { get; } = contentType;
    }
}
