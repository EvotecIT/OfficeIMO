using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;

namespace OfficeIMO.PowerPoint;

public sealed partial class PowerPointDocument {
    private static void CopyTemplateAsPresentation(string inputPath, string outputPath) {
        using Stream source = File.OpenRead(inputPath);
        if (source.Length > PowerPointLoadOptions.DefaultMaxInputBytes)
            throw new InvalidDataException("The template exceeds the input size limit.");

        using PowerPointDocument template = OpenPackage(source, filePath: null, associatedStream: null, new PowerPointLoadOptions());
        OfficeOpcEditablePackage package = template.ReadablePackage!;
        try {
            if (!CanProjectTemplateContentTypes(package, allowUnboundOverrides: true))
                throw new XmlException("The template has an invalid content-types catalog.");
        } catch (FormatException exception) {
            throw new InvalidDataException("The template declares an invalid media type.", exception);
        }
        if (template._loadedPackage?.HasDuplicateContentTypes == true ||
            !TryFindUnreferencedSubtypeParts(package, renamedPart: null, out _, requireTransitionalTypes: false, rejectMalformed: true)) {
            throw new InvalidDataException("The template has invalid package relationships or content types.");
        }

        HashSet<string>? partsToTranslate = ReadStrictTemplateParts(template, package);
        if (partsToTranslate != null) NormalizeStrictRootRelationships(package);
        string main = template._loadedPackage?.GetRelatedPartName(null, OfficeOpcPackage.OfficeDocumentRelationshipType)
            ?? throw new InvalidDataException("The template has no presentation part.");
        if (!template.TryPlanPackageSaveProjection(package, main, PresentationMainContentType, stripVba: false, out var projection))
            throw new InvalidDataException("The template presentation part could not be renamed.");

        // Retention can delete parts. Choose the new main part name and validate the whole carrier first.
        IReadOnlyDictionary<string, OfficeOpcEditablePackage.OutputPart> parts =
            CreatePackageSaveProjection(package, projection!, preservePackageMetadata: true);
        if (partsToTranslate != null) parts = CreateStrictSaveProjection(package, parts, partsToTranslate);
        using Stream output = File.Open(outputPath, FileMode.CreateNew);
        package.Save(output, parts);
    }

    private static HashSet<string>? ReadStrictTemplateParts(PowerPointDocument template, OfficeOpcEditablePackage package) {
        using var view = LegacyPptPackageView.Inspect(template);
        IReadOnlyList<LegacyPptPackageParts.Part> parts = view.PackageParts;
        bool strictRelationship = view.PackageRelationships.Any(IsStrict) ||
            parts.Any(part => part.View.Relationships.Any(IsStrict));
        if (!strictRelationship) return null;
        var translated = new HashSet<string>(OfficeAsciiIgnoreCaseComparer.Instance);
        foreach (LegacyPptPackageParts.Part part in parts) {
            if (part.Definition.Markup) {
                _ = part.ReadRoot();
                if (package.GetPartName(part.View.Name) is { } markupName) translated.Add(markupName);
            }
            if (part.Definition.Typed &&
                package.GetPartName(OfficeOpcPartNames.GetRelationshipsPartName(part.View.Name)) is { } relationshipName) {
                translated.Add(relationshipName);
            }
        }
        return translated;

        static bool IsStrict(LegacyPptRelationshipView relationship) =>
            OfficeXmlNamespaces.NormalizeRelationshipType(relationship.Type) != relationship.Type;
    }
}
