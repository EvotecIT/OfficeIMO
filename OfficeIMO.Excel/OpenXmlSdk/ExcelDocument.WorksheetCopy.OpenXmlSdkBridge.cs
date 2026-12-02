using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.OpenXml;

// Package capabilities worksheet copies and workbook merges use that the other part members don't cover.
internal readonly partial struct ExcelPartRef {
    /// <summary>Makes a detached worksheet root, such as a clone from <see cref="CloneSnapshotRoot"/>, this worksheet part's root.</summary>
    internal void AttachWorksheetRoot(OfficeXmlNode root) =>
        ((WorksheetPart)_part!).Worksheet = (Worksheet)root.SdkElement!;

    /// <summary>The external relationships of the part, without its hyperlinks, in relationship order.</summary>
    internal IEnumerable<(string Id, string Type, Uri Target)> ExternalRelationships() {
        if (_part == null) yield break;
        foreach (ExternalRelationship relationship in _part.ExternalRelationships) {
            yield return (relationship.Id, relationship.RelationshipType, relationship.Uri);
        }
    }

    /// <summary>
    /// Writes the loaded root element, with edits not yet saved to the part, as the content of <paramref name="target"/>;
    /// false, leaving the target untouched, when the root is not loaded.
    /// </summary>
    internal bool TrySaveLoadedRootTo(ExcelPartRef target) {
        if (_part == null || !_part.IsRootElementLoaded || _part.RootElement is not OpenXmlPartRootElement root) return false;
        using Stream destination = target.OpenWrite();
        root.Save(destination);
        return true;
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

        if (element.SdkElement is OpenXmlElement sdk) {
            string? prefix = null;
            foreach (OpenXmlAttribute attribute in sdk.GetAttributes()) {
                if (attribute.LocalName == localName && attribute.NamespaceUri == namespaceUri) {
                    prefix = attribute.Prefix;
                    break;
                }
            }

            sdk.SetAttribute(new OpenXmlAttribute(prefix ?? sdk.LookupPrefix(namespaceUri) ?? string.Empty, localName, namespaceUri, value));
            return;
        }

        OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.Table namespaces = element.Tree?.Namespaces
            ?? throw new InvalidOperationException("There is no element to set the attribute on.");
        element.SetAttribute(namespaces.GetId(namespaceUri), localName, value);
    }

    /// <summary>
    /// Adds an empty part of the same kind and content type as <paramref name="source"/>, which can belong to another
    /// package, under <paramref name="relationshipId"/>. A kind without its own part type becomes an extended part with
    /// the source's relationship type.
    /// </summary>
    internal ExcelPartRef AddPartLike(ExcelPartRef source, string relationshipId) {
        OpenXmlPart owner = _part ?? throw new InvalidOperationException("There is no part to add a part to.");
        OpenXmlPart sourcePart = source._part ?? throw new ArgumentException("There is no part to copy.", nameof(source));
        string contentType = sourcePart.ContentType;
        OpenXmlPart added;
        switch (sourcePart) {
            case DrawingsPart:
                added = owner.AddNewPart<DrawingsPart>(contentType, relationshipId);
                break;
            case ChartPart:
                added = owner.AddNewPart<ChartPart>(contentType, relationshipId);
                break;
            case ExtendedChartPart:
                added = owner.AddNewPart<ExtendedChartPart>(contentType, relationshipId);
                break;
            case ChartDrawingPart:
                added = owner.AddNewPart<ChartDrawingPart>(contentType, relationshipId);
                break;
            case ChartStylePart:
                added = owner.AddNewPart<ChartStylePart>(contentType, relationshipId);
                break;
            case ChartColorStylePart:
                added = owner.AddNewPart<ChartColorStylePart>(contentType, relationshipId);
                break;
            case ThemeOverridePart:
                added = owner.AddNewPart<ThemeOverridePart>(contentType, relationshipId);
                break;
            case ImagePart:
                added = owner.AddNewPart<ImagePart>(contentType, relationshipId);
                break;
            case EmbeddedPackagePart:
                added = owner.AddNewPart<EmbeddedPackagePart>(contentType, relationshipId);
                break;
            case EmbeddedObjectPart:
                added = owner.AddNewPart<EmbeddedObjectPart>(contentType, relationshipId);
                break;
            case DiagramColorsPart:
                added = owner.AddNewPart<DiagramColorsPart>(contentType, relationshipId);
                break;
            case DiagramDataPart:
                added = owner.AddNewPart<DiagramDataPart>(contentType, relationshipId);
                break;
            case DiagramLayoutDefinitionPart:
                added = owner.AddNewPart<DiagramLayoutDefinitionPart>(contentType, relationshipId);
                break;
            case DiagramPersistLayoutPart:
                added = owner.AddNewPart<DiagramPersistLayoutPart>(contentType, relationshipId);
                break;
            case DiagramStylePart:
                added = owner.AddNewPart<DiagramStylePart>(contentType, relationshipId);
                break;
            case VmlDrawingPart:
                added = owner.AddNewPart<VmlDrawingPart>(contentType, relationshipId);
                break;
            case WorksheetCommentsPart:
                added = owner.AddNewPart<WorksheetCommentsPart>(contentType, relationshipId);
                break;
            case WorksheetThreadedCommentsPart:
                added = owner.AddNewPart<WorksheetThreadedCommentsPart>(contentType, relationshipId);
                break;
            case WebExtensionPart:
                added = owner.AddNewPart<WebExtensionPart>(contentType, relationshipId);
                break;
            case CustomXmlPart:
                added = owner.AddNewPart<CustomXmlPart>(contentType, relationshipId);
                break;
            default:
                string extension = Path.GetExtension(sourcePart.Uri.OriginalString);
                added = owner.AddExtendedPart(
                    sourcePart.RelationshipType,
                    contentType,
                    string.IsNullOrEmpty(extension) ? ".bin" : extension,
                    relationshipId);
                break;
        }
        return new ExcelPartRef(added);
    }
}
