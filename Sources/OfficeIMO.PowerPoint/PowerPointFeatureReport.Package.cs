using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        private readonly record struct FeaturePart(LegacyPptPartView Part, string RelationshipType) {
            internal string Name => Part.Name;
            internal string ContentType => Part.ContentType ?? string.Empty;
            internal bool HasContentType(string contentType) => Part.HasContentType(contentType);
            internal bool IsOfficeRelationship(string name) =>
                RelationshipType == OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + name;
        }

        private static IEnumerable<FeaturePart> EnumerateFeatureParts(LegacyPptPackageView package) {
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var pending = new Stack<(FeaturePart Part, int Depth)>();
            int relationshipCount = 0;
            AddTargets(package.PackageRelationships, 0);
            while (pending.Count != 0) {
                (FeaturePart part, int depth) = pending.Pop();
                if (depth > MaxFeatureInspectionDepth) {
                    throw new InvalidDataException($"PowerPoint feature inspection exceeded the supported relationship depth of {MaxFeatureInspectionDepth}.");
                }
                if (!seen.Add(part.Name)) continue;
                if (seen.Count > MaxFeatureInspectionParts) {
                    throw new InvalidDataException($"PowerPoint feature inspection exceeded the supported part limit of {MaxFeatureInspectionParts}.");
                }
                yield return part;
                AddTargets(part.Part.Relationships, depth + 1);
            }

            void AddTargets(IReadOnlyList<LegacyPptRelationshipView> relationships, int depth) {
                foreach (LegacyPptRelationshipView edge in relationships) {
                    if (++relationshipCount > MaxFeatureInspectionRelationships) {
                        throw new InvalidDataException($"PowerPoint feature inspection exceeded the supported relationship limit of {MaxFeatureInspectionRelationships}.");
                    }
                    string type = OfficeXmlNamespaces.NormalizeRelationshipType(edge.Type);
                    if (!edge.TargetPart.IsNone && !IsFeatureReferenceRelationship(type)) {
                        pending.Push((new FeaturePart(edge.TargetPart, type), depth));
                    }
                }
            }
        }

        private static bool IsFeatureReferenceRelationship(string type) =>
            type is PowerPointPartRef.HyperlinkRelationshipType or VideoDataRelationshipType or AudioDataRelationshipType or MediaDataRelationshipType;

        private static List<string> DescribeParts(IEnumerable<FeaturePart> parts) =>
            SortFeatureDetails(parts.Select(part => $"{part.Name} ({part.ContentType})"));

        private static List<string> SortFeatureDetails(IEnumerable<string> details) =>
            details.Distinct(StringComparer.OrdinalIgnoreCase).OrderBy(detail => detail, StringComparer.OrdinalIgnoreCase).ToList();

        private static List<string> DescribePackageFoundationParts(IEnumerable<FeaturePart> parts) =>
            DescribeParts(parts.Where(part =>
                part.RelationshipType is PowerPointPartRef.SlideMasterRelationshipType or PowerPointPartRef.SlideLayoutRelationshipType
                    or PowerPointPartRef.ThemeRelationshipType
                    or OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "tableStyles"
                    or "http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail"
                    or LegacyPptPackageView.NotesMasterRelationshipType ||
                part.Name.IndexOf("/viewProps", StringComparison.OrdinalIgnoreCase) >= 0));

        private static List<string> DescribePartsByUri(IEnumerable<FeaturePart> parts, string fragment) =>
            DescribeParts(parts.Where(part => part.Name.IndexOf(fragment, StringComparison.OrdinalIgnoreCase) >= 0));

        private static List<string> DescribePartsByUriOrContentType(IEnumerable<FeaturePart> parts, string fragment) =>
            DescribeParts(parts.Where(part => part.Name.IndexOf(fragment, StringComparison.OrdinalIgnoreCase) >= 0 ||
                part.ContentType.IndexOf(fragment, StringComparison.OrdinalIgnoreCase) >= 0));

        private static List<string> DescribeActiveXControlParts(IEnumerable<FeaturePart> parts) =>
            DescribeParts(parts.Where(part =>
                part.HasContentType("application/vnd.ms-office.activeX+xml") ||
                part.HasContentType("application/vnd.ms-office.activeX") ||
                part.HasContentType("application/vnd.ms-office.activeX.bin")));

        private static List<string> DescribeWebExtensionParts(IEnumerable<FeaturePart> parts) =>
            DescribeParts(parts.Where(part =>
                part.HasContentType("application/vnd.ms-office.webextension+xml") ||
                part.HasContentType("application/vnd.ms-office.webextensiontaskpanes+xml")));

        private static List<string> DescribeDigitalSignatureParts(IEnumerable<FeaturePart> parts) =>
            DescribeParts(parts.Where(part => part.Name.IndexOf("/_xmlsignatures/", StringComparison.OrdinalIgnoreCase) >= 0
                || part.ContentType.IndexOf("digital-signature", StringComparison.OrdinalIgnoreCase) >= 0
                || part.ContentType.IndexOf("xmlsignature", StringComparison.OrdinalIgnoreCase) >= 0));

        private static List<string> DescribeDiagramParts(IEnumerable<FeaturePart> parts) =>
            DescribeParts(parts.Where(part =>
                part.IsOfficeRelationship("diagramData") || part.IsOfficeRelationship("diagramLayout") ||
                part.IsOfficeRelationship("diagramColors") || part.IsOfficeRelationship("diagramQuickStyle") ||
                part.RelationshipType == "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing"));

        private static List<string> DescribeNonChartEmbeddedPackageParts(IEnumerable<FeaturePart> parts,
            ISet<string> editableOleParts, ISet<FeaturePart> chartWorkbooks) =>
            DescribeParts(parts.Where(part =>
                (part.RelationshipType is EmbeddedPackageRelationshipType or EmbeddedObjectRelationshipType) &&
                !chartWorkbooks.Contains(part) && !editableOleParts.Contains(part.Name)));

        private static HashSet<FeaturePart> GetSafeChartWorkbookParts(IEnumerable<FeaturePart> parts) {
            var workbooks = new HashSet<FeaturePart>();
            foreach (FeaturePart chart in parts) {
                if (!chart.IsOfficeRelationship("chart") && chart.RelationshipType != OfficeOpenXmlChartExWriter.RelationshipType) continue;
                foreach (LegacyPptRelationshipView edge in chart.Part.Relationships) {
                    LegacyPptPartView workbook = edge.TargetPart;
                    if (!workbook.IsNone && edge.IsType(EmbeddedPackageRelationshipType) &&
                        workbook.HasContentType(ChartWorkbookContentType) &&
                        IsSafeChartWorkbookPart(chart.Part.Root, edge.Id, workbook.ContentType, workbook.OpenContent)) {
                        workbooks.Add(new FeaturePart(workbook, EmbeddedPackageRelationshipType));
                    }
                }
            }
            return workbooks;
        }

        private static bool IsValidEditableVbaProject(LegacyPptPartView part) {
            if (part.IsNone || part.Relationships.Any(edge => !edge.TargetPart.IsNone &&
                !IsFeatureReferenceRelationship(OfficeXmlNamespaces.NormalizeRelationshipType(edge.Type)))) return false;
            try {
                return LegacyPptVbaProjectCodec.IsValidProject(part.ReadBytes(OfficeVbaProjectInfo.DefaultMaxProjectBytes), out _);
            } catch (Exception error) when (error is IOException or InvalidDataException) {
                return false;
            }
        }

        private static List<string> DescribeExternalHyperlinkRelationships(IEnumerable<FeaturePart> parts) =>
            SortFeatureDetails(parts.SelectMany(part => part.Part.Relationships
                .Where(edge => edge.IsExternal && edge.IsType(PowerPointPartRef.HyperlinkRelationshipType)
                    && HasFeatureHyperlinkReference(part.Part.Root, edge.Id))
                .Select(edge => $"{part.Name}: {edge.Id} -> {FormatFeatureTarget(edge.Target)}")));

        private static bool HasFeatureHyperlinkReference(OfficeXmlNode root, string id) {
            return HasReference(root) || ReportDescendants(root).Any(HasReference);

            bool HasReference(OfficeXmlNode node) =>
                string.Equals(node.Attribute(OfficeXmlNamespaces.Relationships, "id"), id, StringComparison.OrdinalIgnoreCase);
        }

        private static List<string> DescribeExternalPackageRelationships(IEnumerable<FeaturePart> parts) =>
            SortFeatureDetails(parts.SelectMany(part => part.Part.Relationships
                .Where(edge => edge.IsExternal && !edge.IsType(PowerPointPartRef.HyperlinkRelationshipType))
                .Select(edge => $"{part.Name}: {edge.Id} ({OfficeXmlNamespaces.NormalizeRelationshipType(edge.Type)}) -> {FormatFeatureTarget(edge.Target)}")));

        private static string FormatFeatureTarget(string value) =>
            Uri.TryCreate(value, UriKind.RelativeOrAbsolute, out Uri? parsed) ? parsed.ToString() : value;
    }
}
