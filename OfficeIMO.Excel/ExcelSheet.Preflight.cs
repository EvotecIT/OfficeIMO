using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private const int PreflightNamespace = OfficeXmlNamespaces.SpreadsheetML;

        private static readonly HashSet<string> PreflightElements = new(StringComparer.Ordinal) {
            "hyperlinks", "mergeCells", "dataValidations", "ignoredErrors", "customSheetViews", "sheetViews",
            "conditionalFormatting", "sheetProtection", "protectedRanges", "tableParts", "autoFilter",
            "printOptions", "pageMargins", "pageSetup", "rowBreaks", "colBreaks", "headerFooter",
            "drawing", "legacyDrawing", "legacyDrawingHF"
        };

        /// <summary>Removes empty containers and orphaned references on this worksheet to prevent Excel repairs.</summary>
        /// <param name="saveWorksheet">False when the package writer reads the worksheet in memory.</param>
        internal void Preflight(bool saveWorksheet = true) {
            WriteLock(() => {
                OfficeXmlNode worksheet = WorksheetMetadataRoot;
                ExcelPartRef part = ExcelPartRef.WorksheetForMetadata(this);
                CleanupHyperlinkArtifacts();
                if (!HasPreflightCandidates(worksheet, part)) return;

                CleanPreflightContainer(worksheet.Child(PreflightNamespace, "hyperlinks"), "hyperlink");
                CleanPreflightContainer(worksheet.Child(PreflightNamespace, "mergeCells"), "mergeCell");
                CleanPreflightContainer(worksheet.Child(PreflightNamespace, "dataValidations"), "dataValidation", updateCount: true);
                CleanPreflightContainer(worksheet.Child(PreflightNamespace, "ignoredErrors"), "ignoredError", updateCount: true);
                CleanPreflightContainer(worksheet.Child(PreflightNamespace, "customSheetViews"), "customSheetView");

                CleanupSheetViewArtifacts();
                CleanupPrintArtifacts();

                int priority = 1;
                foreach (OfficeXmlNode formatting in worksheet.Children(PreflightNamespace, "conditionalFormatting").ToList()) {
                    if (string.IsNullOrWhiteSpace(formatting.Attribute("sqref"))) {
                        formatting.Remove();
                        continue;
                    }
                    foreach (OfficeXmlNode rule in formatting.Children(PreflightNamespace, "cfRule").ToList()) {
                        if (rule.Attribute("type") == null) {
                            rule.Remove();
                            continue;
                        }
                        if (!int.TryParse(rule.Attribute("priority"), System.Globalization.NumberStyles.Integer,
                            System.Globalization.CultureInfo.InvariantCulture, out int previous) || previous != priority) {
                            rule.SetInt32Attribute("priority", priority);
                        }
                        priority++;
                    }
                    if (formatting.Child(PreflightNamespace, "cfRule").IsNone) formatting.Remove();
                }

                CleanupProtectionArtifacts();
                CleanupTableArtifacts();
                CleanupAutoFilterArtifacts();
                CleanupCommentArtifacts();
                CleanupHeaderFooterPictureArtifacts();
                CleanupWorksheetDrawingArtifacts();
                DropOrphanedWorksheetPart(worksheet.Child(PreflightNamespace, "drawing"), part);
                DropOrphanedWorksheetPart(worksheet.Child(PreflightNamespace, "legacyDrawingHF"), part);
                if (saveWorksheet) part.SaveRoot();
            });
            _requiresSavePreparation = false;
        }

        private static void CleanPreflightContainer(OfficeXmlNode container, string childName, bool updateCount = false) {
            if (container.IsNone) return;
            int count = container.Children(PreflightNamespace, childName).Count;
            if (count == 0) container.Remove();
            else if (updateCount) container.SetUInt32Attribute("count", (uint)count);
        }

        private static void DropOrphanedWorksheetPart(OfficeXmlNode reference, ExcelPartRef worksheet) {
            if (reference.Attribute(OfficeXmlNamespaces.Relationships, "id") is string id && worksheet.GetPartById(id).IsNone) {
                reference.Remove();
            }
        }

        private static bool HasPreflightCandidates(OfficeXmlNode worksheet, ExcelPartRef part) {
            foreach (OfficeXmlNode child in worksheet.Children()) {
                if (child.NamespaceId == PreflightNamespace && PreflightElements.Contains(child.LocalName)) return true;
            }

            const string relationships = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix;
            foreach (var (_, related) in part.Parts) {
                if (related.Kind is ExcelPartKind.Table or ExcelPartKind.Drawings
                    || related.RelationshipType is relationships + "comments" or relationships + "vmlDrawing") return true;
            }
            return false;
        }
    }
}
