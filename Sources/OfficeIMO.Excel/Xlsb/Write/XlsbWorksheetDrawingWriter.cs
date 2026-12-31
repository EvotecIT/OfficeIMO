using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Excel.Xlsb.Package;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>
    /// Links a generated worksheet to its DrawingML drawing with BrtDrawing (MS-XLSB 2.4.354). The drawing part and the
    /// parts it uses (images, charts, chart styles and colors, chart drawings, embedded chart data) are the same XML and
    /// binary parts an XLSX package holds, so they are copied with their content types and relationship ids.
    /// </summary>
    internal static class XlsbWorksheetDrawingWriter {
        internal const int BrtDrawing = 550;
        private const int MaximumRelationshipIdLength = 255;
        private const string OfficeRelationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
        internal const string DrawingRelationshipType = OfficeRelationships + "drawing";

        // Relationship types a drawing graph may use. Anything else (OLE objects, controls, custom XML) is refused until its
        // XLSB output is proven in Excel.
        private static readonly HashSet<string> InternalRelationshipTypes = new HashSet<string>(StringComparer.Ordinal) {
            OfficeRelationships + "image",
            OfficeRelationships + "chart",
            OfficeRelationships + "chartUserShapes",
            OfficeRelationships + "package",
            OfficeRelationships + "themeOverride",
            "http://schemas.microsoft.com/office/2007/relationships/hdphoto",
            "http://schemas.microsoft.com/office/2011/relationships/chartStyle",
            "http://schemas.microsoft.com/office/2011/relationships/chartColorStyle",
            // Waterfall, funnel, treemap and the other newer charts.
            "http://schemas.microsoft.com/office/2014/relationships/chartEx",
            // SmartArt.
            OfficeRelationships + "diagramData",
            OfficeRelationships + "diagramLayout",
            OfficeRelationships + "diagramQuickStyle",
            OfficeRelationships + "diagramColors",
            "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing",
        };

        private static readonly HashSet<string> ExternalRelationshipTypes = new HashSet<string>(StringComparer.Ordinal) {
            OfficeRelationships + "hyperlink",
            OfficeRelationships + "image",
        };

        internal static void Append(XlsbWorksheetFeatureRecords records, XlsbWorksheetFeatureContext context) {
            ExcelPartRef worksheet = ExcelPartRef.Worksheet(context.Sheet);
            ExcelPartRef part = Resolve(context.Sheet, worksheet);
            if (part.IsNone) return;
            if (context.Parts == null) {
                throw new NotSupportedException($"Native XLSB rewriting cannot add a drawing to worksheet '{context.Sheet.Name}'; save as .xlsx to keep its images and charts.");
            }
            string drawingPartName = CreateCopier(context.Parts, $" on worksheet '{context.Sheet.Name}'", context.FilterControls?.FilterDrawing(part)).Copy(part);
            // Keep the relationship id of the editable model so the adopted package and the model still agree.
            string relationshipId = context.Parts.AddRelationship(DrawingRelationshipType, drawingPartName, worksheet.GetIdOfPart(part));
            records.Drawings.Add(Create(relationshipId));
        }

        /// <summary>Copies a drawing with everything it shows into <paramref name="parts"/>.</summary>
        internal static XlsbPartGraphCopier CreateCopier(XlsbWorksheetPackageParts parts, string location, byte[]? content = null) =>
            new XlsbPartGraphCopier(parts, InternalRelationshipTypes, ExternalRelationshipTypes, "drawing", location) { RootContent = content };

        /// <summary>Finds the worksheet drawing part and rejects a drawing reference whose target is unsupported.</summary>
        private static ExcelPartRef Resolve(ExcelSheet sheet, ExcelPartRef worksheet) {
            var drawings = sheet.WorksheetMetadataRoot.Children(OfficeXmlNamespaces.SpreadsheetML, "drawing");
            ExcelPartRef owned = worksheet.Drawings;
            if (drawings.Count == 0) {
                if (owned.Exists) {
                    throw new NotSupportedException($"Native XLSB generation found a drawing part on worksheet '{sheet.Name}' that the worksheet does not reference.");
                }
                return default;
            }
            OfficeXmlNode drawing = drawings.First();
            if (drawings.Count > 1 || drawing.FirstChild.Exists || ExcelDocument.HasMiscellaneousPartChildren(drawing)
                || drawing.Attributes().Count != 1 || drawing.Attribute(OfficeXmlNamespaces.Relationships, "id") is not string id
                || worksheet.GetPartById(id) is not { Kind: ExcelPartKind.Drawings } target || target != owned) {
                throw new NotSupportedException($"Native XLSB generation found an unsupported drawing reference on worksheet '{sheet.Name}'.");
            }
            return target;
        }

        /// <summary>Whether a loaded worksheet still links the drawing it came with and nothing in that drawing's graph changed.</summary>
        internal static bool IsUnchanged(ExcelSheet sheet, Model.XlsbSheet source, Model.XlsbWorkbook workbook, XlsbProjectionPreservationGuard guard, XlsbFilterControlTable filterControls) {
            ExcelPartRef part = Resolve(sheet, ExcelPartRef.Worksheet(sheet));
            if (part.IsNone || source.DrawingPartName == null) return part.IsNone && source.DrawingPartName == null;
            return workbook.ProjectionPartUris.TryGetValue(source.DrawingPartName, out string? projected)
                && string.Equals(projected, part.Name, StringComparison.Ordinal) && guard.MatchesCapturedGraph(part)
                && (filterControls.KeepsSource || filterControls.FilterDrawing(part) == null);
        }

        internal static XlsbGeneratedRecord Create(string relationshipId) {
            if (relationshipId.Length == 0 || relationshipId.Length > MaximumRelationshipIdLength || relationshipId.IndexOf('\0') >= 0) {
                throw new NotSupportedException($"Native XLSB generation cannot encode drawing relationship id '{relationshipId}'.");
            }
            using var payload = new MemoryStream(4 + relationshipId.Length * 2);
            XlsbPayloadWriter.WriteNullableWideString(payload, relationshipId);
            return new XlsbGeneratedRecord(BrtDrawing, payload.ToArray());
        }
    }
}
