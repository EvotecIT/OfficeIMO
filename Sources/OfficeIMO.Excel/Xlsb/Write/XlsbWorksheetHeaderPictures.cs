using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Projection;
using OfficeIMO.Excel.Xlsb.Read;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>
    /// Links a generated worksheet to the VML drawing that holds its header and footer pictures with BrtLegacyDrawingHF
    /// (MS-XLSB 2.4.704). The drawing and its images are the same parts in both formats.
    /// </summary>
    internal static class XlsbWorksheetHeaderPictures {
        internal const string ElementName = "legacyDrawingHF";
        internal const int BrtLegacyDrawingHF = 552;

        private static readonly HashSet<string> ImageRelationship = new HashSet<string>(StringComparer.Ordinal) {
            OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "image",
        };

        internal static void Append(XlsbWorksheetFeatureRecords records, XlsbWorksheetFeatureContext context) {
            OfficeXmlNode reference = context.WorksheetMarkup.Child(OfficeXmlNamespaces.SpreadsheetML, ElementName);
            if (reference.IsNone) return;
            string? id = reference.Attribute(OfficeXmlNamespaces.Relationships, "id");
            ExcelPartRef part = ExcelPartRef.WorksheetForMetadata(context.Sheet).GetPartById(id);
            if (string.IsNullOrEmpty(id) || part.RelationshipType != XlsbCommentRelationships.VmlDrawing) {
                throw new NotSupportedException($"Native XLSB generation found an unsupported header or footer picture reference on worksheet '{context.Sheet.Name}'.");
            }
            if (context.Parts == null) {
                throw new NotSupportedException($"Native XLSB rewriting cannot add the header and footer pictures of new worksheet '{context.Sheet.Name}'; save as .xlsx to keep them.");
            }
            string name = new XlsbPartGraphCopier(context.Parts, ImageRelationship, ImageRelationship,
                "header and footer picture", $" on worksheet '{context.Sheet.Name}'").Copy(part);
            using var payload = new MemoryStream();
            XlsbPayloadWriter.WriteWideString(payload, context.Parts.AddRelationship(XlsbCommentRelationships.VmlDrawing, name, id));
            records.Drawings.Add(new XlsbGeneratedRecord(BrtLegacyDrawingHF, payload.ToArray()));
        }

        /// <summary>A rewrite keeps the source pictures, so the worksheet must still refer to them and their drawing be as it was.</summary>
        internal static void ValidateUnchanged(ExcelSheet sheet, XlsbSheet source, XlsbProjectionPreservationGuard guard) {
            OfficeXmlNode worksheet = XlsbWorksheetMarkup.Root(sheet);
            bool matches = XlsbWorksheetFeatureProjector.Matches(worksheet, source, ElementName);
            if (matches && worksheet.Child(OfficeXmlNamespaces.SpreadsheetML, ElementName).Attribute(OfficeXmlNamespaces.Relationships, "id") is string id) {
                matches = guard.MatchesCaptured(ExcelPartRef.WorksheetForMetadata(sheet).GetPartById(id));
            }
            if (!matches) {
                throw new NotSupportedException($"Native XLSB rewriting cannot change the header and footer pictures of worksheet '{sheet.Name}'; save as .xlsx to keep that change.");
            }
        }
    }
}
