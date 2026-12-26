using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>Copies the printer's own settings that a worksheet's page setup refers to; both formats store the same bytes.</summary>
    internal static class XlsbWorksheetPrinterSettings {
        internal const string RelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "printerSettings";
        internal const string ContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings";

        internal static void Append(XlsbWorksheetFeatureRecords records, XlsbWorksheetFeatureContext context) {
            ExcelPartRef worksheet = ExcelPartRef.WorksheetForMetadata(context.Sheet);
            string? id = context.Sheet.WorksheetMetadataRoot.Child(OfficeXmlNamespaces.SpreadsheetML, "pageSetup").Attribute(OfficeXmlNamespaces.Relationships, "id");
            if (string.IsNullOrEmpty(id)) return;
            ExcelPartRef part = worksheet.GetPartById(id);
            // Excel ignores a page setup whose printer settings are gone, so a dangling id is simply not written.
            if (part.IsNone) return;
            if (context.Parts == null) {
                throw new NotSupportedException($"Native XLSB rewriting cannot add the printer settings of new worksheet '{context.Sheet.Name}'; save as .xlsx to keep them.");
            }
            if (part.Kind != ExcelPartKind.PrinterSettings) {
                throw new NotSupportedException($"Native XLSB generation found an invalid printer-settings relationship on worksheet '{context.Sheet.Name}'.");
            }
            string name = context.Parts.Names.Next("xl/printerSettings/printerSettings", ".bin");
            context.Parts.AddPart(new XlsbGeneratedPart(name, ContentType, part.ReadAllBytes()));
            records.PrinterSettingsRelationshipId = context.Parts.AddRelationship(RelationshipType, name, id);
        }
    }
}
