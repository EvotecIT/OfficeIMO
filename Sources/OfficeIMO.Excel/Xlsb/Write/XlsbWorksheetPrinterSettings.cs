using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Xlsb.Model;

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
            records.PrinterSettingsRelationshipId = Append(context.Parts, part, id!);
        }

        /// <summary>Copies the settings. A loaded part goes back under its own name.</summary>
        internal static string Append(XlsbWorksheetPackageParts parts, ExcelPartRef part, string id) {
            if (parts.Source?.TryGetSourceName(part, out string name) != true) name = parts.Names.Next("xl/printerSettings/printerSettings", ".bin");
            parts.AddPart(new XlsbGeneratedPart(name, ContentType, part.ReadAllBytes()));
            return parts.AddRelationship(RelationshipType, name, id);
        }

        /// <summary>The relationship id that a changed page setup of a loaded worksheet can name: null when the settings behind it are gone.</summary>
        internal static string? FindId(ExcelSheet sheet, XlsbSheet source, string? id) {
            if (string.IsNullOrEmpty(id)) return null;
            ExcelPartRef part = ExcelPartRef.WorksheetForMetadata(sheet).GetPartById(id);
            if (part.IsNone) return null;
            bool taken = id != source.PageSetup?.PrinterSettingsRelationshipId && source.Relationships.TryGetValue(id!, out var other)
                && !other.Type.EndsWith("/hyperlink", StringComparison.Ordinal);
            if (part.Kind != ExcelPartKind.PrinterSettings || taken) {
                throw new NotSupportedException($"Native XLSB rewriting cannot add printer settings to worksheet '{sheet.Name}', because their relationship id is in use. Save as .xlsx to retain them.");
            }
            return id;
        }
    }
}
