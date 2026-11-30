using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.LegacyXls.Biff;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.LegacyXls.Write;

internal static partial class LegacyXlsWriter {
    internal static (IReadOnlyList<BiffRecord> Globals, IReadOnlyList<BiffRecord> Worksheets) EncodeCalculationSettings(ExcelDocument document) =>
        EncodeCalculationSettings(ExcelPartRef.Workbook(document).Root, document.Sheets.Select(sheet => ExcelPartRef.Worksheet(sheet).Root));

    internal static (IReadOnlyList<BiffRecord> Globals, IReadOnlyList<BiffRecord> Worksheets) EncodeCalculationSettings(
        OfficeXmlNode workbook, IEnumerable<OfficeXmlNode> worksheets) {
        const int main = OfficeXmlNamespaces.SpreadsheetML;
        if (!LegacyXlsWritePreflight.SupportsWorkbookCalculationProperties(workbook, out string? reason))
            throw new NotSupportedException("Native XLS cannot encode " + reason + ".");

        OfficeXmlNode properties = workbook.Child(main, "calcPr");
        if (properties.NextSiblingNamed(main, "calcPr").Exists)
            throw new NotSupportedException("Native XLS cannot encode duplicate calculation properties.");

        foreach (OfficeXmlNode worksheet in worksheets) {
            foreach (OfficeXmlNode sheetProperties in worksheet.Children(main, "sheetCalcPr")) {
                if (!LegacyXlsWritePreflight.SupportsWorksheetCalculationProperties(sheetProperties))
                    throw new NotSupportedException("Native XLS cannot encode the worksheet calculation properties.");
            }
        }

        using var globals = new MemoryStream();
        using var records = new MemoryStream();
        WriteWorkbookCalculationSettingsRecords(globals, properties);
        WriteWorksheetCalculationSettingsRecords(records, properties);
        return (BiffRecordReader.ReadRecords(globals.ToArray(), new()), BiffRecordReader.ReadRecords(records.ToArray(), new()));
    }
}
