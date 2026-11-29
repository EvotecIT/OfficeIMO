using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Excel.LegacyXls;
using OfficeIMO.Excel.LegacyXls.Model;
using OfficeIMO.Excel.LegacyXls.Diagnostics;

namespace OfficeIMO.Excel;

public partial class ExcelDocument {
    /// <summary>Validates the candidate before destination mutation so successful saves can rebase the retained native source safely.</summary>
    private LegacyXlsWorkbook? PrepareNativeLegacyXlsAdoption(byte[] bytes, CancellationToken token, string? password = null) {
        if (SourceFormat != ExcelFileFormat.Xls) return null;
        var workbook = LegacyXlsWorkbook.Load(bytes, new LegacyXlsImportOptions {
            MaxInputBytes = Math.Max(64 * 1024 * 1024, bytes.Length),
            MaxDecodedImageBytes = Math.Max(64 * 1024 * 1024, bytes.Length),
            CancellationToken = token, Password = password
        });
        var errors = workbook.Diagnostics.Where(diagnostic => diagnostic.Severity == LegacyXlsDiagnosticSeverity.Error).ToArray();
        if (errors.Length != 0) throw new InvalidDataException("Native XLS output failed validation: " + FormatLegacyXlsDiagnostics(errors));
        return workbook;
    }

    private const int AdoptedSheetNamespace = OfficeXmlNamespaces.SpreadsheetML;

    private static readonly OfficeXmlChildOrder AdoptedCellChildOrder = new(
        new[] { AdoptedSheetNamespace, AdoptedSheetNamespace, AdoptedSheetNamespace, AdoptedSheetNamespace },
        new[] { "f", "v", "is", "extLst" }, new[] { 0, 1, 2, 3 });

    private void AdoptNativeLegacyXlsAfterWrite(LegacyXlsWorkbook? workbook, CancellationToken token) {
        if (workbook == null) return;
        foreach (var sheet in Sheets) {
            var native = workbook.Worksheets.FirstOrDefault(item => item.Name == sheet.Name);
            if (native == null) continue;
            OfficeXmlNode worksheet = sheet.WorksheetGridRoot;
            var cleared = new HashSet<string>(native.Cells
                .Where(cell => cell.IsFormula && cell.Kind == LegacyXlsCellValueKind.Text && cell.Value is string { Length: 0 })
                .Select(cell => ExcelA1.CellReference(cell.Row, cell.Column)), StringComparer.Ordinal);
            if (cleared.Count != 0) {
                foreach (OfficeXmlNode row in worksheet.Child(AdoptedSheetNamespace, "sheetData").Children(AdoptedSheetNamespace, "row")) {
                    foreach (OfficeXmlNode cell in row.Children(AdoptedSheetNamespace, "c")) {
                        if (!cleared.Contains(cell.Attribute("r") ?? string.Empty) || cell.Child(AdoptedSheetNamespace, "f").Exists) continue;
                        cell.Child(AdoptedSheetNamespace, "is").Remove();
                        cell.SetAttribute("t", "str");
                        cell.SetChildText(AdoptedSheetNamespace, "v", string.Empty, AdoptedCellChildOrder);
                    }
                }
            }
            if (!string.IsNullOrEmpty(native.CodeName)) {
                worksheet.GetOrPrependChild(AdoptedSheetNamespace, "sheetPr").SetAttribute("codeName", native.CodeName);
            }
        }
        foreach (OfficeXmlNode name in WorkbookRootNode.Child(AdoptedSheetNamespace, "definedNames").Children(AdoptedSheetNamespace, "definedName")) {
            string? text = name.Attribute("name");
            int? sheetIndex = name.UInt32Attribute("localSheetId") is uint scope ? checked((int)scope) : null;
            var native = workbook.DefinedNames.FirstOrDefault(item => item.Name == text && item.LocalSheetIndex == sheetIndex);
            if (native != null) name.SetInnerText(native.Reference);
        }
        var association = FilePath;
        MarkLoadedFromLegacyXls(_legacyXlsSourcePath, workbook, token);
        FilePath = association;
        MarkPackageClean(null);
    }
}
