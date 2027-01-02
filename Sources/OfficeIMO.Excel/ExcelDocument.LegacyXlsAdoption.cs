using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Legacy;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Excel.LegacyXls;
using OfficeIMO.Excel.LegacyXls.Model;

namespace OfficeIMO.Excel;

public partial class ExcelDocument {
    /// <summary>Validates the candidate before destination mutation so successful saves can rebase the retained native source safely.</summary>
    private LegacyXlsWorkbook? PrepareNativeLegacyXlsAdoption(byte[] bytes, CancellationToken token, string? password = null) {
        if (SourceFormat != ExcelFileFormat.Xls) return null;
        var workbook = LegacyXlsWorkbook.Load(bytes, new LegacyXlsImportOptions {
            MaxInputBytes = Math.Max(LegacyXlsImportOptions.DefaultMaxInputBytes, bytes.Length),
            // Images left out when the workbook was loaded are still in these bytes, so the limit of that load applies again.
            MaxDecodedImageBytes = Math.Max(_legacyXlsMaxDecodedImageBytes ?? LegacyXlsImportOptions.DefaultMaxInputBytes, bytes.Length),
            CancellationToken = token, Password = password
        });
        var errors = workbook.Diagnostics.Where(diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error).ToArray();
        if (errors.Length != 0) throw new InvalidDataException("Native XLS output failed validation: " + FormatLegacyXlsDiagnostics(errors));
        return workbook;
    }

    private const int AdoptedSheetNamespace = OfficeXmlNamespaces.SpreadsheetML;

    private void AdoptNativeLegacyXlsAfterWrite(LegacyXlsWorkbook? workbook, CancellationToken token) {
        if (workbook == null) return;
        foreach (var sheet in Sheets) {
            var native = workbook.Worksheets.FirstOrDefault(item => item.Name == sheet.Name);
            if (native == null) continue;
            OfficeXmlNode worksheet = sheet.WorksheetMetadataRoot;
            foreach (LegacyXlsCell cached in native.Cells) {
                if (!cached.IsFormula || cached.Kind != LegacyXlsCellValueKind.Text || cached.Value is not "") continue;
                ExcelGridCell? cell = sheet.TryGetExistingCell(cached.Row, cached.Column);
                if (cell == null || cell.CellFormula != null) continue;
                cell.InlineString = default;
                cell.ValueType = ExcelCellValueType.String;
                cell.ValueText = string.Empty;
            }
            if (!string.IsNullOrEmpty(native.CodeName)) {
                worksheet.GetOrPrependChild(AdoptedSheetNamespace, "sheetPr").SetAttribute("codeName", native.CodeName);
            }
        }
        foreach (OfficeXmlNode name in WorkbookRootNode.Child(AdoptedSheetNamespace, "definedNames").Children(AdoptedSheetNamespace, "definedName")) {
            string? text = name.Attribute("name");
            int? sheetIndex = name.UInt32Attribute("localSheetId") is uint scope ? checked((int)scope) : null;
            var native = workbook.DefinedNames.FirstOrDefault(item => item.Name == text && item.LocalSheetIndex == sheetIndex);
            if (native != null) name.SetInnerText(ExcelFormulaReferenceRewriter.ResizeRelativeWrap(
                native.Reference, 65536, 256, ExcelA1.MaxRows, ExcelA1.MaxColumns));
        }
        var association = FilePath;
        MarkLoadedFromLegacyXls(_legacyXlsSourcePath, workbook, token);
        FilePath = association;
        MarkPackageClean(null);
    }
}
