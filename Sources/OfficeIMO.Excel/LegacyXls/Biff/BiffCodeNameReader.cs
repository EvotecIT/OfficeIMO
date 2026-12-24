using OfficeIMO.Excel.Legacy;

namespace OfficeIMO.Excel.LegacyXls.Biff {
    internal static class BiffCodeNameReader {
        internal static bool TryRead(BiffRecord record, string? sheetName, List<XlsImportDiagnostic> diagnostics, out string? codeName) {
            try {
                int offset = 0;
                string value = OfficeIMO.Core.Internal.OfficeXmlCharacters.Replace(BiffStringReader.ReadUnicodeString(record.Payload, ref offset).TrimEnd('\0'));
                if (value.Length > 31) {
                    diagnostics.Add(new XlsImportDiagnostic(
                        OfficeDiagnosticSeverity.Warning,
                        "xls-biff-codename-length-invalid",
                        "The CodeName record contains a VBA object name longer than 31 characters.",
                        sheetName: sheetName,
                        recordOffset: record.Offset,
                        recordType: record.Type));
                }

                codeName = string.IsNullOrEmpty(value) ? null : value;
                return true;
            } catch (InvalidDataException ex) {
                diagnostics.Add(new XlsImportDiagnostic(
                    OfficeDiagnosticSeverity.Warning,
                    "xls-biff-codename-invalid",
                    $"The CodeName record could not be read. {ex.Message}",
                    sheetName: sheetName,
                    recordOffset: record.Offset,
                    recordType: record.Type));
                codeName = null;
                return false;
            }
        }
    }
}
