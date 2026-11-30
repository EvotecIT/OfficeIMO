using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    internal static class WorksheetIntegrityValidator {
        internal static void Validate(object worksheetPart, ExcelExecutionPolicy policy, string sheetName) {
            ArgumentNullException.ThrowIfNull(worksheetPart);
            ArgumentNullException.ThrowIfNull(policy);

            var mode = policy.WorksheetValidation;
            if (mode == ExcelWorksheetValidationMode.Disabled) {
                return;
            }

            if (mode == ExcelWorksheetValidationMode.DiagnosticsOnly && !policy.AreDiagnosticsRequested) {
                return;
            }

            try {
                OfficeXmlNode worksheet = ExcelPartRef.FromSdk(worksheetPart).Root;
                EnsureInvariants(worksheet, sheetName);

#if DEBUG
                if (policy.UseOpenXmlValidatorInDebug &&
                    (mode == ExcelWorksheetValidationMode.Always
                        || mode == ExcelWorksheetValidationMode.DebugOnly
                        || (mode == ExcelWorksheetValidationMode.DiagnosticsOnly && policy.AreDiagnosticsRequested))) {
                    ExcelDocument.ValidateWorksheetSchema(worksheet.SdkElement!, sheetName);
                }
#endif
            } catch (InvalidOperationException) {
                throw;
            } catch (Exception ex) {
                throw new InvalidOperationException($"Worksheet '{sheetName}' failed structural validation: {ex.Message}", ex);
            }
        }

        private static void EnsureInvariants(OfficeXmlNode worksheet, string sheetName) {
            if (!worksheet.Exists) throw new InvalidOperationException("Worksheet is missing.");
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode sheetData = worksheet.Child(spreadsheet, "sheetData");
            if (!sheetData.Exists) {
                return;
            }

            uint previousRowIndex = 0;
            foreach (OfficeXmlNode row in sheetData.Children(spreadsheet, "row")) {
                string? declaredRowIndex = row.Attribute("r");
                uint rowIndex = declaredRowIndex == null ? 0 : System.Xml.XmlConvert.ToUInt32(declaredRowIndex);
                if (rowIndex == 0) {
                    throw new InvalidOperationException($"Worksheet '{sheetName}' contains a row without a valid RowIndex.");
                }

                if (rowIndex <= previousRowIndex) {
                    throw new InvalidOperationException($"Worksheet '{sheetName}' contains non-increasing row indices (row {rowIndex}).");
                }

                previousRowIndex = rowIndex;

                int lastColumnIndex = 0;
                foreach (OfficeXmlNode cell in row.Children(spreadsheet, "c")) {
                    string? reference = cell.Attribute("r");
                    if (string.IsNullOrWhiteSpace(reference)) {
                        throw new InvalidOperationException($"Row {rowIndex} in worksheet '{sheetName}' contains a cell without a reference.");
                    }

                    var parsedRowIndex = GetRowIndex(reference!);
                    if (parsedRowIndex != rowIndex) {
                        throw new InvalidOperationException($"Cell '{reference}' in worksheet '{sheetName}' does not match its containing row {rowIndex}.");
                    }

                    int columnIndex = GetColumnIndex(reference!);
                    if (columnIndex <= lastColumnIndex) {
                        throw new InvalidOperationException($"Row {rowIndex} in worksheet '{sheetName}' has unsorted or duplicate cells at column index {columnIndex}.");
                    }

                    lastColumnIndex = columnIndex;
                }
            }
        }

        private static int GetColumnIndex(string cellReference) {
            int columnIndex = 0;
            foreach (char ch in cellReference) {
                if (!char.IsLetter(ch)) {
                    break;
                }

                columnIndex = (columnIndex * 26) + (char.ToUpperInvariant(ch) - 'A' + 1);
            }
            return columnIndex;
        }

        private static uint GetRowIndex(string cellReference) {
            int start = 0;
            while (start < cellReference.Length && char.IsLetter(cellReference[start])) {
                start++;
            }

            if (start >= cellReference.Length) {
                throw new InvalidOperationException($"Cell reference '{cellReference}' is missing a row component.");
            }

            uint rowIndex = 0;
            for (int i = start; i < cellReference.Length; i++) {
                char ch = cellReference[i];
                if (ch < '0' || ch > '9') {
                    throw new InvalidOperationException($"Cell reference '{cellReference}' has an invalid row component.");
                }

                uint digit = (uint)(ch - '0');
                if (rowIndex > (uint.MaxValue - digit) / 10) {
                    throw new InvalidOperationException($"Cell reference '{cellReference}' has an invalid row component.");
                }

                rowIndex = (rowIndex * 10) + digit;
            }

            if (rowIndex == 0) {
                throw new InvalidOperationException($"Cell reference '{cellReference}' has an invalid row component.");
            }

            return rowIndex;
        }
    }
}
