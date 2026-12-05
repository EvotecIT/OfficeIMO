namespace OfficeIMO.Excel {
    internal static class WorksheetIntegrityValidator {
        internal static void Validate(ExcelSheet sheet, ExcelExecutionPolicy policy) {
            ArgumentNullException.ThrowIfNull(sheet);
            ArgumentNullException.ThrowIfNull(policy);

            var mode = policy.WorksheetValidation;
            if (mode == ExcelWorksheetValidationMode.Disabled) {
                return;
            }

            if (mode == ExcelWorksheetValidationMode.DiagnosticsOnly && !policy.AreDiagnosticsRequested) {
                return;
            }

            string sheetName = sheet.Name;
            try {
                EnsureInvariants(sheet.GetWorksheetGridIncludingPendingCells(), sheetName);

#if DEBUG
                if (policy.UseOpenXmlValidatorInDebug &&
                    (mode == ExcelWorksheetValidationMode.Always
                        || mode == ExcelWorksheetValidationMode.DebugOnly
                        || (mode == ExcelWorksheetValidationMode.DiagnosticsOnly && policy.AreDiagnosticsRequested))) {
                    string? outOfOrder = ExcelSheet.FindOutOfOrderWorksheetElement(sheet.WorksheetMetadataRoot);
                    if (outOfOrder != null)
                        throw new InvalidOperationException($"Worksheet '{sheetName}' contains an out-of-order '{outOfOrder}' element.");
                }
#endif
            } catch (InvalidOperationException) {
                throw;
            } catch (Exception ex) {
                throw new InvalidOperationException($"Worksheet '{sheetName}' failed structural validation: {ex.Message}", ex);
            }
        }

        private static void EnsureInvariants(ExcelWorksheetGrid grid, string sheetName) {
            uint previousRowIndex = 0;
            foreach (ExcelGridRow row in grid.Rows) {
                uint rowIndex = row.RowIndex ?? 0U;
                if (rowIndex == 0) {
                    throw new InvalidOperationException($"Worksheet '{sheetName}' contains a row without a valid RowIndex.");
                }

                if (rowIndex <= previousRowIndex) {
                    throw new InvalidOperationException($"Worksheet '{sheetName}' contains non-increasing row indices (row {rowIndex}).");
                }

                previousRowIndex = rowIndex;

                int lastColumnIndex = 0;
                int compact = 0;
                foreach (ExcelGridCell cell in row.MarkupCellsBesideStoredFormulas) {
                    int preceding = row.CompactsBefore(cell);
                    while (compact < preceding) CheckColumn(row.CompactCellAt(compact++).Column, rowIndex, sheetName, ref lastColumnIndex);
                    string? reference = cell.Reference;
                    if (string.IsNullOrWhiteSpace(reference)) {
                        throw new InvalidOperationException($"Row {rowIndex} in worksheet '{sheetName}' contains a cell without a reference.");
                    }

                    var parsedRowIndex = GetRowIndex(reference!);
                    if (parsedRowIndex != rowIndex) {
                        throw new InvalidOperationException($"Cell '{reference}' in worksheet '{sheetName}' does not match its containing row {rowIndex}.");
                    }

                    CheckColumn(GetColumnIndex(reference!), rowIndex, sheetName, ref lastColumnIndex);
                }
                while (compact < row.CompactCount) CheckColumn(row.CompactCellAt(compact++).Column, rowIndex, sheetName, ref lastColumnIndex);
            }
        }

        private static void CheckColumn(int columnIndex, uint rowIndex, string sheetName, ref int lastColumnIndex) {
            if (columnIndex <= lastColumnIndex) {
                throw new InvalidOperationException($"Row {rowIndex} in worksheet '{sheetName}' has unsorted or duplicate cells at column index {columnIndex}.");
            }
            lastColumnIndex = columnIndex;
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
