using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel.Utilities;
using System.Globalization;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private const int MaximumSharedStringRepairItems = 65_536;

        internal void CleanupStyleAndSharedStringArtifacts(bool save = true) {
            var workbookPart = WorkbookPartRoot;

            NormalizeStylesheet(workbookPart);
            CleanupSharedStringArtifacts(workbookPart);

            if (save) {
                WorkbookRoot.Save();
            }
        }

        private void NormalizeStylesheet(WorkbookPart workbookPart) {
            int cellFormatCount = EditWorkbookStyles(styles => styles.NormalizeCellFormatReferences(), createDefaults: true, loadForSave: true);
            foreach (var worksheetPart in workbookPart.WorksheetParts) {
                var worksheet = worksheetPart.Worksheet ?? throw new InvalidOperationException("Worksheet is missing.");
                bool worksheetChanged = false;
                foreach (Row row in ExcelWorksheetScan.Rows(worksheet)) {
                    if (row is ExcelStoredRow stored && stored.IsStoreAvailable) {
                        for (int index = 0; index < stored.StoredCount; index++) {
                            ref ExcelStoredCell storedCell = ref stored.CellAt(index);
                            if (storedCell.HasStyle && storedCell.Style >= cellFormatCount) {
                                storedCell.Style = 0U;
                                worksheetChanged = true;
                            }
                        }
                    }
                    foreach (Cell cell in ExcelWorksheetScan.DomCells(row)) {
                        if (cell.StyleIndex?.Value >= cellFormatCount) {
                            cell.StyleIndex = 0U;
                            worksheetChanged = true;
                        }
                    }
                }

                if (worksheetChanged) {
                    worksheet.Save();
                }
            }
        }

        private void CleanupSharedStringArtifacts(WorkbookPart workbookPart) {
            SharedStringTablePart? sharedStringTablePart = workbookPart.SharedStringTablePart;
            var sharedStringTable = sharedStringTablePart?.SharedStringTable;
            int itemCount = sharedStringTable?.Elements<SharedStringItem>().Count() ?? 0;
            int sharedStringCellCount = 0;
            int remainingSharedStringRepairItems = MaximumSharedStringRepairItems;
            bool sharedStringTableChanged = false;

            foreach (var worksheetPart in workbookPart.WorksheetParts) {
                var worksheet = worksheetPart.Worksheet ?? throw new InvalidOperationException("Worksheet is missing.");
                bool worksheetChanged = false;
                // Returns false when the cell must become an inline string; repairs a short table otherwise.
                bool KeepSharedString(string rawValue) {
                    if (!TryParseSharedStringIndex(rawValue, out int sharedStringIndex)) {
                        return false;
                    }

                    if (sharedStringIndex >= itemCount) {
                        long repairGap = (long)sharedStringIndex - itemCount + 1L;
                        if (sharedStringTablePart == null || repairGap > remainingSharedStringRepairItems) {
                            return false;
                        }

                        sharedStringTable ??= sharedStringTablePart.SharedStringTable = new SharedStringTable();
                        remainingSharedStringRepairItems -= (int)repairGap;
                        while (itemCount <= sharedStringIndex) {
                            sharedStringTable.AppendChild(new SharedStringItem(new Text(string.Empty)));
                            itemCount++;
                        }
                        sharedStringTableChanged = true;
                    }

                    sharedStringCellCount++;
                    return true;
                }

                foreach (Row row in ExcelWorksheetScan.Rows(worksheet)) {
                    if (row is ExcelStoredRow stored && stored.IsStoreAvailable) {
                        // A stored cell is read as its DOM form would be; only a cell the cleanup rewrites joins the DOM.
                        for (int index = 0; index < stored.StoredCount;) {
                            ExcelStoredCell storedCell = stored.CellAt(index);
                            string rawValue = storedCell.Value ?? string.Empty;
                            if (storedCell.Type != ExcelStoredCellType.SharedString || KeepSharedString(rawValue)) {
                                index++;
                                continue;
                            }
                            ConvertSharedStringCellToInlineString(stored.Promote(index), rawValue);
                            worksheetChanged = true;
                        }
                    }

                    foreach (Cell cell in ExcelWorksheetScan.DomCells(row)) {
                        if (!IsSharedStringCell(cell)) {
                            continue;
                        }

                        string rawValue = ExcelWorksheetScan.FindValue(cell)?.Text ?? cell.InnerText ?? string.Empty;
                        if (!KeepSharedString(rawValue)) {
                            ConvertSharedStringCellToInlineString(cell, rawValue);
                            worksheetChanged = true;
                        }
                    }
                }

                if (worksheetChanged) {
                    worksheet.Save();
                }
            }

            if (sharedStringTablePart == null) {
                return;
            }

            sharedStringTable ??= sharedStringTablePart.SharedStringTable = new SharedStringTable();

            uint expectedCount = (uint)Math.Max(sharedStringCellCount, itemCount);
            uint expectedUniqueCount = (uint)itemCount;
            if (sharedStringTable.Count?.Value != expectedCount) {
                sharedStringTable.Count = expectedCount;
                sharedStringTableChanged = true;
            }
            if (sharedStringTable.UniqueCount?.Value != expectedUniqueCount) {
                sharedStringTable.UniqueCount = expectedUniqueCount;
                sharedStringTableChanged = true;
            }

            if (sharedStringTableChanged) {
                ExcelXmlPartWriter.SavePreservingLineEndings(sharedStringTablePart.GetStream, sharedStringTable.WriteTo);
                _sharedStringCache.Clear();
                _sharedStringTableCount = itemCount;
            }
        }

        private static bool TryParseSharedStringIndex(string text, out int index) {
            index = 0;
            if (string.IsNullOrEmpty(text)) {
                return false;
            }

            int parsed = 0;
            for (int i = 0; i < text.Length; i++) {
                int digit = text[i] - '0';
                if ((uint)digit > 9U || parsed > (int.MaxValue - digit) / 10) {
                    return int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out index)
                        && index >= 0;
                }

                parsed = (parsed * 10) + digit;
            }

            index = parsed;
            return true;
        }

        private static bool IsSharedStringCell(Cell cell) {
            var dataType = cell.DataType;
            return dataType?.Value == CellValues.SharedString
                || string.Equals(dataType?.InnerText, "s", StringComparison.Ordinal);
        }

        private static void ConvertSharedStringCellToInlineString(Cell cell, string rawValue) {
            cell.DataType = CellValues.InlineString;
            cell.RemoveAllChildren<CellValue>();
            cell.RemoveAllChildren<InlineString>();
            cell.AppendChild(new InlineString(new Text(rawValue)));
        }

    }
}
