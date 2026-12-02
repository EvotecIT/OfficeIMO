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
            foreach (ExcelSheet sheet in GetSheetsForLockedOperation()) {
                bool worksheetChanged = false;
                foreach (ExcelGridRow row in sheet.GetOrCreateSheetData().Rows) {
                    if (row.CompactCount > 0) {
                        for (int index = 0; index < row.CompactCount; index++) {
                            ref ExcelStoredCell storedCell = ref row.CompactCellAt(index);
                            if (storedCell.HasStyle && storedCell.Style >= cellFormatCount) {
                                storedCell.Style = 0U;
                                worksheetChanged = true;
                            }
                        }
                    }
                    foreach (ExcelGridCell cell in ExcelWorksheetScan.DomCells(row)) {
                        if (cell.StyleIndex >= cellFormatCount) {
                            cell.StyleIndex = 0U;
                            worksheetChanged = true;
                        }
                    }
                }

                if (worksheetChanged) {
                    sheet.SaveWorksheetMetadata();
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

            foreach (ExcelSheet sheet in GetSheetsForLockedOperation()) {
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

                foreach (ExcelGridRow row in sheet.GetOrCreateSheetData().Rows) {
                    if (row.CompactCount > 0) {
                        // A stored cell is read as its DOM form would be; only a cell the cleanup rewrites joins the DOM.
                        for (int index = 0; index < row.CompactCount;) {
                            ExcelStoredCell storedCell = row.CompactCellAt(index);
                            string rawValue = storedCell.Value ?? string.Empty;
                            if (storedCell.Type != ExcelStoredCellType.SharedString || KeepSharedString(rawValue)) {
                                index++;
                                continue;
                            }
                            ConvertSharedStringCellToInlineString(row.PromoteCompactCell(index, checked((int)row.RowIndex.GetValueOrDefault())), rawValue);
                            worksheetChanged = true;
                        }
                    }

                    foreach (ExcelGridCell cell in ExcelWorksheetScan.DomCells(row)) {
                        if (!IsSharedStringCell(cell)) {
                            continue;
                        }

                        string rawValue = cell.ValueText ?? cell.Markup.InnerText;
                        if (!KeepSharedString(rawValue)) {
                            ConvertSharedStringCellToInlineString(cell, rawValue);
                            worksheetChanged = true;
                        }
                    }
                }

                if (worksheetChanged) {
                    sheet.SaveWorksheetMetadata();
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

        private static bool IsSharedStringCell(ExcelGridCell cell) => cell.ValueType == ExcelCellValueType.SharedString;

        private static void ConvertSharedStringCellToInlineString(ExcelGridCell cell, string rawValue) {
            cell.ValueType = ExcelCellValueType.InlineString;
            cell.ValueText = null;
            cell.InlineString = default;
            var inline = cell.GetOrCreateInlineString();
            inline.Append(inline.CreateElement(inline.NamespaceId, "t")).SetInnerText(rawValue);
        }

    }
}
