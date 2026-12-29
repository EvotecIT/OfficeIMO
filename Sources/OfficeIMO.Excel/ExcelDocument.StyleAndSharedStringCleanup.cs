using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Excel.Utilities;
using System.Globalization;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private const int MaximumSharedStringRepairItems = 65_536;

        internal void CleanupStyleAndSharedStringArtifacts(bool save = true) {
            ExcelPartRef workbook = ExcelPartRef.Workbook(this);

            NormalizeStylesheet();
            CleanupSharedStringArtifacts(workbook);

            if (save) {
                workbook.SaveRoot();
            }
        }

        private void NormalizeStylesheet() {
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
                    // Stored formulas carry no shared string, and their style was checked with the compact cells.
                    if (row.MarkupCellsBesideStoredFormulas.Count == 0) continue;
                    foreach (ExcelGridCell cell in row.MarkupCellsBesideStoredFormulas.ToList()) {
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

        private void CleanupSharedStringArtifacts(ExcelPartRef workbook) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            ExcelPartRef sharedStringTablePart = workbook.WorkbookSharedStrings;
            OfficeXmlNode sharedStringTable = sharedStringTablePart.Root;
            int itemCount = sharedStringTable.Children(ns, "si").Count;
            int sharedStringCellCount = 0;
            int remainingSharedStringRepairItems = MaximumSharedStringRepairItems;
            bool sharedStringTableChanged = false;
            bool sharedStringItemsAdded = false;

            foreach (ExcelSheet sheet in GetSheetsForLockedOperation()) {
                bool worksheetChanged = false;
                // Returns false when the cell must become an inline string; repairs a short table otherwise.
                bool KeepSharedString(string rawValue) {
                    if (!TryParseSharedStringIndex(rawValue, out int sharedStringIndex)) {
                        return false;
                    }

                    if (sharedStringIndex >= itemCount) {
                        long repairGap = (long)sharedStringIndex - itemCount + 1L;
                        if (sharedStringTablePart.IsNone || repairGap > remainingSharedStringRepairItems) {
                            return false;
                        }

                        if (sharedStringTable.IsNone) sharedStringTable = InitializeSharedStringRoot(sharedStringTablePart);
                        remainingSharedStringRepairItems -= (int)repairGap;
                        while (itemCount <= sharedStringIndex) {
                            OfficeXmlNode item = sharedStringTable.Append(sharedStringTable.CreateElement(ns, "si"));
                            item.Append(item.CreateElement(ns, "t")).SetInnerText(string.Empty);
                            itemCount++;
                        }
                        sharedStringItemsAdded = true;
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

                    // Stored formulas carry no shared string, and their style was checked with the compact cells.
                    if (row.MarkupCellsBesideStoredFormulas.Count == 0) continue;
                    foreach (ExcelGridCell cell in row.MarkupCellsBesideStoredFormulas.ToList()) {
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

            if (sharedStringTablePart.IsNone) {
                return;
            }

            if (sharedStringTable.IsNone) sharedStringTable = InitializeSharedStringRoot(sharedStringTablePart);

            uint expectedCount = (uint)Math.Max(sharedStringCellCount, itemCount);
            uint expectedUniqueCount = (uint)itemCount;
            if (sharedStringTable.UInt32Attribute("count") != expectedCount) {
                sharedStringTable.SetUInt32Attribute("count", expectedCount);
                sharedStringTableChanged = true;
            }
            if (sharedStringTable.UInt32Attribute("uniqueCount") != expectedUniqueCount) {
                sharedStringTable.SetUInt32Attribute("uniqueCount", expectedUniqueCount);
                sharedStringTableChanged = true;
            }

            if (sharedStringTableChanged) {
                // The save writes a changed table once, after every step that can change it.
                if (_sharedStringPart.IsNone) _sharedStringPart = sharedStringTablePart;
                _sharedStringTableDirty = true;
                if (sharedStringItemsAdded) {
                    _sharedStringCache.Clear();
                    _sharedStringTableCount = -1;
                }
            }
        }

        private static OfficeXmlNode InitializeSharedStringRoot(ExcelPartRef part) =>
            part.SetRootMarkup(System.Text.Encoding.UTF8.GetBytes(
                "<sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"/>"));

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
