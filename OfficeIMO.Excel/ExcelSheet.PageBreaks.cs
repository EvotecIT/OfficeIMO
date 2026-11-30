using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>Adds a manual worksheet row page break after the specified one-based row.</summary>
        public ExcelPageBreak AddManualRowPageBreak(int row, bool save = true) {
            ValidatePageBreakIndex(row, ExcelA1.MaxRows, nameof(row));
            return AddManualPageBreak((uint)row, isRowBreak: true, save);
        }

        /// <summary>Adds a manual worksheet column page break after the specified one-based column.</summary>
        public ExcelPageBreak AddManualColumnPageBreak(int column, bool save = true) {
            ValidatePageBreakIndex(column, ExcelA1.MaxColumns, nameof(column));
            return AddManualPageBreak((uint)column, isRowBreak: false, save);
        }

        /// <summary>Gets one-based worksheet rows that have a manual page break after them.</summary>
        public IReadOnlyList<int> GetManualRowPageBreaks() =>
            ReadWorksheetObject(worksheet => GetManualPageBreaks(worksheet, isRowBreak: true));

        /// <summary>Gets one-based worksheet columns that have a manual page break after them.</summary>
        public IReadOnlyList<int> GetManualColumnPageBreaks() =>
            ReadWorksheetObject(worksheet => GetManualPageBreaks(worksheet, isRowBreak: false));

        /// <summary>Removes a manual worksheet row page break.</summary>
        public bool RemoveManualRowPageBreak(int row, bool save = true) {
            ValidatePageBreakIndex(row, ExcelA1.MaxRows, nameof(row));
            return RemoveManualPageBreak((uint)row, isRowBreak: true, save);
        }

        /// <summary>Removes a manual worksheet column page break.</summary>
        public bool RemoveManualColumnPageBreak(int column, bool save = true) {
            ValidatePageBreakIndex(column, ExcelA1.MaxColumns, nameof(column));
            return RemoveManualPageBreak((uint)column, isRowBreak: false, save);
        }

        /// <summary>Clears all manual worksheet row page breaks.</summary>
        public bool ClearManualRowPageBreaks(bool save = true) =>
            ClearManualPageBreaks(rows: true, columns: false, save);

        /// <summary>Clears all manual worksheet column page breaks.</summary>
        public bool ClearManualColumnPageBreaks(bool save = true) =>
            ClearManualPageBreaks(rows: false, columns: true, save);

        /// <summary>Clears all manual worksheet row and column page breaks.</summary>
        public bool ClearManualPageBreaks(bool save = true) =>
            ClearManualPageBreaks(rows: true, columns: true, save);

        private ExcelPageBreak AddManualPageBreak(uint index, bool isRowBreak, bool save) {
            ExcelPageBreak? result = null;
            WriteLock(() => {
                // Structural edits move this node in place. Bind the worksheet before giving out its identity.
                OfficeXmlNode worksheet = WorksheetGridRoot;
                OfficeXmlNode breaks = GetOrCreatePageBreaks(worksheet, isRowBreak);
                OfficeXmlNode element = FindPageBreak(breaks, index, manualOnly: false);
                if (element.IsNone) {
                    element = breaks.Append(breaks.CreateElement(WorksheetMarkup, "brk"));
                    element.SetUInt32Attribute("id", index);
                }
                element.SetUInt32Attribute("min", 0U);
                element.SetUInt32Attribute("max", (uint)(isRowBreak ? ExcelA1.MaxColumns - 1 : ExcelA1.MaxRows - 1));
                element.SetBooleanAttribute("man", true);
                UpdatePageBreakCounts(breaks);
                if (save) ExcelPartRef.WorksheetForMetadata(this).SaveRoot();
                result = new ExcelPageBreak(this, element, isRowBreak);
            });
            return result!;
        }

        internal void EnsurePageBreakAttached(OfficeXmlNode element, bool isRowBreak) {
            OfficeXmlNode collection = element.Parent;
            if (!collection.Is(WorksheetMarkup, PageBreakCollectionName(isRowBreak))
                || !ExcelPartRef.IsSheetAttached(this)
                || collection.Parent != WorksheetGridRoot) {
                throw new InvalidOperationException("The page break has been removed or replaced.");
            }
        }

        internal void RemovePageBreak(OfficeXmlNode element, bool isRowBreak, bool save) {
            WriteLock(() => {
                EnsurePageBreakAttached(element, isRowBreak);
                if (element.BooleanAttribute("man") == true) {
                    OfficeXmlNode breaks = element.Parent;
                    element.Remove();
                    UpdatePageBreakCounts(breaks);
                }
                if (save) ExcelPartRef.WorksheetForMetadata(this).SaveRoot();
            });
        }

        private bool RemoveManualPageBreak(uint index, bool isRowBreak, bool save) {
            bool changed = false;
            EditPageBreaks(worksheet => {
                OfficeXmlNode breaks = worksheet.Child(WorksheetMarkup, PageBreakCollectionName(isRowBreak));
                OfficeXmlNode element = FindPageBreak(breaks, index, manualOnly: true);
                if (element.IsNone) return false;
                element.Remove();
                UpdatePageBreakCounts(breaks);
                changed = true;
                return true;
            }, save);
            return changed;
        }

        private bool ClearManualPageBreaks(bool rows, bool columns, bool save) {
            bool changed = false;
            EditPageBreaks(worksheet => {
                if (rows) changed = ClearManualPageBreaks(worksheet.Child(WorksheetMarkup, "rowBreaks"));
                if (columns) changed |= ClearManualPageBreaks(worksheet.Child(WorksheetMarkup, "colBreaks"));
                return changed;
            }, save);
            return changed;
        }

        private void EditPageBreaks(Func<OfficeXmlNode, bool> edit, bool save) {
            if (_excelDocument.IsSdkDeferred && _excelDocument.FileOpenAccess == FileAccess.Read) {
                // A read-only file can still answer a no-op removal or hold edits made with save: false.
                WriteLock(() => {
                    if (edit(WorksheetGridRoot) && save) ExcelPartRef.WorksheetForMetadata(this).SaveRoot();
                });
                return;
            }

            EditWorksheetObject(edit, save);
        }

        private static bool ClearManualPageBreaks(OfficeXmlNode breaks) {
            bool changed = false;
            foreach (OfficeXmlNode element in breaks.Children(WorksheetMarkup, "brk").ToList()) {
                if (element.BooleanAttribute("man") != true) continue;
                element.Remove();
                changed = true;
            }
            if (changed) UpdatePageBreakCounts(breaks);
            return changed;
        }

        private static OfficeXmlNode FindPageBreak(OfficeXmlNode breaks, uint index, bool manualOnly) {
            foreach (OfficeXmlNode element in breaks.Children(WorksheetMarkup, "brk")) {
                if (element.UInt32Attribute("id") == index && (!manualOnly || element.BooleanAttribute("man") == true))
                    return element;
            }
            return default;
        }

        private static IReadOnlyList<int> GetManualPageBreaks(OfficeXmlNode worksheet, bool isRowBreak) {
            int maximum = isRowBreak ? ExcelA1.MaxRows : ExcelA1.MaxColumns;
            var indexes = new SortedSet<int>();
            foreach (OfficeXmlNode element in worksheet.Child(WorksheetMarkup, PageBreakCollectionName(isRowBreak))
                .Children(WorksheetMarkup, "brk")) {
                if (element.BooleanAttribute("man") == true && element.UInt32Attribute("id") is uint index
                    && index > 0U && index <= maximum) {
                    indexes.Add((int)index);
                }
            }
            return indexes.ToArray();
        }

        private static OfficeXmlNode GetOrCreatePageBreaks(OfficeXmlNode worksheet, bool isRowBreak) {
            string name = PageBreakCollectionName(isRowBreak);
            OfficeXmlNode breaks = worksheet.Child(WorksheetMarkup, name);
            if (breaks.Exists) return breaks;
            OfficeXmlNode element = worksheet.CreateElement(WorksheetMarkup, name);
            if (isRowBreak && worksheet.Child(WorksheetMarkup, "colBreaks") is { Exists: true } columns)
                return worksheet.InsertBefore(element, columns);
            OfficeXmlNode previous = worksheet.Child(WorksheetMarkup, "rowBreaks");
            if (previous.IsNone) previous = worksheet.Child(WorksheetMarkup, "headerFooter");
            if (previous.IsNone) previous = worksheet.Child(WorksheetMarkup, "pageSetup");
            if (previous.IsNone) previous = worksheet.Child(WorksheetMarkup, "pageMargins");
            if (previous.IsNone) previous = worksheet.Child(WorksheetMarkup, "printOptions");
            return worksheet.InsertBefore(element, previous.NextSibling);
        }

        private static void UpdatePageBreakCounts(OfficeXmlNode breaks) {
            uint count = 0;
            uint manualCount = 0;
            foreach (OfficeXmlNode element in breaks.Children(WorksheetMarkup, "brk")) {
                count++;
                if (element.BooleanAttribute("man") == true) manualCount++;
            }
            if (count == 0) {
                breaks.Remove();
                return;
            }
            breaks.SetUInt32Attribute("count", count);
            breaks.SetUInt32Attribute("manualBreakCount", manualCount);
        }

        private static string PageBreakCollectionName(bool isRowBreak) => isRowBreak ? "rowBreaks" : "colBreaks";

        private static void ValidatePageBreakIndex(int index, int maximum, string parameterName) {
            if (index <= 0 || index > maximum) {
                string kind = maximum == ExcelA1.MaxRows ? "Row" : "Column";
                throw new ArgumentOutOfRangeException(parameterName, $"{kind} page break must be between 1 and the Excel {kind.ToLowerInvariant()} limit.");
            }
        }
    }
}
