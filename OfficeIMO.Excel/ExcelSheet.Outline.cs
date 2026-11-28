using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using DocumentFormat.OpenXml.Spreadsheet;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Groups a contiguous range of worksheet rows by applying an Excel outline level.
        /// </summary>
        /// <param name="startRow">First 1-based row in the group.</param>
        /// <param name="endRow">Last 1-based row in the group.</param>
        /// <param name="outlineLevel">Excel outline level from 1 through 7.</param>
        /// <param name="collapsed">Whether to hide the grouped rows and mark the summary row as collapsed.</param>
        /// <param name="hidden">Whether to hide the grouped rows without marking the group as collapsed.</param>
        public void GroupRows(int startRow, int endRow, byte outlineLevel = 1, bool collapsed = false, bool hidden = false) {
            ValidateOutlineRange(startRow, endRow, nameof(startRow), nameof(endRow), ExcelA1.MaxRows, "row");
            ValidateOutlineLevel(outlineLevel);
            if (endRow >= ExcelA1.MaxRows && collapsed) {
                throw new ArgumentOutOfRangeException(nameof(endRow), "Collapsed row groups require a following summary row.");
            }

            _excelDocument.MaterializeDeferredDataSetImport();
            WriteLock(() => {
                SheetData sheetData = GetOrCreateSheetData();
                for (int rowIndex = startRow; rowIndex <= endRow; rowIndex++) {
                    Row row = GetOrCreateRowElement(sheetData, rowIndex);
                    row.OutlineLevel = outlineLevel;
                    row.Hidden = collapsed || hidden ? true : null;
                    row.Collapsed = null;
                }

                if (collapsed) {
                    Row summaryRow = GetOrCreateRowElement(sheetData, endRow + 1);
                    summaryRow.Collapsed = true;
                }

                WorksheetRoot.Save();
            });
        }

        /// <summary>
        /// Clears Excel outline grouping metadata from a contiguous range of worksheet rows.
        /// </summary>
        /// <param name="startRow">First 1-based row to clear.</param>
        /// <param name="endRow">Last 1-based row to clear.</param>
        /// <param name="unhide">Whether hidden rows in the cleared range should be shown.</param>
        public void ClearRowGroup(int startRow, int endRow, bool unhide = true) {
            ValidateOutlineRange(startRow, endRow, nameof(startRow), nameof(endRow), ExcelA1.MaxRows, "row");

            _excelDocument.MaterializeDeferredDataSetImport();
            WriteLock(() => {
                SheetData? sheetData = WorksheetRoot.GetFirstChild<SheetData>();
                if (sheetData == null) {
                    return;
                }

                for (int rowIndex = startRow; rowIndex <= endRow; rowIndex++) {
                    Row? row = sheetData.Elements<Row>()
                        .FirstOrDefault(candidate => candidate.RowIndex?.Value == (uint)rowIndex);
                    if (row == null) {
                        continue;
                    }

                    row.OutlineLevel = null;
                    row.Collapsed = null;
                    if (unhide) {
                        row.Hidden = null;
                    }

                    RemoveRowWhenEmpty(row);
                }

                Row? nextRow = sheetData.Elements<Row>()
                    .FirstOrDefault(candidate => candidate.RowIndex?.Value == (uint)(endRow + 1));
                if (nextRow != null && nextRow.Collapsed?.Value == true) {
                    nextRow.Collapsed = null;
                    RemoveRowWhenEmpty(nextRow);
                }

                WorksheetRoot.Save();
            });
        }

        /// <summary>
        /// Groups a contiguous range of worksheet columns by applying an Excel outline level.
        /// </summary>
        /// <param name="startColumn">First 1-based column in the group.</param>
        /// <param name="endColumn">Last 1-based column in the group.</param>
        /// <param name="outlineLevel">Excel outline level from 1 through 7.</param>
        /// <param name="collapsed">Whether to hide the grouped columns and mark the summary column as collapsed.</param>
        /// <param name="hidden">Whether to hide the grouped columns without marking the group as collapsed.</param>
        public void GroupColumns(int startColumn, int endColumn, byte outlineLevel = 1, bool collapsed = false, bool hidden = false) {
            ValidateOutlineRange(startColumn, endColumn, nameof(startColumn), nameof(endColumn), ExcelA1.MaxColumns, "column");
            ValidateOutlineLevel(outlineLevel);
            if (endColumn >= ExcelA1.MaxColumns && collapsed) {
                throw new ArgumentOutOfRangeException(nameof(endColumn), "Collapsed column groups require a following summary column.");
            }

            _excelDocument.MaterializeDeferredDataSetImport();
            WriteLock(() => {
                OfficeXmlNode columns = GetWorksheetColumns(insertAtStart: false);
                for (int columnIndex = startColumn; columnIndex <= endColumn; columnIndex++) {
                    OfficeXmlNode column = GetOrCreateSingleColumn(columns, columnIndex);
                    column.SetUInt32Attribute("outlineLevel", outlineLevel);
                    column.SetBooleanAttribute("hidden", collapsed || hidden ? true : (bool?)null);
                    column.SetBooleanAttribute("collapsed", null);
                }

                if (collapsed) {
                    OfficeXmlNode summaryColumn = GetOrCreateSingleColumn(columns, endColumn + 1);
                    summaryColumn.SetBooleanAttribute("collapsed", true);
                }

                ReorderColumns(columns);
                WorksheetRoot.Save();
            });
        }

        /// <summary>
        /// Clears Excel outline grouping metadata from a contiguous range of worksheet columns.
        /// </summary>
        /// <param name="startColumn">First 1-based column to clear.</param>
        /// <param name="endColumn">Last 1-based column to clear.</param>
        /// <param name="unhide">Whether hidden columns in the cleared range should be shown.</param>
        public void ClearColumnGroup(int startColumn, int endColumn, bool unhide = true) {
            ValidateOutlineRange(startColumn, endColumn, nameof(startColumn), nameof(endColumn), ExcelA1.MaxColumns, "column");

            _excelDocument.MaterializeDeferredDataSetImport();
            WriteLock(() => {
                OfficeXmlNode columns = WorksheetGridRoot.Child(OfficeXmlNamespaces.SpreadsheetML, "cols");
                if (columns.IsNone) return;

                for (int columnIndex = startColumn; columnIndex <= endColumn; columnIndex++) {
                    OfficeXmlNode column = FindColumn(columns, (uint)columnIndex);
                    if (column.IsNone) continue;

                    column = SplitColumn(columns, column, (uint)columnIndex);
                    column.SetUInt32Attribute("outlineLevel", null);
                    column.SetBooleanAttribute("collapsed", null);
                    if (unhide) {
                        column.SetBooleanAttribute("hidden", null);
                    }

                    RemoveColumnWhenEmpty(column);
                }

                OfficeXmlNode nextColumn = FindColumn(columns, (uint)(endColumn + 1));
                if (ReadLayoutBoolean(nextColumn, "collapsed")) {
                    nextColumn = SplitColumn(columns, nextColumn, (uint)(endColumn + 1));
                    nextColumn.SetBooleanAttribute("collapsed", null);
                    RemoveColumnWhenEmpty(nextColumn);
                }

                FinishColumnWidths(columns);

                WorksheetRoot.Save();
            });
        }

        /// <summary>
        /// Configures the worksheet outline summary positions shown by Excel.
        /// </summary>
        /// <param name="summaryBelow">Whether row summaries should appear below grouped rows.</param>
        /// <param name="summaryRight">Whether column summaries should appear to the right of grouped columns.</param>
        public void SetOutlineSummary(bool? summaryBelow = null, bool? summaryRight = null) {
            _excelDocument.MaterializeDeferredDataSetImport();
            WriteLock(() => {
                SheetProperties sheetProperties = WorksheetRoot.GetFirstChild<SheetProperties>() ?? new SheetProperties();
                if (sheetProperties.Parent == null) {
                    WorksheetRoot.InsertAt(sheetProperties, 0);
                }

                OutlineProperties outlineProperties = sheetProperties.GetFirstChild<OutlineProperties>() ?? new OutlineProperties();
                if (outlineProperties.Parent == null) {
                    sheetProperties.Append(outlineProperties);
                }

                if (summaryBelow.HasValue) {
                    outlineProperties.SummaryBelow = summaryBelow.Value;
                }

                if (summaryRight.HasValue) {
                    outlineProperties.SummaryRight = summaryRight.Value;
                }

                WorksheetRoot.Save();
            });
        }

        private OfficeXmlNode GetOrCreateSingleColumn(OfficeXmlNode columns, int columnIndex) {
            uint index = (uint)columnIndex;
            OfficeXmlNode column = FindColumn(columns, index);
            return column.Exists ? SplitColumn(columns, column, index)
                : AppendColumn(columns, CreateDefaultWidthColumn(columns, index));
        }

        private static void ValidateOutlineRange(int start, int end, string startParameter, string endParameter, int max, string unitName) {
            if (start <= 0) {
                throw new ArgumentOutOfRangeException(startParameter, "Outline range start must be 1 or greater.");
            }

            if (end < start) {
                throw new ArgumentException("Outline range end must be greater than or equal to the start.", endParameter);
            }

            if (start > max || end > max) {
                throw new ArgumentOutOfRangeException(endParameter, $"Outline {unitName} range must not exceed the Excel {unitName} limit.");
            }
        }

        private static void ValidateOutlineLevel(byte outlineLevel) {
            if (outlineLevel < 1 || outlineLevel > 7) {
                throw new ArgumentOutOfRangeException(nameof(outlineLevel), "Excel outline level must be between 1 and 7.");
            }
        }

        private static void RemoveRowWhenEmpty(Row row) {
            if (!row.Elements<Cell>().Any()
                && row.Height == null
                && row.CustomHeight == null
                && row.Hidden == null
                && row.OutlineLevel == null
                && row.Collapsed == null) {
                row.Remove();
            }
        }

        private void RemoveColumnWhenEmpty(OfficeXmlNode column) {
            if (HasOnlyDefaultWidth(column)
                && column.Attribute("phonetic") == null
                && column.Attribute("hidden") == null
                && column.Attribute("outlineLevel") == null
                && column.Attribute("collapsed") == null
                && column.Attribute("style") == null) {
                column.Remove();
            }
        }
    }
}
