using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Excel.OpenXml;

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
                var sheetData = GetOrCreateSheetData();
                for (int rowIndex = startRow; rowIndex <= endRow; rowIndex++) {
                    OfficeXmlNode row = OfficeXmlNode.FromSdk(GetOrCreateRowElement(sheetData, rowIndex));
                    row.SetUInt32Attribute("outlineLevel", outlineLevel);
                    row.SetBooleanAttribute("hidden", collapsed || hidden ? true : (bool?)null);
                    row.SetBooleanAttribute("collapsed", null);
                }
                if (collapsed) {
                    OfficeXmlNode summary = OfficeXmlNode.FromSdk(GetOrCreateRowElement(sheetData, endRow + 1));
                    summary.SetBooleanAttribute("collapsed", true);
                }
                ExcelPartRef.WorksheetForMetadata(this).SaveRoot();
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
                const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
                OfficeXmlNode sheetData = WorksheetGridRoot.Child(spreadsheet, "sheetData");
                if (sheetData.IsNone) return;

                int rowCount = endRow - startRow + 1;
                var cleared = new HashSet<uint>();
                OfficeXmlNode summary = default;
                OfficeXmlNode row = sheetData.Child(spreadsheet, "row");
                while (row.Exists) {
                    OfficeXmlNode next = row.NextSiblingNamed(spreadsheet, "row");
                    if (ReadLayoutUInt32(row, "r") is uint index) {
                        if (index >= (uint)startRow && index <= (uint)endRow && cleared.Add(index)) {
                            row.SetAttribute("outlineLevel", null);
                            row.SetAttribute("collapsed", null);
                            if (unhide) row.SetAttribute("hidden", null);
                            RemoveRowWhenEmpty(row);
                        } else if (index == (uint)endRow + 1U && summary.IsNone) {
                            summary = row;
                        }
                    }
                    if (cleared.Count == rowCount && summary.Exists) break;
                    row = next;
                }
                if (ReadLayoutBoolean(summary, "collapsed")) {
                    summary.SetAttribute("collapsed", null);
                    RemoveRowWhenEmpty(summary);
                }

                ExcelPartRef.WorksheetForMetadata(this).SaveRoot();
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
                ExcelPartRef.WorksheetForMetadata(this).SaveRoot();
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

                ExcelPartRef.WorksheetForMetadata(this).SaveRoot();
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
                const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
                OfficeXmlNode worksheet = WorksheetGridRoot;
                OfficeXmlNode sheetProperties = worksheet.Child(spreadsheet, "sheetPr");
                if (sheetProperties.IsNone) {
                    sheetProperties = worksheet.InsertBefore(worksheet.CreateElement(spreadsheet, "sheetPr"), worksheet.FirstChild);
                }
                OfficeXmlNode outlineProperties = sheetProperties.Child(spreadsheet, "outlinePr");
                if (outlineProperties.IsNone) {
                    OfficeXmlNode end = sheetProperties.LastChild;
                    outlineProperties = sheetProperties.InsertBefore(sheetProperties.CreateElement(spreadsheet, "outlinePr"),
                        end.Is(spreadsheet, "extLst") ? end : default);
                }

                if (summaryBelow.HasValue) outlineProperties.SetBooleanAttribute("summaryBelow", summaryBelow);
                if (summaryRight.HasValue) outlineProperties.SetBooleanAttribute("summaryRight", summaryRight);
                ExcelPartRef.WorksheetForMetadata(this).SaveRoot();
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

        private static void RemoveRowWhenEmpty(OfficeXmlNode row) {
            if (row.Child(OfficeXmlNamespaces.SpreadsheetML, "c").IsNone
                && row.Attribute("ht") == null
                && row.Attribute("customHeight") == null
                && row.Attribute("hidden") == null
                && row.Attribute("outlineLevel") == null
                && row.Attribute("collapsed") == null) {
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
