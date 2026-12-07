using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Sets row outline metadata used by Excel grouping.
        /// </summary>
        /// <param name="rowIndex">One-based row index.</param>
        /// <param name="outlineLevel">Outline level from 0 through 7.</param>
        /// <param name="collapsed">Whether the row is shown as collapsed.</param>
        /// <param name="save">Whether to save the worksheet XML immediately.</param>
        [PowerForge.Fluent.FluentMutator]
        internal void SetRowOutline(int rowIndex, byte outlineLevel, bool collapsed = false, bool save = true) {
            if (rowIndex <= 0) {
                throw new ArgumentOutOfRangeException(nameof(rowIndex), "Row index must be greater than 0.");
            }

            ValidateDirectOutlineLevel(outlineLevel);
            _excelDocument.MaterializeDeferredDataSetImport();
            WriteLock(() => {
                OfficeXmlNode row = GetOrCreateRowElement(GetOrCreateSheetData(), rowIndex).Markup;
                row.SetUInt32Attribute("outlineLevel", outlineLevel);
                row.SetBooleanAttribute("collapsed", collapsed ? true : (bool?)null);
                if (save) {
                    ExcelPartRef.WorksheetForMetadata(this).SaveRoot();
                }
            });
        }

        /// <summary>
        /// Sets column outline metadata used by Excel grouping.
        /// </summary>
        /// <param name="columnIndex">One-based column index.</param>
        /// <param name="outlineLevel">Outline level from 0 through 7.</param>
        /// <param name="collapsed">Whether the column is shown as collapsed.</param>
        /// <param name="save">Whether to save the worksheet XML immediately.</param>
        [PowerForge.Fluent.FluentMutator]
        internal void SetColumnOutline(int columnIndex, byte outlineLevel, bool collapsed = false, bool save = true) {
            if (columnIndex <= 0) {
                throw new ArgumentOutOfRangeException(nameof(columnIndex), "Column index must be greater than 0.");
            }

            ValidateDirectOutlineLevel(outlineLevel);
            _excelDocument.MaterializeDeferredDataSetImport();
            WriteLock(() => {
                OfficeXmlNode columns = GetWorksheetColumns();
                OfficeXmlNode column = GetOrCreateSingleColumn(columns, columnIndex);
                column.SetUInt32Attribute("outlineLevel", outlineLevel);
                column.SetBooleanAttribute("collapsed", collapsed ? true : (bool?)null);
                ReorderColumns(columns);
                if (save) {
                    ExcelPartRef.WorksheetForMetadata(this).SaveRoot();
                }
            });
        }

        private static void ValidateDirectOutlineLevel(byte outlineLevel) {
            if (outlineLevel > 7) {
                throw new ArgumentOutOfRangeException(nameof(outlineLevel), "Outline level must be from 0 through 7.");
            }
        }
    }
}
