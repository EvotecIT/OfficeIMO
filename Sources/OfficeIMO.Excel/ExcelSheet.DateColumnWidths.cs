using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// The width a column of dates needs so that Excel shows the dates instead of ########, or zero when the
        /// column has no dates or they fit the default width. It depends on the number format, never on the rows.
        /// </summary>
        /// <param name="columnType">The type of the column's values.</param>
        /// <param name="numberFormat">The number format of the column, or null for the format that dates get by default.</param>
        /// <param name="cellValueFormats">Whether dates get the short date of single cells instead of the date and time of imported data.</param>
        /// <param name="defaultWidth">The width of the columns that have none of their own.</param>
        internal static double GetDateColumnWidth(Type columnType, string? numberFormat, bool cellValueFormats, double defaultWidth) {
            int length;
            if (string.IsNullOrWhiteSpace(numberFormat)) {
                if (!IsDateColumnType(columnType)) return 0D;
                length = cellValueFormats ? 10 : DataTableDateTimeNumberFormat.Length;
            } else {
                if (columnType == typeof(string) || !ExcelNumberFormatDisplay.IsDateNumberFormat(0U, numberFormat)
                    || !ExcelNumberFormatDisplay.TryGetDateSample(0U, numberFormat, out string sample)) return 0D;
                length = sample.Length;
            }

            // The padding matches the widths that AutoFit estimates for imported data.
            double width = Math.Min(length + 2D, MaxExcelColumnWidth);
            return width > defaultWidth ? width : 0D;
        }

        /// <summary>The widths for streamed columns of these types, zero for columns that need none, or null when none does.</summary>
        internal static double[]? CreateDateColumnWidths(IReadOnlyList<Type>? columnTypes, bool cellValueFormats) {
            double[]? widths = null;
            for (int i = 0; i < (columnTypes?.Count ?? 0); i++) {
                double width = GetDateColumnWidth(columnTypes![i], null, cellValueFormats, 8.43D);
                if (width > 0D) (widths ??= new double[columnTypes.Count])[i] = width;
            }
            return widths;
        }

        private static bool IsDateColumnType(Type type) {
            type = Nullable.GetUnderlyingType(type) ?? type;
            return type == typeof(DateTime) || type == typeof(DateTimeOffset)
#if NET6_0_OR_GREATER
                || type == typeof(DateOnly)
#endif
                ;
        }

        /// <summary>Widens the inserted date columns that have no width of their own.</summary>
        private void WidenDateColumns(int startColumn, int count, Func<int, Type?> columnType, bool cellValueFormats = false) {
            // The model that is written to the sheet knows its formats and widens its own columns.
            if (_excelDocument.IsMaterializingDeferredDataSetImport) return;

            double[]? widths = null;
            for (int i = 0; i < count; i++) {
                if (columnType(i) is not { } type || !IsDateColumnType(type)) continue;
                (widths ??= new double[count])[i] = GetDateColumnWidth(type, null, cellValueFormats, defaultWidth: 0D);
            }
            if (widths != null) ApplyDateColumnWidths(startColumn, widths);
        }

        /// <summary>Applies date widths to the columns that have none. A width of the caller, the file or AutoFit stays.</summary>
        internal void ApplyDateColumnWidths(int startColumn, double[] widths) {
            if (!widths.Any(static width => width > 0D)) return;
            // Typed cells stay in their buffer, and widths need no check of the workbook before saving.
            WriteLockWorksheetPreparationOnly(() => {
                OfficeXmlNode columns = GetWorksheetColumns(insertAtStart: false);
                double defaultWidth = GetDefaultStoredColumnWidth();
                for (int i = 0; i < widths.Length; i++) {
                    if (widths[i] <= 0D) continue;
                    uint index = (uint)(startColumn + i);
                    OfficeXmlNode column = FindColumn(columns, index);
                    // A column widened for other dates has its own width; any other one follows the default width.
                    bool needsWidth = column.Exists && IsDateWidthColumn(column)
                        ? ReadLayoutDouble(column, "width") < widths[i]
                        : widths[i] > defaultWidth && (column.IsNone || HasOnlyDefaultWidth(column) && !ReadLayoutBoolean(column, "hidden"));
                    if (!needsWidth) continue;

                    // Without bestFit, a later AutoFit still measures the column.
                    SetColumnWidthCore(columns, (int)index, widths[i], bestFit: false);
                    _excelDocument.AssignDefaultColumnWidth(FindColumn(columns, index), widths[i]);
                }
                FinishColumnWidths(columns);
            });
        }

        /// <summary>Whether this library widened the column for its dates, so that the width isn't a choice of the caller.</summary>
        private bool IsDateWidthColumn(OfficeXmlNode column) =>
            _excelDocument.TryGetDefaultColumnWidth(column, out ExcelDocument.AssignedColumnWidth? assigned)
            && ReadLayoutBoolean(column, "customWidth") && column.Attribute("bestFit") == null
            && ReadLayoutDouble(column, "width") == assigned!.Width;

        /// <summary>Whether the column definitions hold nothing but widths for dates, which a direct save writes itself.</summary>
        internal bool HasOnlyDateWidths(OfficeXmlNode columns) {
            foreach (OfficeXmlNode column in columns.Children()) {
                if (!column.Is(OfficeXmlNamespaces.SpreadsheetML, "col") || !IsDateWidthColumn(column)
                    || column.HasAttribute("style") || column.HasAttribute("hidden") || column.HasAttribute("outlineLevel")) return false;
            }
            return true;
        }
    }

    public partial class ExcelDocument {
        private sealed partial class DirectDataSetSheetModel {
            /// <summary>The widths for the date columns that <see cref="ColumnWidths"/> leaves open, or null.</summary>
            internal double[]? CreateDateColumnWidths() {
                if (StreamingLayout != null) return StreamingLayout.DateColumnWidths;
                if (Table.CellValueBuffer != null || !string.IsNullOrEmpty(Metadata?.Structure?.ColumnsXml)) return null;

                double[]? widths = null;
                double defaultWidth = ReadDefaultColumnWidth(Metadata?.SheetFormatPropertiesXml);
                for (int i = 0; i < Table.ColumnCount; i++) {
                    if (ColumnWidths != null && i < ColumnWidths.Length && ColumnWidths[i] > 0D) continue;
                    string? format = ColumnNumberFormats != null && i < ColumnNumberFormats.Count ? ColumnNumberFormats[i] : null;
                    double width = ExcelSheet.GetDateColumnWidth(Table.GetColumnType(i), format, UseCellValueNumberFormats, defaultWidth);
                    if (width > 0D) (widths ??= new double[Table.ColumnCount])[i] = width;
                }
                return widths;
            }

            private static double ReadDefaultColumnWidth(string? sheetFormatXml) =>
                sheetFormatXml != null && System.Xml.Linq.XElement.Parse(sheetFormatXml).Attribute("defaultColWidth") is { } width
                    ? System.Xml.XmlConvert.ToDouble(width.Value) : 8.43D;
        }
    }
}
