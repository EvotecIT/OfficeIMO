namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private static partial class DirectDataSetWorkbookWriter {
            private static void WriteDeclaredRows(TextWriter writer, DirectDataSetSheetModel sheet, int startRow,
                string[] references, DirectColumnWritePlan columns, ExcelTabularStylePlan styles,
                Func<DateTimeOffset, DateTime> offsetStrategy, ExcelDateSystem dateSystem,
                DirectSharedStringTable? sharedStrings, CancellationToken ct) {
                var rowWriter = ExcelTabularRowWriter.Create(writer, startRow, sheet.IncludeCellReferences,
                    references, columns.StyleAttributes, columns.ValueStyleColumns, sheet.UseCellValueNumberFormats,
                    offsetStrategy, dateSystem, sharedStrings, styles);
                if (sheet.Table.TryGetObjectRows(out IDirectObjectRows rows)) {
                    rows.WriteRows(rowWriter, ct);
                    return;
                }
                for (int row = 0; row < sheet.Table.RowCount; row++) {
                    ct.ThrowIfCancellationRequested();
                    rowWriter.BeginRow();
                    for (int column = 0; column < sheet.Table.ColumnCount; column++) {
                        WriteDeclaredValue(rowWriter, sheet.Table.GetValue(row, column));
                    }
                    rowWriter.EndRow();
                }
            }

            private static void WriteDeclaredValueRow(ExcelTabularRowWriter writer, object?[] values) {
                writer.BeginRow();
                foreach (object? value in values) WriteDeclaredValue(writer, value);
                writer.EndRow();
            }

            private static void WriteDeclaredValue(ExcelTabularRowWriter writer, object? value) {
                if (value == null || value == DBNull.Value) writer.WriteBlank();
                else writer.Write(value);
            }

            private static void WriteDeclaredColumns(TextWriter writer, DirectDataSetSheetModel sheet, double[]? widths, ExcelTabularStylePlan? styles, int firstColumn = 1) {
                double[]? dateWidths = sheet.CreateDateColumnWidths();
                bool opened = false;
                int count = Math.Max(Math.Max(widths?.Length ?? 0, dateWidths?.Length ?? 0), styles?.Columns.Length ?? 0);
                for (int i = 0; i < count; i++) {
                    double width = widths != null && i < widths.Length ? NormalizeColumnWidth(widths[i]) : 0D;
                    var style = styles != null && i < styles.Columns.Length ? styles.Columns[i] : null;
                    double dateWidth = width > 0D ? 0D : style?.DateWidth ?? (dateWidths != null && i < dateWidths.Length ? dateWidths[i] : 0D);
                    if (width <= 0 && dateWidth <= 0D && style == null) continue;
                    if (!opened) { writer.Write("<cols>"); opened = true; }
                    writer.Write("<col min=\""); WriteInvariant(writer, i + firstColumn);
                    writer.Write("\" max=\""); WriteInvariant(writer, i + firstColumn); writer.Write('"');
                    if (width > 0) {
                        writer.Write(" width=\""); WriteColumnWidth(writer, width);
                        writer.Write("\" bestFit=\"1\" customWidth=\"1\"");
                    } else if (dateWidth > 0D) {
                        writer.Write(" width=\""); WriteColumnWidth(writer, dateWidth);
                        writer.Write("\" customWidth=\"1\"");
                    } else {
                        // Excel loads a styled col with no width as zero-width. Use the same
                        // Calibri-11 fallback as worksheet geometry when no sizing was requested.
                        writer.Write(" width=\"8.43\"");
                    }
                    if (style != null) { writer.Write(" style"); writer.Write(style.Attribute.Substring(2)); }
                    writer.Write("/>");
                }
                if (opened) writer.Write("</cols>");
            }
        }
    }
}
