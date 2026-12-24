using System.Globalization;
using System.Diagnostics.CodeAnalysis;
using System.Reflection;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Includes or removes an optional worksheet row block. When included, markers in the block are bound with the supplied values.
        /// When removed, following worksheet rows are shifted up.
        /// </summary>
        /// <param name="firstRow">1-based first row in the optional block.</param>
        /// <param name="rowCount">Number of rows in the optional block.</param>
        /// <param name="include">True to keep and bind the block; false to remove it.</param>
        /// <param name="values">Values used when the block is included.</param>
        /// <param name="options">Optional template binding options.</param>
        public int ApplyTemplateOptionalRows(int firstRow, int rowCount, bool include, IDictionary<string, object?> values, ExcelTemplateOptions? options = null) {
            ArgumentNullException.ThrowIfNull(values);
            return ApplyTemplateOptionalRowsCore(firstRow, rowCount, include, ExcelTemplateBindingHelper.Create(values), options ?? new ExcelTemplateOptions());
        }

        /// <summary>
        /// Includes or removes an optional worksheet row block. When included, markers in the block are bound from public properties on the supplied model.
        /// When removed, following worksheet rows are shifted up.
        /// </summary>
        /// <param name="firstRow">1-based first row in the optional block.</param>
        /// <param name="rowCount">Number of rows in the optional block.</param>
        /// <param name="include">True to keep and bind the block; false to remove it.</param>
        /// <param name="model">Model used when the block is included.</param>
        /// <param name="options">Optional template binding options.</param>
        [RequiresUnreferencedCode("Object-model template binding walks runtime properties, including nested values. Use the IDictionary overload in NativeAOT applications.")]
        public int ApplyTemplateOptionalRows(int firstRow, int rowCount, bool include, object model, ExcelTemplateOptions? options = null) {
            ArgumentNullException.ThrowIfNull(model);
            return ApplyTemplateOptionalRowsCore(firstRow, rowCount, include, ExcelTemplateBindingHelper.Create(model), options ?? new ExcelTemplateOptions());
        }

        /// <summary>
        /// Removes an optional worksheet row block and shifts following worksheet rows up.
        /// </summary>
        /// <param name="firstRow">1-based first row in the optional block.</param>
        /// <param name="rowCount">Number of rows in the optional block.</param>
        public int RemoveTemplateOptionalRows(int firstRow, int rowCount) {
            return ApplyTemplateOptionalRowsCore(firstRow, rowCount, include: false, bindings: null, new ExcelTemplateOptions());
        }

        private int ApplyTemplateRowsCore(int templateRow, IReadOnlyList<IReadOnlyDictionary<string, object?>> rowBindings, ExcelTemplateOptions options) {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(templateRow);
            if (rowBindings.Count == 0) return 0;
            if ((long)templateRow + rowBindings.Count - 1L > ExcelA1.MaxRows) {
                throw new ArgumentOutOfRangeException(nameof(rowBindings), "Template row expansion must fit inside Excel's worksheet row limit.");
            }

            int replacements = 0;
            var grownTables = new List<(string Name, string Range)>();
            WriteLockConditional(() => {
                var bounds = GetTemplateRowBounds(templateRow);
                if (bounds == null) {
                    return;
                }

                var snapshot = CaptureRow(templateRow, bounds.Value.FirstColumn, bounds.Value.LastColumn, bounds.Value.FirstColumn);
                if (rowBindings.Count > 1) {
                    grownTables.AddRange(TablesEndingAtTemplateRow(templateRow, rowBindings.Count - 1));
                    ShiftRowsDown(templateRow + 1, rowBindings.Count - 1);
                }

                for (int index = 0; index < rowBindings.Count; index++) {
                    int targetRow = templateRow + index;
                    var rowMap = targetRow == templateRow
                        ? new Dictionary<int, int>()
                        : new Dictionary<int, int> { [templateRow] = targetRow };
                    WriteRowSnapshot(targetRow, bounds.Value.FirstColumn, bounds.Value.LastColumn, snapshot, rowMap, targetRow - templateRow);
                    replacements += ApplyTemplateCellsCore(rowBindings[index], options, targetRow);
                }

                ExcelPartRef.SaveWorksheetElement(this);
                foreach ((string name, string range) in grownTables) ResizeTable(name, range);
            });

            return replacements;
        }

        /// <summary>
        /// Tables whose last row is the repeated one. Rows are inserted below it, outside the table, so these tables have
        /// to grow to hold the copies; inserting rows already extends every other table.
        /// </summary>
        private IEnumerable<(string Name, string Range)> TablesEndingAtTemplateRow(int templateRow, int addedRows) {
            foreach (ExcelPartRef part in ExcelPartRef.WorksheetForMetadata(this).PartsOfKind(ExcelPartKind.Table)) {
                OfficeXmlNode table = part.Root;
                string? name = table.Attribute("name") ?? table.Attribute("displayName");
                if (name == null || !ExcelA1.TryParseRange(table.Attribute("ref") ?? string.Empty,
                        out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)) continue;
                int headerRows = (int)(table.UInt32Attribute("headerRowCount") ?? 1U);
                if (lastRow != templateRow || firstRow + headerRows > templateRow || HasActiveTotalsRow(table)) continue;
                yield return (name, ExcelA1.CellReference(firstRow, firstColumn) + ":" + ExcelA1.CellReference(lastRow + addedRows, lastColumn));
            }
        }

        private int ApplyTemplateOptionalRowsCore(int firstRow, int rowCount, bool include, IReadOnlyDictionary<string, object?>? bindings, ExcelTemplateOptions options) {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(firstRow);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(rowCount);
            if ((long)firstRow + rowCount - 1L > ExcelA1.MaxRows) throw new ArgumentOutOfRangeException(nameof(rowCount), "Template optional row block must fit inside Excel's worksheet row limit.");

            int replacements = 0;
            WriteLockConditional(() => {
                if (include) {
                    if (bindings != null) {
                        int lastRow = firstRow + rowCount - 1;
                        for (int row = firstRow; row <= lastRow; row++) {
                            replacements += ApplyTemplateCellsCore(bindings, options, row);
                        }
                    }
                } else {
                    RemoveRowsAndShiftUp(firstRow, rowCount);
                }

                ExcelPartRef.SaveWorksheetElement(this);
            });

            return replacements;
        }

        private int ApplyTemplateCellsCore(IReadOnlyDictionary<string, object?> bindings, ExcelTemplateOptions options, int? rowFilter) {
            int replacements = 0;
            foreach (var cell in ExcelWorksheetScan.Cells(GetOrCreateSheetData()).ToList()) {
                var reference = ExcelA1.ParseCellRef(cell.Reference ?? string.Empty);
                if (rowFilter.HasValue && reference.Row != rowFilter.Value) {
                    continue;
                }

                var value = GetCellValueSnapshot(cell);
                if (value.Value is not string text || text.IndexOf("{{", StringComparison.Ordinal) < 0) {
                    continue;
                }

                ExcelTemplateSyntax syntax = ExcelTemplateSyntax.Parse(text);
                ExcelTemplateMarkerSyntax? wholeMarker = syntax.IsWholeMarker ? syntax.Markers[0] : null;
                if (wholeMarker != null) {
                    string marker = wholeMarker.Name;
                    if (!bindings.TryGetValue(marker, out object? replacement)) {
                        if (ShouldThrowOnMissing(options)) {
                            ThrowMissingMarker(marker);
                        }

                        if (options.MissingValueBehavior == ExcelTemplateMissingValueBehavior.EmptyString
                            && reference.Row > 0
                            && reference.Col > 0) {
                            CellValueCore(reference.Row, reference.Col, string.Empty);
                            replacements++;
                        }

                        continue;
                    }

                    string? format = wholeMarker.Format;
                    if (replacement is ExcelTemplateImage templateImage && reference.Row > 0 && reference.Col > 0) {
                        using (Locking.EnterNoLockScope()) {
                            if (!templateImage.TryAddToSheet(this, reference.Row, reference.Col)) {
                                throw new InvalidOperationException($"Template marker '{marker}' image could not be loaded.");
                            }
                        }

                        CellValueCore(reference.Row, reference.Col, string.Empty);
                        replacements++;
                        continue;
                    }

                    string? numberFormat = ResolveTemplateNumberFormatAlias(format, options.FormatProvider);
                    if (numberFormat != null && replacement != null && reference.Row > 0 && reference.Col > 0) {
                        CellValueCore(reference.Row, reference.Col, replacement);
                        FormatCellCore(GetCell(reference.Row, reference.Col), reference.Row, reference.Col, numberFormat);
                        replacements++;
                        continue;
                    }
                }

                int cellReplacements = 0;
                string replaced = syntax.Rewrite(match => {
                    string marker = match.Name;
                    if (!bindings.TryGetValue(marker, out object? replacement)) {
                        if (ShouldThrowOnMissing(options)) {
                            ThrowMissingMarker(marker);
                        }

                        if (options.MissingValueBehavior == ExcelTemplateMissingValueBehavior.EmptyString) {
                            cellReplacements++;
                            return string.Empty;
                        }

                        return match.Text;
                    }

                    cellReplacements++;
                    return FormatTemplateValue(replacement, match.Format, options);
                });

                if (cellReplacements == 0 || string.Equals(replaced, text, StringComparison.Ordinal)) {
                    continue;
                }

                CoerceValueHelper.ValidateSharedStringLength(replaced, nameof(bindings));
                var inline = ExcelGridMarkup.CreateInlineString();
                inline.Append(inline.CreateElement(OfficeXmlNamespaces.SpreadsheetML, "t"))
                    .SetInnerText(Utilities.ExcelSanitizer.EncodeXString(replaced));
                cell.CellFormula = null;
                cell.ValueText = null;
                cell.ValueType = ExcelCellValueType.InlineString;
                cell.InlineString = inline;
                replacements += cellReplacements;
            }

            return replacements;
        }

        private (int FirstColumn, int LastColumn)? GetTemplateRowBounds(int templateRow) {
            var sheetData = GetOrCreateSheetData();
            var row = sheetData?.Rows.FirstOrDefault(item => item.RowIndex == (uint)templateRow);
            if (row == null) {
                return null;
            }
            NormalizeReadRuleRow(row);

            int firstColumn = int.MaxValue;
            int lastColumn = 0;
            foreach (var cell in row.Cells()) {
                if (cell.Reference is not string reference || reference.Length == 0) {
                    continue;
                }

                int column = GetColumnIndex(reference);
                if (column <= 0) {
                    continue;
                }

                firstColumn = Math.Min(firstColumn, column);
                lastColumn = Math.Max(lastColumn, column);
            }

            return lastColumn == 0 ? null : (firstColumn, lastColumn);
        }

        private static bool ShouldThrowOnMissing(ExcelTemplateOptions options) {
            return options.ThrowOnMissing || options.MissingValueBehavior == ExcelTemplateMissingValueBehavior.Throw;
        }

        private static void ThrowMissingMarker(string marker) {
            throw new InvalidOperationException($"Template marker '{marker}' was not supplied.");
        }
    }
}
