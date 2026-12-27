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

        private int ApplyTemplateRowsCore(
            int templateRow,
            IReadOnlyList<Dictionary<string, object?>> rowBindings,
            ExcelTemplateOptions options,
            Func<object?, IReadOnlyDictionary<string, object?>> bindLine) {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(templateRow);
            int rowCount = options.RowsPerItem;
            if (rowCount <= 0) throw new ArgumentOutOfRangeException(nameof(options), "RowsPerItem must be greater than zero.");
            if ((long)templateRow + rowCount - 1L > ExcelA1.MaxRows) {
                throw new ArgumentOutOfRangeException(nameof(options), "The repeated rows must fit inside Excel's worksheet row limit.");
            }

            int replacements = 0;
            WriteLockConditional(() => {
                MaterializeDeferredDataSetImportIfNeeded();
                var bounds = new (int FirstColumn, int LastColumn)?[rowCount];
                for (int index = 0; index < rowCount; index++) bounds[index] = GetTemplateRowBounds(templateRow + index);
                if (bounds.All(static row => row == null)) return;

                AddTemplateListCounts(templateRow, rowCount, rowBindings);
                IReadOnlyList<TemplateRowGroup> groups = FindTemplateRowGroups(templateRow, rowCount, rowBindings);
                List<IReadOnlyDictionary<string, object?>?>[][] lines = rowBindings
                    .Select(binding => groups.Select(group => BindTemplateLines(binding, group.ListName, bindLine)).ToArray())
                    .ToArray();
                // Without items, one copy stays with its marker cells empty: formulas, tables and charts keep their rows.
                bool empty = rowBindings.Count == 0;
                int[][] lineCounts = empty
                    ? new[] { groups.Select(static _ => 1).ToArray() }
                    : lines.Select(static item => item.Select(static entries => entries.Count).ToArray()).ToArray();
                var rows = new TemplateRepetition(templateRow, rowCount, groups, lineCounts);
                if (rows.Grows) ValidateTemplateReferenceAreas(rows);

                var grownTables = TablesEndingAtTemplateRow(templateRow, rows.LastRow, rows.End).ToList();
                InsertRepeatedRows(rows);

                var snapshots = new RowSnapshot[rowCount];
                for (int index = 0; index < rowCount; index++) {
                    (int firstColumn, int lastColumn) = bounds[index] ?? (1, 0);
                    snapshots[index] = CaptureRow(rows.Row(0, templateRow + index), firstColumn, lastColumn, firstColumn);
                }
                if (rows.Grows) {
                    ExtendReferencesToRepeatedRows(rows);
                    CopyRepeatedMerges(rows);
                }

                for (int item = 0; item < rows.ItemCount; item++) {
                    for (int index = 0; index < rowCount; index++) {
                        int source = templateRow + index;
                        int group = rows.GroupOf(source);
                        (int firstColumn, int lastColumn) = bounds[index] ?? (1, 0);
                        for (int line = 0; line < rows.Lines(item, source); line++) {
                            int target = rows.Row(item, source, line);
                            int copiedItem = item;
                            int copiedLine = line;
                            WriteRowSnapshot(target, firstColumn, lastColumn, snapshots[index], NoRowMap,
                                formula => RewriteRepeatedFormula(formula, rows, copiedItem, source, copiedLine));
                            IReadOnlyDictionary<string, object?>? values = empty ? null : rowBindings[item];
                            string? emptyList = null;
                            if (!empty && group >= 0) {
                                IReadOnlyDictionary<string, object?>? entry = lines[item][group][line];
                                if (entry != null) values = entry;
                                else emptyList = groups[group].ListName + ".";
                            }
                            replacements += FillTemplateRow(target, values, emptyList, options);
                        }
                    }
                }

                if (rows.Grows) ResetStructuralMutationCaches();
                ExcelPartRef.SaveWorksheetElement(this);
                foreach ((string name, string range) in grownTables) ResizeTable(name, range);
            });

            return replacements;
        }

        private static readonly Dictionary<int, int> NoRowMap = new();

        /// <summary>
        /// Inserts the extra lines of the first item where they belong, then the rows of all other items below it. All of
        /// these steps are checked before the first one changes the sheet.
        /// </summary>
        private void InsertRepeatedRows(TemplateRepetition rows) {
            var linesAdded = new List<(int FirstRow, int Count)>();
            for (int row = rows.LastRow; row >= rows.FirstRow; row--) {
                int groupRows = rows.GroupRowCount(row);
                if (groupRows == 0) continue;
                int lines = rows.Lines(0, row);
                if (lines > 1) linesAdded.Add((row + 1, (lines - 1) * groupRows));
                row = rows.GroupFirstRow(row);
            }
            foreach ((int firstRow, int count) in linesAdded) PreflightRowInsertion(firstRow, count);
            if (rows.Grows) {
                // What lies below the block moves by all steps together.
                PreflightPendingDirectCellsForRowInsertion(rows.LastRow + 1, rows.End - rows.LastRow);
                PreflightRowInsertion(rows.LastRow + 1, rows.End - rows.LastRow);
            }

            foreach ((int firstRow, int count) in linesAdded) ShiftRowsDown(firstRow, count);
            if (rows.End > rows.FirstItemEnd) ShiftRowsDown(rows.FirstItemEnd + 1, rows.End - rows.FirstItemEnd);
            rows.Inserted = true;
        }

        /// <summary>
        /// Finds the rows that hold markers of a list, such as <c>{{Lines.Product}}</c> where <c>Lines</c> is a list of the item.
        /// Neighbouring rows of the same list repeat together.
        /// </summary>
        private List<TemplateRowGroup> FindTemplateRowGroups(int templateRow, int rowCount, IReadOnlyList<IReadOnlyDictionary<string, object?>> rowBindings) {
            var groups = new List<TemplateRowGroup>();
            var lists = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
            for (int row = templateRow; row < templateRow + rowCount; row++) {
                string? list = null;
                foreach (ExcelTemplateMarkerSyntax marker in ReadTemplateRowMarkers(row)) {
                    for (int dot = marker.Name.IndexOf('.'); dot > 0; dot = marker.Name.IndexOf('.', dot + 1)) {
                        string name = marker.Name.Substring(0, dot);
                        if (!lists.TryGetValue(name, out bool isList)) {
                            isList = rowBindings.Any(binding => binding.TryGetValue(name, out object? value) && IsTemplateList(value));
                            lists.Add(name, isList);
                        }
                        // {{Lines.Count}} is a value of the item itself.
                        if (!isList || rowBindings.Any(binding => binding.ContainsKey(marker.Name))) continue;
                        if (list != null && !string.Equals(list, name, StringComparison.OrdinalIgnoreCase)) {
                            throw new InvalidOperationException($"Template row {row} uses the lists '{list}' and '{name}'. A row can repeat for one list only.");
                        }
                        list = name;
                        break;
                    }
                }
                if (list == null) continue;
                if (groups.Count > 0 && groups[groups.Count - 1] is var previous && previous.LastRow == row - 1
                    && string.Equals(previous.ListName, list, StringComparison.OrdinalIgnoreCase)) {
                    groups[groups.Count - 1] = previous with { LastRow = row };
                } else {
                    groups.Add(new TemplateRowGroup(row, row, list));
                }
            }
            return groups;
        }

        private IEnumerable<ExcelTemplateMarkerSyntax> ReadTemplateRowMarkers(int row) {
            foreach (ExcelGridCell cell in GetOrCreateSheetData().FindRow(row)?.Cells() ?? Array.Empty<ExcelGridCell>()) {
                if (GetCellValueSnapshot(cell).Value is not string text || text.IndexOf("{{", StringComparison.Ordinal) < 0) continue;
                foreach (ExcelTemplateMarkerSyntax marker in ExcelTemplateSyntax.Parse(text).Markers) yield return marker;
            }
        }

        private static bool IsTemplateList(object? value) =>
            value is System.Collections.IEnumerable and not (string or byte[] or System.Collections.IDictionary or IDictionary<string, object?>);

        /// <summary>
        /// Gives the lists that the template uses the Count marker where they have none of their own. A sequence without a count
        /// is read once into a list, which then takes its place.
        /// </summary>
        private void AddTemplateListCounts(int templateRow, int rowCount, IReadOnlyList<Dictionary<string, object?>> rowBindings) {
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int row = templateRow; row < templateRow + rowCount; row++) {
                foreach (ExcelTemplateMarkerSyntax marker in ReadTemplateRowMarkers(row)) {
                    for (int dot = marker.Name.IndexOf('.'); dot > 0; dot = marker.Name.IndexOf('.', dot + 1)) names.Add(marker.Name.Substring(0, dot));
                }
            }
            foreach (Dictionary<string, object?> binding in rowBindings) {
                foreach (string name in names) {
                    if (!binding.TryGetValue(name, out object? value) || !IsTemplateList(value) || binding.ContainsKey(name + ".Count")) continue;
                    if (value is not System.Collections.ICollection list) {
                        binding[name] = list = ((System.Collections.IEnumerable)value!).Cast<object?>().ToList();
                    }
                    binding.Add(name + ".Count", list.Count);
                }
            }
        }

        /// <summary>
        /// The values of each entry of a list, added to those of the item; a single null stands for an empty list.
        /// An item without the list keeps its own values, so the markers are reported or handled as missing.
        /// </summary>
        private static List<IReadOnlyDictionary<string, object?>?> BindTemplateLines(
            IReadOnlyDictionary<string, object?> item, string listName, Func<object?, IReadOnlyDictionary<string, object?>> bindLine) {
            var lines = new List<IReadOnlyDictionary<string, object?>?>();
            if (!item.TryGetValue(listName, out object? list)) {
                lines.Add(item);
                return lines;
            }
            if (IsTemplateList(list)) {
                foreach (object? entry in (System.Collections.IEnumerable)list!) {
                    var values = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
                    foreach (KeyValuePair<string, object?> value in item) values[value.Key] = value.Value;
                    foreach (KeyValuePair<string, object?> value in bindLine(entry)) values[listName + "." + value.Key] = value.Value;
                    lines.Add(values);
                }
            }
            if (lines.Count == 0) lines.Add(null);
            return lines;
        }

        /// <summary>Binds one copied row. Marker cells of an empty list, or all of them without values, become empty cells.</summary>
        private int FillTemplateRow(int row, IReadOnlyDictionary<string, object?>? values, string? emptyList, ExcelTemplateOptions options) {
            if (values == null || emptyList != null) {
                foreach (ExcelGridCell cell in (GetOrCreateSheetData().FindRow(row)?.Cells() ?? Array.Empty<ExcelGridCell>()).ToList()) {
                    if (GetCellValueSnapshot(cell).Value is not string text || text.IndexOf("{{", StringComparison.Ordinal) < 0) continue;
                    if (ExcelTemplateSyntax.Parse(text).Markers.Any(marker => values == null
                            || marker.Name.StartsWith(emptyList!, StringComparison.OrdinalIgnoreCase) && !values.ContainsKey(marker.Name))) {
                        CellValueCore(row, GetColumnIndex(cell.Reference ?? string.Empty), null);
                    }
                }
            }
            return values == null ? 0 : ApplyTemplateCellsCore(values, options, row);
        }

        /// <summary>
        /// Tables whose last row is the last repeated one. Rows are inserted below it, outside the table, so these tables have
        /// to grow to hold the copies; inserting rows already extends every other table.
        /// </summary>
        private IEnumerable<(string Name, string Range)> TablesEndingAtTemplateRow(int firstRepeatedRow, int lastRepeatedRow, int lastCopiedRow) {
            foreach (ExcelPartRef part in ExcelPartRef.WorksheetForMetadata(this).PartsOfKind(ExcelPartKind.Table)) {
                OfficeXmlNode table = part.Root;
                string? name = table.Attribute("name") ?? table.Attribute("displayName");
                if (name == null || !ExcelA1.TryParseRange(table.Attribute("ref") ?? string.Empty,
                        out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)) continue;
                int headerRows = (int)(table.UInt32Attribute("headerRowCount") ?? 1U);
                if (lastRow != lastRepeatedRow || lastCopiedRow == lastRow || firstRow + headerRows > firstRepeatedRow || HasActiveTotalsRow(table)) continue;
                yield return (name, ExcelA1.CellReference(firstRow, firstColumn) + ":" + ExcelA1.CellReference(lastCopiedRow, lastColumn));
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
            IEnumerable<ExcelGridCell> cells = rowFilter.HasValue
                ? GetOrCreateSheetData().FindRow(rowFilter.Value)?.Cells() ?? Array.Empty<ExcelGridCell>()
                : ExcelWorksheetScan.Cells(GetOrCreateSheetData());
            foreach (var cell in cells.ToList()) {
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

                    bool writesText = WritesTemplateValueAsText(replacement);
                    string? numberFormat = ResolveTemplateNumberFormatAlias(format, options.FormatProvider);
                    if (numberFormat == null && !writesText && IsTypedTemplateValue(replacement) && reference.Row > 0 && reference.Col > 0
                        && (string.IsNullOrWhiteSpace(format)
                            || !options.Formatters.ContainsKey(format!.Trim()) && TryGetTemplateNumberFormat(replacement!, format!.Trim(), options.FormatProvider, out numberFormat))) {
                        // Written to a cell in code, a date replaces a time format; the cell of a template keeps it.
                        uint? templateStyle = replacement is DateTime or DateTimeOffset && cell.StyleIndex is uint style
                            && HasMatchingTemporalNumberFormat(style, duration: true) ? style : null;
                        CellValueCore(reference.Row, reference.Col, replacement);
                        if (numberFormat != null) FormatCellCore(GetCell(reference.Row, reference.Col), reference.Row, reference.Col, numberFormat);
                        else if (templateStyle != null) GetCell(reference.Row, reference.Col).StyleIndex = templateStyle;
                        replacements++;
                        continue;
                    }

                    if (numberFormat != null && !writesText && replacement != null && reference.Row > 0 && reference.Col > 0) {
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
