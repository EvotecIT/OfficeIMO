using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Sorts a rectangular range by a 1-based column offset while moving whole row cell nodes.
        /// </summary>
        internal void SortRangeByColumn(string a1Range, int columnOffset, bool ascending = true, bool hasHeaderRow = true) {
            ArgumentOutOfRangeException.ThrowIfLessThan(columnOffset, 1);
            var (r1, c1, r2, c2) = ExcelA1.ParseRange(a1Range);
            int targetColumn = c1 + columnOffset - 1;
            if (targetColumn > c2) throw new ArgumentOutOfRangeException(nameof(columnOffset));

            int firstDataRow = hasHeaderRow ? r1 + 1 : r1;
            if (firstDataRow >= r2) {
                return;
            }

            WriteLock(() => {
                if (HasNotesIn(firstDataRow, c1, r2, c2)) RequireReadableCommentDrawing();
                var rows = new List<RowSnapshot>();
                for (int row = firstDataRow; row <= r2; row++) {
                    rows.Add(CaptureRow(row, c1, c2, targetColumn));
                }

                rows.Sort((left, right) => {
                    int result = CompareSortValues(left.SortValue, right.SortValue);
                    if (result == 0) {
                        result = left.OriginalRow.CompareTo(right.OriginalRow);
                    }
                    return ascending ? result : -result;
                });

                var rowMap = BuildSortedRowMap(rows, firstDataRow);
                for (int index = 0; index < rows.Count; index++) {
                    WriteRowSnapshot(firstDataRow + index, c1, c2, rows[index], rowMap);
                }

                RemapSortedRangeMetadata(rowMap, firstDataRow, r2, c1, c2);
                if (rowMap.Count > 0) {
                    _excelDocument.MarkFormulaInputMutation();
                }
                ExcelPartRef.WorksheetForMetadata(this).SaveRoot();
                ClearHeaderCache();
            });
        }


        private static Dictionary<int, int> BuildSortedRowMap(IReadOnlyList<RowSnapshot> rows, int firstRow) {
            var rowMap = new Dictionary<int, int>();
            for (int index = 0; index < rows.Count; index++) {
                int targetRow = firstRow + index;
                if (rows[index].OriginalRow != targetRow) {
                    rowMap[rows[index].OriginalRow] = targetRow;
                }
            }

            return rowMap;
        }

        private void RemapSortedRangeMetadata(IReadOnlyDictionary<int, int> rowMap, int firstRow, int lastRow, int firstColumn, int lastColumn) {
            if (rowMap.Count == 0) {
                return;
            }

            RemapSortedComments(rowMap, firstRow, lastRow, firstColumn, lastColumn);
            RemapSortedHyperlinks(rowMap, firstRow, lastRow, firstColumn, lastColumn);
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode worksheet = WorksheetMetadataRoot;
            OfficeXmlNode validations = worksheet.Child(spreadsheet, "dataValidations");
            foreach (OfficeXmlNode validation in validations.Children(spreadsheet, "dataValidation")) RemapReferences(validation);
            foreach (OfficeXmlNode formatting in worksheet.Children(spreadsheet, "conditionalFormatting")) RemapReferences(formatting);
            foreach ((OfficeXmlNode rule, bool extended) in EnumerateDataValidationRules(worksheet)) {
                if (!extended) continue;
                OfficeXmlNode sqref = rule.Child(ExcelFormulaNamespace, "sqref");
                if (TryRemapReferenceListForSortedRange(sqref.InnerText, rowMap, firstRow, lastRow, firstColumn, lastColumn, out string remapped)) {
                    sqref.SetInnerText(remapped);
                }
            }

            void RemapReferences(OfficeXmlNode rule) {
                if (rule.Attribute("sqref") is string references
                    && TryRemapReferenceListForSortedRange(references, rowMap, firstRow, lastRow, firstColumn, lastColumn, out string remapped)) {
                    rule.SetAttribute("sqref", remapped);
                }
            }
        }

        private void RemapSortedComments(IReadOnlyDictionary<int, int> rowMap, int firstRow, int lastRow, int firstColumn, int lastColumn) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            ExcelPartRef worksheet = ExcelPartRef.WorksheetForMetadata(this);
            // A thread follows its row together with the note behind it.
            foreach (ExcelPartRef threads in worksheet.PartsOfKind(ExcelPartKind.ThreadedComments).ToList()) {
                bool changed = false;
                foreach (OfficeXmlNode message in ThreadedChildren(threads.Root, "threadedComment")) {
                    if (!TryRemapReferenceForSortedRange(message.Attribute("ref") ?? string.Empty, rowMap, firstRow, lastRow, firstColumn, lastColumn, out string target)) continue;
                    message.SetAttribute("ref", target);
                    changed = true;
                }
                if (changed) threads.SaveRoot();
            }
            ExcelPartRef notes = worksheet.FirstPartOfKind(ExcelPartKind.WorksheetComments);
            OfficeXmlNode comments = notes.Root.Child(spreadsheet, "commentList");
            if (comments.IsNone) return;

            var moved = new List<((int Row, int Col) OldCell, (int Row, int Col) NewCell)>();
            foreach (OfficeXmlNode comment in comments.Children(spreadsheet, "comment")) {
                if (comment.Attribute("ref") is not string reference) {
                    continue;
                }

                var cell = ExcelA1.ParseCellRef(reference);
                if (cell.Row < firstRow || cell.Row > lastRow || cell.Col < firstColumn || cell.Col > lastColumn) {
                    continue;
                }

                if (rowMap.TryGetValue(cell.Row, out int targetRow)) {
                    comment.SetAttribute("ref", ExcelA1.CellReference(targetRow, cell.Col));
                    moved.Add((cell, (targetRow, cell.Col)));
                }
            }

            if (moved.Count == 0) {
                return;
            }

            notes.SaveRoot();
            RemapCommentVmlShapes(Array.Empty<(int Row, int Col)>(), moved);
        }

        private void RemapSortedHyperlinks(IReadOnlyDictionary<int, int> rowMap, int firstRow, int lastRow, int firstColumn, int lastColumn) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode hyperlinks = WorksheetMetadataRoot.Child(spreadsheet, "hyperlinks");
            foreach (OfficeXmlNode link in hyperlinks.Children(spreadsheet, "hyperlink").ToList()) {
                if (link.Attribute("ref") is not string reference
                    || !TryRemapReferenceForSortedRange(reference, rowMap, firstRow, lastRow, firstColumn, lastColumn, out string remapped)) {
                    continue;
                }

                bool firstReference = true;
                var insertAfter = link;
                foreach (ReferenceListPart remappedReference in SplitReferenceList(remapped)) {
                    if (firstReference) {
                        link.SetAttribute("ref", remappedReference.ToString());
                        firstReference = false;
                        continue;
                    }

                    OfficeXmlNode clone = link.Clone(preserveMarkup: true);
                    clone.SetAttribute("ref", remappedReference.ToString());
                    insertAfter = hyperlinks.InsertBefore(clone, insertAfter.NextSibling);
                }
            }
        }

        private RowSnapshot CaptureRow(int rowIndex, int firstColumn, int lastColumn, int sortColumn) {
            var cells = new List<CellSnapshot>();
            object? sortValue = null;
            var rowElement = GetOrCreateSheetData()?
                .Rows
                .FirstOrDefault(row => row.RowIndex == (uint)rowIndex);
            var rowClone = rowElement?.Clone();
            for (int column = firstColumn; column <= lastColumn; column++) {
                var cell = TryGetExistingCell(rowIndex, column);
                var clone = cell == null ? null : cell.Clone();
                cells.Add(new CellSnapshot(column - firstColumn, clone));
                if (column == sortColumn) {
                    sortValue = GetCellValueSnapshot(cell).Value;
                }
            }

            return new RowSnapshot(rowIndex, rowClone, cells, sortValue);
        }

        private void WriteRowSnapshot(int targetRow, int firstColumn, int lastColumn, RowSnapshot snapshot, IReadOnlyDictionary<int, int> rowMap, Func<string, string>? rewriteFormula = null) {
            for (int column = firstColumn; column <= lastColumn; column++) {
                var source = snapshot.Cells[column - firstColumn].Cell;
                var cell = TryGetExistingCell(targetRow, column);
                if (source == null) {
                    cell?.Remove();
                    continue;
                }

                cell ??= GetCell(targetRow, column);
                ExcelGridMarkup.ClearChildren(cell.Markup);
                ExcelGridMarkup.CopyAttributes(source.Markup, cell.Markup, "r");
                cell.Reference = ExcelA1.CellReference(targetRow, column);
                if (source.CellFormula != null) {
                    var formula = source.CellFormula.Clone();
                    if (!string.IsNullOrEmpty(formula.Text)) {
                        formula.Text = rewriteFormula == null
                            ? RewriteSortedFormulaReferences(formula.Text, rowMap, firstColumn, lastColumn)
                            : rewriteFormula(formula.Text);
                    }
                    if (rewriteFormula != null && targetRow != snapshot.OriginalRow
                        && formula.Reference is string resultRange && TryParseReference(resultRange, out var result)) {
                        // An array formula names the cells it fills.
                        formula.Reference = ToReference(result.r1 + targetRow - snapshot.OriginalRow, result.c1, result.r2 + targetRow - snapshot.OriginalRow, result.c2);
                    }
                    cell.CellFormula = formula;
                }
                OfficeXmlNode value = source.Markup.Child(OfficeXmlNamespaces.SpreadsheetML, "v");
                if (value.Exists) cell.Markup.Append(value.Clone(preserveMarkup: true));
                cell.InlineString = source.InlineString.Clone(preserveMarkup: true);
                foreach (OfficeXmlNode child in source.Markup.Children()) {
                    if (child.NamespaceId != OfficeXmlNamespaces.SpreadsheetML || child.LocalName is not ("f" or "v" or "is")) {
                        cell.Markup.Append(child.Clone());
                    }
                }
            }

            CopyRowMetadata(targetRow, snapshot.Row);
        }

        private void CopyRowMetadata(int targetRow, ExcelGridRow? source) {
            if (source == null) {
                return;
            }

            ExcelGridRow row = GetOrCreateSheetData().GetOrCreateRow(targetRow, out _);
            ExcelGridMarkup.CopyAttributes(source.Markup, row.Markup, "r");
        }


        private static int CompareSortValues(object? left, object? right) {
            if (left == null && right == null) return 0;
            if (left == null) return 1;
            if (right == null) return -1;
            if (left is double ld && right is double rd) return ld.CompareTo(rd);
            if (left is IComparable comparable && left.GetType() == right.GetType()) return comparable.CompareTo(right);
            return string.Compare(Convert.ToString(left, CultureInfo.InvariantCulture), Convert.ToString(right, CultureInfo.InvariantCulture), StringComparison.OrdinalIgnoreCase);
        }

        private static bool RangesOverlapInclusive((int r1, int c1, int r2, int c2) left, (int r1, int c1, int r2, int c2) right) {
            return left.r1 <= right.r2 && left.r2 >= right.r1 && left.c1 <= right.c2 && left.c2 >= right.c1;
        }

        private static bool TryRemapReferenceListForSortedRange(string referenceList, IReadOnlyDictionary<int, int> rowMap, int firstRow, int lastRow, int firstColumn, int lastColumn, out string remapped) {
            foreach (ReferenceListPart part in SplitReferenceList(referenceList)) {
                if (TryRemapReferenceForSortedRange(part, rowMap, firstRow, lastRow, firstColumn, lastColumn, out _)) {
                    return BuildRemappedReferenceList(referenceList, rowMap, firstRow, lastRow, firstColumn, lastColumn, out remapped);
                }
            }

            remapped = referenceList;
            return false;
        }

        private static bool BuildRemappedReferenceList(string referenceList, IReadOnlyDictionary<int, int> rowMap, int firstRow, int lastRow, int firstColumn, int lastColumn, out string remapped) {
            var builder = new StringBuilder(referenceList.Length);
            bool first = true;
            foreach (ReferenceListPart part in SplitReferenceList(referenceList)) {
                if (!first) {
                    builder.Append(' ');
                }

                if (TryRemapReferenceForSortedRange(part, rowMap, firstRow, lastRow, firstColumn, lastColumn, out string remappedPart)) {
                    builder.Append(remappedPart);
                } else {
                    part.AppendTo(builder);
                }

                first = false;
            }

            remapped = builder.ToString();
            return true;
        }

        private static bool TryRemapReferenceForSortedRange(string reference, IReadOnlyDictionary<int, int> rowMap, int firstRow, int lastRow, int firstColumn, int lastColumn, out string remapped) {
            return TryRemapReferenceForSortedRange(new ReferenceListPart(reference, 0, reference.Length), rowMap, firstRow, lastRow, firstColumn, lastColumn, out remapped);
        }

        private static bool TryRemapReferenceForSortedRange(ReferenceListPart reference, IReadOnlyDictionary<int, int> rowMap, int firstRow, int lastRow, int firstColumn, int lastColumn, out string remapped) {
            var bounds = TryParseReference(reference, out var parsed) ? parsed : default;
            if (bounds == default
                || bounds.r1 < firstRow
                || bounds.r2 > lastRow
                || bounds.c1 < firstColumn
                || bounds.c2 > lastColumn) {
                remapped = string.Empty;
                return false;
            }

            var remappedRows = new List<int>();
            bool changed = false;
            for (int row = bounds.r1; row <= bounds.r2; row++) {
                if (rowMap.TryGetValue(row, out int targetRow)) {
                    remappedRows.Add(targetRow);
                    changed = true;
                } else {
                    remappedRows.Add(row);
                }
            }

            if (!changed) {
                remapped = string.Empty;
                return false;
            }

            remappedRows.Sort();
            var parts = new List<string>();
            int runStart = remappedRows[0];
            int previous = remappedRows[0];
            for (int index = 1; index < remappedRows.Count; index++) {
                if (remappedRows[index] == previous + 1) {
                    previous = remappedRows[index];
                    continue;
                }

                parts.Add(ToReference(runStart, bounds.c1, previous, bounds.c2));
                runStart = previous = remappedRows[index];
            }

            parts.Add(ToReference(runStart, bounds.c1, previous, bounds.c2));
            remapped = string.Join(" ", parts);
            return true;
        }


        private sealed class RowSnapshot {
            internal RowSnapshot(int originalRow, ExcelGridRow? row, List<CellSnapshot> cells, object? sortValue) {
                OriginalRow = originalRow;
                Row = row;
                Cells = cells;
                SortValue = sortValue;
            }

            internal int OriginalRow { get; }
            internal ExcelGridRow? Row { get; }
            internal List<CellSnapshot> Cells { get; }
            internal object? SortValue { get; }
        }

        private sealed class CellSnapshot {
            internal CellSnapshot(int offset, ExcelGridCell? cell) {
                Offset = offset;
                Cell = cell;
            }

            internal int Offset { get; }
            internal ExcelGridCell? Cell { get; }
        }
    }
}
