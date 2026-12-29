using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel {
    internal static partial class ExcelDeferredWorksheetWriter {
        private sealed partial class Merge {
            /// <summary>
            /// Merges the next cells of a row while each is written the way spreadsheet writers write it: a canonical
            /// reference after the previous cell's, a style and a type, then at most one plain formula and one value.
            /// Stops in front of the first cell that has anything else and returns how many cells it took. The cells,
            /// formulas and values have the prefix of their row, and so its namespace.
            /// </summary>
            private int MergePlainCells(OfficeXmlPullReader reader, string prefix, int row, bool edited, uint? rowStyle, ref int previousColumn) {
                if (prefix.Length == 0) return MergePlainCells(reader, default(ExcelUnprefixedCellTags), prefix, row, edited, rowStyle, ref previousColumn);
                if (_prefixedTags.Prefix != prefix) _prefixedTags = new ExcelPrefixedCellTags(prefix);
                return MergePlainCells(reader, _prefixedTags, prefix, row, edited, rowStyle, ref previousColumn);
            }

            private ExcelPrefixedCellTags _prefixedTags;

            private int MergePlainCells<TTags>(OfficeXmlPullReader reader, TTags tags, string prefix, int row, bool edited, uint? rowStyle,
                ref int previousColumn) where TTags : struct, IExcelCellTags {
                int start = reader.RemainingStart, position = start, count = 0;
                while (TryReadPlainCell(position, tags, row, previousColumn, out PlainCell cell)) {
                    int column = cell.Column;
                    if (edited && HasPending && PendingRow == row && PendingColumn <= column) {
                        if (PendingColumn < column) {
                            CopyTo(position);
                            WritePendingCells(row, column, prefix, rowStyle);
                        }
                        if (HasPending && PendingRow == row && PendingColumn == column) {
                            int group = _position;
                            NextGroup(out int first, out int end);
                            if (LastValue(first, end) < 0) {
                                // A style change keeps the cell's markup, which the caller edits in place.
                                _position = group;
                                break;
                            }
                            if (cell.SharedString) RemovedSharedReferences++;
                            CopyTo(position);
                            WriteCell(row, column, first, end, prefix, cell.Style, 0U, string.Empty, cell.FormulaStart, cell.FormulaEnd,
                                cell.FormulaStart + 2 + tags.PrefixLength, -1, 0);
                            _copied = cell.End;
                        }
                    }
                    Include(row, column);
                    previousColumn = column;
                    position = cell.End;
                    count++;
                }
                if (count > 0) reader.SkipElements(position - start);
                return count;
            }

            private struct PlainCell {
                internal int Column, End, FormulaStart, FormulaEnd;
                internal uint? Style;
                internal bool SharedString;
            }

            private bool TryReadPlainCell<TTags>(int position, TTags tags, int rowNumber, int previousColumn, out PlainCell cell)
                where TTags : struct, IExcelCellTags {
                cell = default;
                ReadOnlySpan<byte> xml = _source.AsSpan(0, _sourceLength);
                if (!xml.Slice(position).StartsWith(tags.CellOpen)) return false;
                int start = position += 6 + tags.PrefixLength;
                int column = 0, row = 0, character;
                while ((uint)(character = At(xml, position) - 'A') <= 25U) {
                    column = column * 26 + character + 1;
                    if (++position - start > 3) return false;
                }
                if (column <= previousColumn || column > ExcelA1.MaxColumns || At(xml, position) == '0') return false;
                start = position;
                while ((uint)(character = At(xml, position) - '0') <= 9U) {
                    row = row * 10 + character;
                    if (++position - start > 7) return false;
                }
                if (row != rowNumber || At(xml, position++) != '"') return false;
                cell.Column = column;

                bool hasType = false;
                while (At(xml, position) == ' ') {
                    int name = At(xml, position + 1);
                    if (At(xml, position + 2) != '=' || At(xml, position + 3) != '"') return false;
                    start = position += 4;
                    if (name == 's' && !cell.Style.HasValue) {
                        uint style = 0U;
                        while ((uint)(character = At(xml, position) - '0') <= 9U) {
                            style = style * 10U + (uint)character;
                            if (++position - start > 9) return false;
                        }
                        if (position == start || xml[start] == '0' && position - start > 1) return false;
                        cell.Style = style;
                    } else if (name == 't' && !hasType) {
                        hasType = true;
                        switch (At(xml, position++)) {
                            case 'n': case 'b': case 'e': break;
                            case 's':
                                if (At(xml, position) == 't' && At(xml, position + 1) == 'r') position += 2;
                                else cell.SharedString = true;
                                break;
                            default: return false;
                        }
                    } else {
                        return false;
                    }
                    if (At(xml, position++) != '"') return false;
                }

                cell.FormulaStart = cell.FormulaEnd = -1;
                if (At(xml, position) == '/' && At(xml, position + 1) == '>') {
                    cell.End = position + 2;
                    return true;
                }
                if (At(xml, position++) != '>') return false;
                if (At(xml, position + 1 + tags.PrefixLength) == 'f' && xml.Slice(position).StartsWith(tags.FormulaOpen)) {
                    cell.FormulaStart = position;
                    position = PlainTextEnd(xml, position + 3 + tags.PrefixLength);
                    if (!xml.Slice(position).StartsWith(tags.FormulaClose)) return false;
                    cell.FormulaEnd = position += 4 + tags.PrefixLength;
                }
                if (At(xml, position + 1 + tags.PrefixLength) == 'v' && xml.Slice(position).StartsWith(tags.ValueOpen)) {
                    position = PlainTextEnd(xml, position + 3 + tags.PrefixLength);
                    if (!xml.Slice(position).StartsWith(tags.ValueClose)) return false;
                    position += 4 + tags.PrefixLength;
                }
                if (!xml.Slice(position).StartsWith(tags.CellClose)) return false;
                cell.End = position + 4 + tags.PrefixLength;
                return true;
            }

            // Printable ASCII only: references and other characters are left to the XML reader.
            private static int PlainTextEnd(ReadOnlySpan<byte> xml, int position) {
                while (At(xml, position) is >= 0x20 and < 0x7F and not '<' and not '&') position++;
                return position;
            }

            // Past the end reads as zero, which no markup character is.
            [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveInlining)]
            private static int At(ReadOnlySpan<byte> xml, int position) => (uint)position < (uint)xml.Length ? xml[position] : 0;
        }
    }
}
