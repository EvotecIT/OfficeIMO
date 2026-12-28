using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel {
    internal static partial class ExcelDeferredWorksheetWriter {
        private sealed partial class Merge {
            /// <summary>
            /// Merges the next cells of a row while each is written the way spreadsheet writers write it: a canonical
            /// reference after the previous cell's, a style and a type, then at most one plain formula and one value.
            /// Stops in front of the first cell that has anything else and returns how many cells it took.
            /// </summary>
            private int MergePlainCells(OfficeXmlPullReader reader, int row, bool edited, uint? rowStyle, ref int previousColumn) {
                int start = reader.RemainingStart, position = start, count = 0;
                while (TryReadPlainCell(position, row, previousColumn, out PlainCell cell)) {
                    int column = cell.Column;
                    if (edited && HasPending && PendingRow == row && PendingColumn <= column) {
                        if (PendingColumn < column) {
                            CopyTo(position);
                            WritePendingCells(row, column, string.Empty, rowStyle);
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
                            WriteCell(row, column, first, end, string.Empty, cell.Style, 0U, string.Empty, cell.FormulaStart, cell.FormulaEnd,
                                cell.FormulaStart + 2, -1, 0);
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

            private bool TryReadPlainCell(int position, int rowNumber, int previousColumn, out PlainCell cell) {
                cell = default;
                ReadOnlySpan<byte> xml = _source.AsSpan(0, _sourceLength);
                if (!xml.Slice(position).StartsWith("<c r=\""u8)) return false;
                int start = position += 6;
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
                if (At(xml, position + 1) == 'f' && xml.Slice(position).StartsWith("<f>"u8)) {
                    cell.FormulaStart = position;
                    position = PlainTextEnd(xml, position + 3);
                    if (!xml.Slice(position).StartsWith("</f>"u8)) return false;
                    cell.FormulaEnd = position += 4;
                }
                if (At(xml, position + 1) == 'v' && xml.Slice(position).StartsWith("<v>"u8)) {
                    position = PlainTextEnd(xml, position + 3);
                    if (!xml.Slice(position).StartsWith("</v>"u8)) return false;
                    position += 4;
                }
                if (!xml.Slice(position).StartsWith("</c>"u8)) return false;
                cell.End = position + 4;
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
