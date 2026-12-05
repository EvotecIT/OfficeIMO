namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        /// <summary>
        /// The versions each authored formula cell was written at. A cell addressed in plain A1 form is kept by its
        /// coordinates, and a column of formulas written one after another (the next row, the same input version, the
        /// next dependency version) becomes one run instead of an entry per cell. Other addresses keep their text.
        /// </summary>
        private sealed class FormulaAuthoredVersionMap {
            private const int ColumnBits = 15;
            private const int RowBits = 21;

            private readonly object _gate = new object();
            private readonly List<Uri> _worksheets = new List<Uri>();
            private readonly Dictionary<long, FormulaAuthoredVersions> _cells = new Dictionary<long, FormulaAuthoredVersions>();
            // Runs of two or more cells per worksheet column, ordered by row and not overlapping.
            private readonly Dictionary<long, List<AuthoredRun>> _runs = new Dictionary<long, List<AuthoredRun>>();
            private readonly Dictionary<(Uri WorksheetUri, string CellReference), FormulaAuthoredVersions> _other =
                new Dictionary<(Uri WorksheetUri, string CellReference), FormulaAuthoredVersions>(FormulaCellKeyComparer.Instance);
            private bool _hasLast;
            private long _lastCell;
            private FormulaAuthoredVersions _lastVersions;

            private struct AuthoredRun {
                internal int FirstRow;
                internal int LastRow;
                internal long Input;
                internal long FirstDependency;

                internal readonly FormulaAuthoredVersions At(int row) => new FormulaAuthoredVersions(Input, FirstDependency + (row - FirstRow));
            }

            internal void Set(Uri worksheetUri, string cellReference, FormulaAuthoredVersions versions) {
                lock (_gate) {
                    if (TryParsePlainReference(cellReference, out int row, out int column)) SetCell(WorksheetIndex(worksheetUri, add: true), row, column, versions);
                    else _other[(worksheetUri, cellReference)] = versions;
                }
            }

            internal void Set(Uri worksheetUri, int row, int column, FormulaAuthoredVersions versions) {
                if (!IsPlainCell(row, column)) {
                    Set(worksheetUri, ExcelA1.CellReference(row, column), versions);
                    return;
                }
                lock (_gate) SetCell(WorksheetIndex(worksheetUri, add: true), row, column, versions);
            }

            internal bool TryGetValue((Uri WorksheetUri, string CellReference) key, out FormulaAuthoredVersions versions) {
                lock (_gate) {
                    if (!TryParsePlainReference(key.CellReference, out int row, out int column)) return _other.TryGetValue(key, out versions);
                    int worksheet = WorksheetIndex(key.WorksheetUri, add: false);
                    versions = default;
                    return worksheet >= 0 && TryGetCell(worksheet, row, column, out versions);
                }
            }

            /// <summary>Looks a cell up by coordinates, as its plain A1 address would find it.</summary>
            internal bool TryGetValue(Uri worksheetUri, int row, int column, out FormulaAuthoredVersions versions) {
                if (!IsPlainCell(row, column)) return TryGetValue((worksheetUri, ExcelA1.CellReference(row, column)), out versions);
                lock (_gate) {
                    int worksheet = WorksheetIndex(worksheetUri, add: false);
                    versions = default;
                    return worksheet >= 0 && TryGetCell(worksheet, row, column, out versions);
                }
            }

            /// <summary>Whether a cell of the worksheet range was authored after the dependency baseline.</summary>
            internal bool AnyDependencyAfter(Uri worksheetUri, int firstRow, int firstColumn, int lastRow, int lastColumn, long baseline) {
                lock (_gate) {
                    int worksheet = WorksheetIndex(worksheetUri, add: false);
                    if (worksheet >= 0) {
                        foreach (KeyValuePair<long, FormulaAuthoredVersions> item in _cells) {
                            Split(item.Key, out int index, out int row, out int column);
                            if (index == worksheet && item.Value.Dependency > baseline && InRange(row, column)) return true;
                        }
                        foreach (KeyValuePair<long, List<AuthoredRun>> column in _runs) {
                            int index = (int)(column.Key >> ColumnBits);
                            int columnIndex = (int)(column.Key & ((1L << ColumnBits) - 1));
                            if (index != worksheet || columnIndex < firstColumn || columnIndex > lastColumn) continue;
                            foreach (AuthoredRun run in column.Value) {
                                int top = Math.Max(run.FirstRow, firstRow);
                                int bottom = Math.Min(run.LastRow, lastRow);
                                // Dependency versions rise down a run, so its last cell in range decides.
                                if (top <= bottom && run.At(bottom).Dependency > baseline) return true;
                            }
                        }
                    }
                    foreach (KeyValuePair<(Uri WorksheetUri, string CellReference), FormulaAuthoredVersions> item in _other) {
                        if (item.Value.Dependency > baseline && item.Key.WorksheetUri == worksheetUri
                            && ExcelA1.TryParseCellReferenceFast(item.Key.CellReference, out int row, out int column)
                            && InRange(row, column)) return true;
                    }
                    return false;
                }

                bool InRange(int row, int column) => row >= firstRow && row <= lastRow && column >= firstColumn && column <= lastColumn;
            }

            internal Dictionary<(Uri WorksheetUri, string CellReference), FormulaAuthoredVersions> Snapshot() {
                lock (_gate) {
                    var snapshot = new Dictionary<(Uri WorksheetUri, string CellReference), FormulaAuthoredVersions>(_other, FormulaCellKeyComparer.Instance);
                    foreach (KeyValuePair<long, FormulaAuthoredVersions> item in _cells) {
                        Split(item.Key, out int worksheet, out int row, out int column);
                        snapshot[(_worksheets[worksheet], ExcelA1.CellReference(row, column))] = item.Value;
                    }
                    foreach (KeyValuePair<long, List<AuthoredRun>> column in _runs) {
                        Uri worksheet = _worksheets[(int)(column.Key >> ColumnBits)];
                        int columnIndex = (int)(column.Key & ((1L << ColumnBits) - 1));
                        foreach (AuthoredRun run in column.Value) {
                            for (int row = run.FirstRow; row <= run.LastRow; row++) {
                                snapshot[(worksheet, ExcelA1.CellReference(row, columnIndex))] = run.At(row);
                            }
                        }
                    }
                    return snapshot;
                }
            }

            internal void Restore(IReadOnlyDictionary<(Uri WorksheetUri, string CellReference), FormulaAuthoredVersions> snapshot) {
                lock (_gate) {
                    _worksheets.Clear();
                    _cells.Clear();
                    _runs.Clear();
                    _other.Clear();
                    _hasLast = false;
                    foreach (KeyValuePair<(Uri WorksheetUri, string CellReference), FormulaAuthoredVersions> item in snapshot) {
                        Set(item.Key.WorksheetUri, item.Key.CellReference, item.Value);
                    }
                }
            }

            private void SetCell(int worksheet, int row, int column, FormulaAuthoredVersions versions) {
                long cell = Key(worksheet, row, column);
                if (!_cells.Remove(cell)) RemoveFromRun(worksheet, row, column);

                if (_hasLast && versions.Input == _lastVersions.Input && versions.Dependency == _lastVersions.Dependency + 1
                    && _lastCell == Key(worksheet, row - 1, column)) {
                    // The cell above was the last one written: it starts a run, or ends one this cell extends.
                    if (_cells.Remove(_lastCell)) StartRun(worksheet, column, row - 1, _lastVersions);
                    if (ExtendRun(worksheet, column, row - 1)) {
                        Remember(cell, versions);
                        return;
                    }
                }

                _cells[cell] = versions;
                Remember(cell, versions);
            }

            private void Remember(long cell, FormulaAuthoredVersions versions) {
                _hasLast = true;
                _lastCell = cell;
                _lastVersions = versions;
            }

            private bool TryGetCell(int worksheet, int row, int column, out FormulaAuthoredVersions versions) {
                if (_cells.TryGetValue(Key(worksheet, row, column), out versions)) return true;
                if (_runs.TryGetValue(ColumnKey(worksheet, column), out List<AuthoredRun>? runs)) {
                    int index = FindRun(runs, row);
                    if (index >= 0) {
                        versions = runs[index].At(row);
                        return true;
                    }
                }
                versions = default;
                return false;
            }

            private void StartRun(int worksheet, int column, int row, FormulaAuthoredVersions versions) {
                long key = ColumnKey(worksheet, column);
                if (!_runs.TryGetValue(key, out List<AuthoredRun>? runs)) _runs.Add(key, runs = new List<AuthoredRun>());
                int index = FindRun(runs, row);
                runs.Insert(~index, new AuthoredRun { FirstRow = row, LastRow = row, Input = versions.Input, FirstDependency = versions.Dependency });
            }

            /// <summary>Extends the run that ends at the row by one row, when the next row is free.</summary>
            private bool ExtendRun(int worksheet, int column, int lastRow) {
                if (!_runs.TryGetValue(ColumnKey(worksheet, column), out List<AuthoredRun>? runs)) return false;
                int index = FindRun(runs, lastRow);
                if (index < 0 || runs[index].LastRow != lastRow) return false;
                if (index + 1 < runs.Count && runs[index + 1].FirstRow == lastRow + 1) return false;
                AuthoredRun run = runs[index];
                run.LastRow++;
                runs[index] = run;
                return true;
            }

            private void RemoveFromRun(int worksheet, int row, int column) {
                long key = ColumnKey(worksheet, column);
                if (!_runs.TryGetValue(key, out List<AuthoredRun>? runs)) return;
                int index = FindRun(runs, row);
                if (index < 0) return;
                AuthoredRun run = runs[index];
                runs.RemoveAt(index);
                // The cells on either side stay, as runs or, alone, as cells.
                if (run.LastRow > row) Keep(new AuthoredRun { FirstRow = row + 1, LastRow = run.LastRow, Input = run.Input, FirstDependency = run.At(row + 1).Dependency });
                if (run.FirstRow < row) Keep(new AuthoredRun { FirstRow = run.FirstRow, LastRow = row - 1, Input = run.Input, FirstDependency = run.FirstDependency });
                if (runs.Count == 0) _runs.Remove(key);
                if (_hasLast && _lastCell == Key(worksheet, row, column)) _hasLast = false;

                void Keep(AuthoredRun part) {
                    if (part.FirstRow == part.LastRow) {
                        _cells[Key(worksheet, part.FirstRow, column)] = part.At(part.FirstRow);
                    } else {
                        runs.Insert(index, part);
                    }
                }
            }

            /// <summary>The run holding the row, or the complement of where a run starting there goes.</summary>
            private static int FindRun(List<AuthoredRun> runs, int row) {
                int low = 0, high = runs.Count - 1;
                while (low <= high) {
                    int middle = low + ((high - low) >> 1);
                    AuthoredRun run = runs[middle];
                    if (row < run.FirstRow) high = middle - 1;
                    else if (row > run.LastRow) low = middle + 1;
                    else return middle;
                }
                return ~low;
            }

            private int WorksheetIndex(Uri worksheetUri, bool add) {
                for (int index = 0; index < _worksheets.Count; index++) {
                    Uri known = _worksheets[index];
                    if (ReferenceEquals(known, worksheetUri) || known == worksheetUri) return index;
                }
                if (!add) return -1;
                _worksheets.Add(worksheetUri);
                return _worksheets.Count - 1;
            }

            private static long Key(int worksheet, int row, int column) => ((long)worksheet << (RowBits + ColumnBits)) | ((long)row << ColumnBits) | (uint)column;

            private static long ColumnKey(int worksheet, int column) => ((long)worksheet << ColumnBits) | (uint)column;

            private static void Split(long key, out int worksheet, out int row, out int column) {
                worksheet = (int)(key >> (RowBits + ColumnBits));
                row = (int)((key >> ColumnBits) & ((1L << RowBits) - 1));
                column = (int)(key & ((1L << ColumnBits) - 1));
            }

            private static bool IsPlainCell(int row, int column) => row >= 1 && row <= ExcelA1.MaxRows && column >= 1 && column <= ExcelA1.MaxColumns;

            /// <summary>Reads an address written as <see cref="ExcelA1.CellReference"/> writes it: capital letters, then a row without leading zeros.</summary>
            private static bool TryParsePlainReference(string reference, out int row, out int column) {
                row = 0;
                column = 0;
                int index = 0;
                while (index < reference.Length && index < 3 && reference[index] >= 'A' && reference[index] <= 'Z') {
                    column = column * 26 + (reference[index] - 'A' + 1);
                    index++;
                }
                if (index == 0 || index == reference.Length || reference[index] == '0' || reference.Length - index > 7) return false;
                for (; index < reference.Length; index++) {
                    char digit = reference[index];
                    if (digit < '0' || digit > '9') return false;
                    row = row * 10 + (digit - '0');
                }
                return IsPlainCell(row, column);
            }
        }
    }
}
