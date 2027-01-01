using OfficeIMO.Excel.OpenXml;
using System.Data;
using System.Globalization;
using System.Runtime.CompilerServices;
using System.Xml;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Range-based read operations for <see cref="ExcelSheetReader"/>.
    /// </summary>
    internal sealed partial class ExcelSheetReader {
        private const int DenseSnapshotCapacityLimit = 100_000;
        // DataTable materialization already carries row storage cost; keep the single-pass XML buffer active
        // through larger normal sheets to avoid a slower second worksheet scan.
        private const int DataTableBufferedSinglePassCapacityLimit = 3_000_000;
        private const int SparseReadInitialBufferCapacity = 64;
        private const int XmlFastCompletedRowTrackingLimit = 4096;

        /// <summary>
        /// Returns the used range of the worksheet as an A1 string (e.g., "A1:C10").
        /// If the sheet is empty, returns "A1:A1".
        /// </summary>
        /// <param name="ct">Cancellation token observed while reading the worksheet.</param>
        /// <param name="loadedCells">The worksheet's cells when the caller has them, which saves scanning the part for its bounds.</param>
        public string GetUsedRangeA1(CancellationToken ct = default, ExcelWorksheetGrid? loadedCells = null) {
            ct.ThrowIfCancellationRequested();
            if (_usedRangeA1 != null) {
                return _usedRangeA1;
            }

            // A loaded worksheet would be serialized just to be scanned. Its grid gives the same bounds directly.
            bool liveGridSnapshot = IsLiveGridSnapshot();
            if ((_canStreamWorksheetPart || _readOnlySnapshot)
                && HasWorksheetTableParts()
                && TryGetWorksheetDimensionReferenceFromXml(out string dimensionReference, ct)
                && TryGetTableBackedDimensionReference(dimensionReference, out string tableBackedReference, ct)
                && TryWorksheetCellsFitWithinRangeFromXml(tableBackedReference, ct)) {
                _usedRangeA1 = tableBackedReference;
                return tableBackedReference;
            }

            if (_canStreamWorksheetPart
                && !liveGridSnapshot
                && loadedCells == null
                && TryComputeUsedRangeReferenceFromXml(out string usedRangeReference, ct)) {
                _usedRangeA1 = usedRangeReference;
                return usedRangeReference;
            }

            string reference = loadedCells != null ? ComputeLoadedDimension(loadedCells)
                : _hasLiveWorksheetPart ? ComputeLiveWorksheetDimension()
                : ComputePackageWorksheetDimension(ct);
            string usedRange = reference.IndexOf(":", StringComparison.Ordinal) >= 0 ? reference : reference + ":" + reference;
            _usedRangeA1 = usedRange;
            return usedRange;
        }

        private bool TryGetWorksheetCellPresence(
            out bool hasCells,
            CancellationToken ct = default) {
            ct.ThrowIfCancellationRequested();
            hasCells = false;
            if (_canStreamWorksheetPart) {
                try {
                    using var stream = _partBufferReader != null
                        ? _partBufferReader.OpenPart(_worksheetPartName, int.MaxValue, ct)
                        : OpenReaderWorksheetStream(ct);
                    if (TryPrepareWorksheetStream(stream)) {
                        using var reader = OpenWorksheetXmlReader(stream);
                        var worksheetRows = new WorksheetXmlRowSelector();
                        while (reader.Read()) {
                            ct.ThrowIfCancellationRequested();
                            if (worksheetRows.IsCellElement(reader)) {
                                hasCells = true;
                                return true;
                            }
                        }

                        return true;
                    }
                } catch (XmlException) {
                } catch (IOException exception) when (!ExcelReadLimitFailure.Is(exception)) {
                } catch (UnauthorizedAccessException) {
                } catch (ObjectDisposedException) {
                }
            }

            ct.ThrowIfCancellationRequested();
            hasCells = EnumerateWorksheetCells(WorksheetRoot).Any();
            return true;
        }

        private bool TryGetWorksheetDimensionReferenceFromXml(
            out string reference,
            CancellationToken ct = default) {
            ct.ThrowIfCancellationRequested();
            reference = string.Empty;
            try {
                using var stream = OpenReaderWorksheetStream(ct);
                if (!TryPrepareWorksheetStream(stream)) {
                    return false;
                }

                using var reader = OpenWorksheetXmlReader(stream);
                var worksheetRows = new WorksheetXmlRowSelector();
                while (reader.Read()) {
                    ct.ThrowIfCancellationRequested();
                    if (worksheetRows.IsWorksheetChildElement(reader, "dimension")) {
                        return TryNormalizeWorksheetDimensionReference(reader.GetAttribute("ref"), out reference);
                    }

                    if (worksheetRows.IsWorksheetChildElement(reader, "sheetData")) {
                        return false;
                    }
                }
            } catch (XmlException) {
                return false;
            } catch (IOException) {
                return false;
            } catch (UnauthorizedAccessException) {
                return false;
            } catch (ObjectDisposedException) {
                return false;
            }

            return false;
        }

        /// <param name="reference">The range of all stored cells.</param>
        /// <param name="ct">Cancellation token observed while reading the worksheet.</param>
        /// <param name="content">Receives the rows whose cells hold more than a style, when the caller needs them.</param>
        private bool TryComputeUsedRangeReferenceFromXml(
            out string reference,
            CancellationToken ct = default,
            ExcelContentRows? content = null) {
            ct.ThrowIfCancellationRequested();
            reference = string.Empty;
            try {
                using var stream = OpenReaderWorksheetStream(ct);
                if (!TryPrepareWorksheetStream(stream)) {
                    return false;
                }

                using var reader = OpenWorksheetXmlReader(stream);
                var worksheetRows = new WorksheetXmlRowSelector();

                var bounds = new WorksheetRangeAccumulator();
                var coordinates = Volatile.Read(ref _implicitXmlRowIndexes) == null
                    ? new ImplicitXmlRowIndexBuilder() : null;

                while (reader.Read()) {
                    ct.ThrowIfCancellationRequested();
                    if (!worksheetRows.IsRowElement(reader)) {
                        continue;
                    }

                    int declaredRowIndex = bounds.BeginRow(ReadXmlReferenceAttribute(reader).Text);
                    if (declaredRowIndex > 0) content?.NoteStoredRow(declaredRowIndex, declaredRowIndex);
                    coordinates?.BeginRow(reader, declaredRowIndex);
                    if (reader.IsEmptyElement) {
                        coordinates?.EndRow();
                        continue;
                    }

                    int rowDepth = reader.Depth;
                    int firstContentColumn = 0, lastContentColumn = 0;
                    bool advanceReader = true;
                    while (advanceReader ? reader.Read() : !reader.EOF) {
                        ct.ThrowIfCancellationRequested();
                        advanceReader = true;
                        if (reader.NodeType == XmlNodeType.EndElement
                            && reader.Depth == rowDepth
                            && reader.LocalName == "row") {
                            break;
                        }

                        if (!SpreadsheetXmlContent.IsDirectChildElement(reader, rowDepth, "c")) {
                            continue;
                        }

                        ReadOnlySpan<char> cellReference = ReadXmlReferenceAttribute(reader).Text;
                        bounds.AddCell(cellReference);
                        if (reader.Depth == rowDepth + 1) coordinates?.AddCell(cellReference);

                        if (content != null) {
                            advanceReader = false;
                            if (SkipCellAndFindContent(reader)) {
                                int column = bounds.CellColumn;
                                if (firstContentColumn == 0 || column < firstContentColumn) firstContentColumn = column;
                                if (column > lastContentColumn) lastContentColumn = column;
                                content.NoteColumn(column);
                            }
                            continue;
                        }

                        if (!reader.IsEmptyElement) {
                            reader.Skip();
                            advanceReader = false;
                        }
                    }

                    bounds.EndRow();
                    if (declaredRowIndex <= 0 && bounds.LastRowOfCells > 0) content?.NoteStoredRow(bounds.FirstRowOfCells, bounds.LastRowOfCells);
                    if (lastContentColumn > 0) content!.Add(bounds.FirstRowOfCells, bounds.LastRowOfCells, firstContentColumn, lastContentColumn);
                    coordinates?.EndRow();
                    // Discovery alone should not retain a sparse coordinate map.
                    // A reader can build it lazily if it later needs those rows.
                    // Sequential sheets still publish the empty index, avoiding
                    // an otherwise redundant scan on the first omitted row.
                    if (coordinates != null && coordinates.Indexes.Count != 0) coordinates = null;
                }

                ct.ThrowIfCancellationRequested();
                if (coordinates != null) {
                    Interlocked.CompareExchange(ref _implicitXmlRowIndexes, coordinates.Indexes, null);
                }
                // A row or column past the worksheet's edge has no A1 range. The caller then leaves such cells out one by one.
                return bounds.TryGetReference(out reference) && ExcelA1.TryParseRange(reference, out _, out _, out _, out _);
            } catch (XmlException) {
                return false;
            } catch (IOException) {
                return false;
            } catch (UnauthorizedAccessException) {
                return false;
            } catch (ObjectDisposedException) {
                return false;
            }
        }

        private bool TryWorksheetCellsFitWithinRangeFromXml(
            string reference,
            CancellationToken ct = default) {
            ct.ThrowIfCancellationRequested();
            if (!ExcelA1.TryParseRange(reference, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)) {
                return false;
            }

            try {
                using var stream = OpenReaderWorksheetStream(ct);
                if (!TryPrepareWorksheetStream(stream)) {
                    return false;
                }

                using var reader = OpenWorksheetXmlReader(stream);
                var worksheetRows = new WorksheetXmlRowSelector();
                int nextRowIndex = 1;
                while (reader.Read()) {
                    ct.ThrowIfCancellationRequested();
                    if (!worksheetRows.IsRowElement(reader)) {
                        continue;
                    }

                    int rowIndex = ParsePositiveIntAttribute(ReadXmlReferenceAttribute(reader).Text);
                    bool hasExplicitRowIndex = rowIndex > 0;
                    if (!hasExplicitRowIndex) {
                        rowIndex = ResolveImplicitXmlRowIndex(reader, nextRowIndex, ct);
                    }

                    nextRowIndex = rowIndex + 1;
                    if (reader.IsEmptyElement) {
                        continue;
                    }

                    int rowDepth = reader.Depth;
                    int nextColumnIndex = 1;
                    bool advanceReader = true;
                    while (advanceReader ? reader.Read() : !reader.EOF) {
                        ct.ThrowIfCancellationRequested();
                        advanceReader = true;
                        if (reader.NodeType == XmlNodeType.EndElement
                            && reader.Depth == rowDepth
                            && reader.LocalName == "row") {
                            break;
                        }

                        if (!SpreadsheetXmlContent.IsDirectChildElement(reader, rowDepth, "c")) {
                            continue;
                        }

                        int cellRow = rowIndex;
                        int cellColumn = 0;
                        if (hasExplicitRowIndex) {
                            cellColumn = GetXmlCellColumnIndex(reader, ref nextColumnIndex);
                        } else if (ExcelA1.TryParseCellReferenceFast(ReadXmlReferenceAttribute(reader).Text, out int parsedRow, out int parsedColumn)) {
                            if (parsedRow > 0) {
                                cellRow = parsedRow;
                            }

                            cellColumn = parsedColumn;
                            nextColumnIndex = parsedColumn + 1;
                        }

                        if (cellColumn <= 0) {
                            cellColumn = nextColumnIndex;
                            nextColumnIndex = cellColumn + 1;
                        }

                        if (cellRow < firstRow || cellRow > lastRow || cellColumn < firstColumn || cellColumn > lastColumn) {
                            return false;
                        }

                        if (!reader.IsEmptyElement) {
                            reader.Skip();
                            advanceReader = false;
                        }
                    }
                }

                return true;
            } catch (XmlException) {
                return false;
            } catch (IOException) {
                return false;
            } catch (UnauthorizedAccessException) {
                return false;
            } catch (ObjectDisposedException) {
                return false;
            }
        }

        private bool TryGetTableBackedDimensionReference(
            string dimensionReference,
            out string reference,
            CancellationToken ct = default) {
            ct.ThrowIfCancellationRequested();
            reference = string.Empty;
            if (!ExcelA1.TryParseRange(dimensionReference, out int dimensionFirstRow, out int dimensionFirstColumn, out int dimensionLastRow, out int dimensionLastColumn)) {
                return false;
            }

            int minRow = int.MaxValue;
            int minColumn = int.MaxValue;
            int maxRow = 0;
            int maxColumn = 0;

            try {
                foreach (string? tableReference in ReadTableReferences(ct)) {
                    ct.ThrowIfCancellationRequested();
                    if (string.IsNullOrWhiteSpace(tableReference)
                        || !ExcelA1.TryParseRange(tableReference!, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)) {
                        return false;
                    }

                    if (firstRow < minRow) minRow = firstRow;
                    if (firstColumn < minColumn) minColumn = firstColumn;
                    if (lastRow > maxRow) maxRow = lastRow;
                    if (lastColumn > maxColumn) maxColumn = lastColumn;
                }
            } catch (XmlException) {
                return false;
            } catch (IOException) {
                return false;
            } catch (UnauthorizedAccessException) {
                return false;
            } catch (ObjectDisposedException) {
                return false;
            }

            if (maxRow <= 0
                || minRow != dimensionFirstRow
                || minColumn != dimensionFirstColumn
                || maxRow != dimensionLastRow
                || maxColumn != dimensionLastColumn) {
                return false;
            }

            reference = dimensionReference;
            return true;
        }

        /// <summary>
        /// The table-backed range needs at least one table, so a sheet without table parts can skip reading its
        /// dimension. When the parts cannot be listed, the table route runs as before and reports its own failure.
        /// </summary>
        private bool HasWorksheetTableParts() {
            try {
                if (_package != null) return _package.GetWorksheetTablePartNames(_worksheetPartName).Any();
                return !_hasLiveWorksheetPart || _worksheetPart.PartsOfKind(ExcelPartKind.Table).Any();
            } catch (Exception exception) when (exception is XmlException or IOException or UnauthorizedAccessException or ObjectDisposedException) {
                return true;
            }
        }

        /// <summary>True when the worksheet stream would be written from the loaded grid rather than read from the package.</summary>
        private bool IsLiveGridSnapshot() =>
            _hasLiveWorksheetPart
            && !(_partBufferReader != null && _partBufferReader.TryGetLength(_worksheetPartName, out long length) && length >= 0 && length <= int.MaxValue)
            && _worksheetPart.TryGetWorksheetGrid(out _);

        private IEnumerable<string?> ReadTableReferences(CancellationToken ct) {
            if (_package != null) {
                foreach (string name in _package.GetWorksheetTablePartNames(_worksheetPartName)) {
                    using Stream stream = _package.Parts.OpenPart(name, int.MaxValue, ct);
                    yield return TryGetTableReferenceXmlFast(stream, out string reference, ct) ? reference : null;
                }
            } else {
                foreach (ExcelPartRef tablePart in _worksheetPart.PartsOfKind(ExcelPartKind.Table)) {
                    using Stream stream = tablePart.OpenRead();
                    yield return TryGetTableReferenceXmlFast(stream, out string reference, ct) ? reference : tablePart.Root.Attribute("ref");
                }
            }
        }

        // Keep the editable worksheet type out of the package-only call site.
        [MethodImpl(MethodImplOptions.NoInlining)]
        private string ComputeLiveWorksheetDimension() {
            if (!_worksheetPart.TryGetWorksheetGrid(out ExcelWorksheetGrid grid)) return ComputePackageWorksheetDimension(_opt.CancellationToken);
            return ComputeLoadedDimension(grid);
        }

        private static string ComputeLoadedDimension(ExcelWorksheetGrid grid) {
            using Locking.ReadScope read = grid.EnterRead();
            return ExcelSheet.ComputeSheetDimensionReference(grid);
        }

        private string ComputePackageWorksheetDimension(CancellationToken ct, ExcelContentRows? content = null) {
            int minRow = int.MaxValue, minColumn = int.MaxValue, maxRow = 0, maxColumn = 0;
            int previousRow = 0;
            foreach (var row in WorksheetRoot.Child(SpreadsheetXml, "sheetData").Children(SpreadsheetXml, "row")) {
                ct.ThrowIfCancellationRequested();
                uint? declared = ReadDomUnsignedAttribute(row, "r");
                int rowIndex = declared.HasValue && (declared.Value < 1 || declared.Value > ExcelA1.MaxRows)
                    ? 0 : ResolveRowIndex(row, ref previousRow);
                if (rowIndex > 0) content?.NoteStoredRow(rowIndex, rowIndex);
                int ordinal = 0, nextColumn = 1;
                foreach (var cell in row.Children(SpreadsheetXml, "c")) {
                    ordinal++;
                    string? writtenReference = cell.Attribute("r");
                    int resolvedRow = rowIndex, resolvedColumn = 0;
                    if (ExcelA1.TryParseCellReferenceFast(writtenReference, out int parsedRow, out int parsedColumn)) {
                        if (parsedRow > 0) resolvedRow = parsedRow;
                        if (parsedColumn > 0) resolvedColumn = parsedColumn;
                    }
                    if (resolvedColumn <= 0) resolvedColumn = string.IsNullOrEmpty(writtenReference) ? nextColumn : ordinal;
                    nextColumn = resolvedColumn + 1;
                    if (resolvedRow < 1 || resolvedRow > ExcelA1.MaxRows || resolvedColumn < 1 || resolvedColumn > ExcelA1.MaxColumns) continue;
                    if (content != null && HoldsContent(cell)) content.Add(resolvedRow, resolvedRow, resolvedColumn, resolvedColumn);
                    minRow = Math.Min(minRow, resolvedRow);
                    minColumn = Math.Min(minColumn, resolvedColumn);
                    maxRow = Math.Max(maxRow, resolvedRow);
                    maxColumn = Math.Max(maxColumn, resolvedColumn);
                }
            }
            return maxRow > 0 && maxColumn > 0
                ? ExcelA1.CellReference(minRow, minColumn) + ":" + ExcelA1.CellReference(maxRow, maxColumn)
                : "A1:A1";
        }

        private static bool TryGetTableReferenceXmlFast(
            Stream stream,
            out string reference,
            CancellationToken ct = default) {
            ct.ThrowIfCancellationRequested();
            reference = string.Empty;
            try {
                using var reader = XmlReader.Create(stream, WorksheetXmlReaderSettings);
                reader.MoveToContent();
                ct.ThrowIfCancellationRequested();
                if (!SpreadsheetXmlContent.IsSpreadsheetElement(reader, "table")) return false;
                string? tableReference = reader.GetAttribute("ref");
                if (string.IsNullOrWhiteSpace(tableReference)) return false;
                reference = tableReference!;
                return true;
            } catch (XmlException) {
                return false;
            } catch (IOException) {
                return false;
            } catch (UnauthorizedAccessException) {
                return false;
            } catch (ObjectDisposedException) {
                return false;
            }
        }

        private static bool TryNormalizeWorksheetDimensionReference(string? rawReference, out string reference) {
            reference = string.Empty;
            if (string.IsNullOrWhiteSpace(rawReference)) {
                return false;
            }

            rawReference = rawReference!.Trim();
            if (rawReference.Equals("A1", StringComparison.OrdinalIgnoreCase)) {
                return false;
            }

            if (rawReference.IndexOf(':') >= 0) {
                if (!ExcelA1.TryParseRange(rawReference, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)
                    || firstRow <= 0
                    || firstColumn <= 0
                    || lastRow < firstRow
                    || lastColumn < firstColumn) {
                    return false;
                }

                reference = rawReference;
                return true;
            }

            if (!ExcelA1.TryParseCellReferenceFast(rawReference, out int row, out int column)
                || row <= 0
                || column <= 0) {
                return false;
            }

            reference = rawReference + ":" + rawReference;
            return true;
        }
        /// <summary>
        /// Reads a rectangular A1 range (e.g., "A1:C10") into a dense 2D array of typed values.
        /// </summary>
        public object?[,] ReadRange(string a1Range, OfficeIMO.Excel.ExcelExecutionMode? mode = null, CancellationToken ct = default) =>
            ReadRange(a1Range, mode, ct, stopAfterRange: true);

        // A range read stops at the first row past the range. A full-sheet read scans to the end so a later repeated row wins.
        internal object?[,] ReadRange(string a1Range, OfficeIMO.Excel.ExcelExecutionMode? mode, CancellationToken ct, bool stopAfterRange) {
            var (r1, c1, r2, c2) = ExcelA1.ParseRange(a1Range);
            if (r1 > r2 || c1 > c2) throw new ArgumentException($"Invalid range '{a1Range}'.");

            var height = r2 - r1 + 1;
            var width = c2 - c1 + 1;
            long cellCount = (long)height * width;
            if (_opt.MaxRangeCells <= 0) {
                throw new ArgumentOutOfRangeException(nameof(_opt.MaxRangeCells), "Maximum dense range cell count must be positive.");
            }

            if (cellCount > _opt.MaxRangeCells) {
                throw ExcelReadLimitFailure.Create(nameof(ExcelReaderOptions.MaxRangeCells), _opt.MaxRangeCells,
                    $"Range '{a1Range}' contains {cellCount.ToString(CultureInfo.InvariantCulture)} cells, exceeding the configured limit of {_opt.MaxRangeCells.ToString(CultureInfo.InvariantCulture)}.");
            }

            var result = new object?[height, width];

            var policy = _opt.Execution;
            var decided = mode ?? policy.Mode;
            int workload = checked((int)cellCount);
            bool automaticDecision = decided == OfficeIMO.Excel.ExcelExecutionMode.Auto;
            if (TryFillRangeUtf8Fast(result, r1, c1, r2, c2, ct)
                || TryFillRangeXmlFast(result, r1, c1, r2, c2, stopAfterRange, ct)) {
                policy.ReportDecision("ReadRange", workload, OfficeIMO.Excel.ExcelExecutionMode.Sequential);

                return result;
            }

            if (automaticDecision) {
                decided = policy.Decide("ReadRange", workload);
            } else {
                policy.ReportDecision("ReadRange", workload, decided);
            }

            if (decided == OfficeIMO.Excel.ExcelExecutionMode.Sequential) {
                FillRangeSequential(result, r1, c1, r2, c2, stopAfterRange, ct);
                return result;
            }

            var raw = SnapshotAndConvertRangeCells(r1, c1, r2, c2, "ReadRange", decided, ct, workload);

            foreach (var cell in raw) {
                var rr = cell.Row - r1;
                var cc = cell.Col - c1;
                if ((uint)rr < (uint)height && (uint)cc < (uint)width)
                    result[rr, cc] = cell.TypedValue;
            }

            return result;
        }
    }
}
