using OfficeIMO.Excel.Legacy;
using OfficeIMO.Excel.LegacyXls.Model;

namespace OfficeIMO.Excel.LegacyXls.Biff {
    internal sealed class BiffSharedFormulaImportState {
        private readonly LegacyXlsWorkbook _workbook;
        private readonly LegacyXlsWorksheet _sheet;
        private readonly IReadOnlyList<BiffExternSheetReference> _externSheets;
        private readonly IReadOnlyList<LegacyXlsExternalReference> _externalReferences;
        private readonly IReadOnlyList<string> _sheetNames;
        private readonly IReadOnlyList<BiffDefinedNameEntry> _definedNames;
        private readonly List<LegacyXlsFormulaTokenRecord> _formulaTokenRecords;
        private readonly List<XlsImportDiagnostic> _diagnostics;
        private readonly LegacyXlsImportOptions _options;
        private readonly Dictionary<SharedFormulaAnchor, SharedFormulaDefinition> _definitions = new();
        private readonly Dictionary<SharedFormulaAnchor, ArrayFormulaDefinition> _arrayDefinitions = new();
        private readonly Dictionary<SharedFormulaAnchor, List<PendingSharedFormulaCell>> _pendingCells = new();
        private readonly Biff5FormulaConverter? _biff5;
        private readonly Dictionary<SharedFormulaAnchor, DataTableRange> _dataTables = new();
        private readonly Dictionary<SharedFormulaAnchor, List<PendingSharedFormulaCell>> _pendingDataTableCells = new();
        private PendingSharedFormulaCell? _lastSharedFormulaCell;
        private PendingSharedFormulaCell? _lastDataTableCell;

        internal BiffSharedFormulaImportState(
            LegacyXlsWorkbook workbook,
            LegacyXlsWorksheet sheet,
            IReadOnlyList<BiffExternSheetReference> externSheets,
            IReadOnlyList<LegacyXlsExternalReference> externalReferences,
            IReadOnlyList<string> sheetNames,
            IReadOnlyList<BiffDefinedNameEntry> definedNames,
            List<LegacyXlsFormulaTokenRecord> formulaTokenRecords,
            List<XlsImportDiagnostic> diagnostics,
            LegacyXlsImportOptions options,
            Biff5FormulaConverter? biff5) {
            _workbook = workbook;
            _sheet = sheet;
            _biff5 = biff5;
            _externSheets = externSheets;
            _externalReferences = externalReferences;
            _sheetNames = sheetNames;
            _definedNames = definedNames;
            _formulaTokenRecords = formulaTokenRecords;
            _diagnostics = diagnostics;
            _options = options;
        }

        /// <summary>Gives the shared formula reader BIFF8 tokens, whichever BIFF version the workbook has.</summary>
        internal byte[] ToBiff8(byte[] payload, int parsedFormulaOffset, int row, int column) =>
            _biff5 == null ? payload : _biff5.Convert(payload, parsedFormulaOffset, row, column);

        internal static bool TryReadFormulaReference(byte[] formulaPayload, int parsedFormulaOffset, out BiffSharedFormulaReference reference) {
            reference = default;
            if (parsedFormulaOffset + 7 > formulaPayload.Length) {
                return false;
            }

            ushort expressionLength = BiffRecordReader.ReadUInt16(formulaPayload, parsedFormulaOffset);
            // PtgExp points at a shared or array formula, PtgTbl at a data table.
            byte token = formulaPayload[parsedFormulaOffset + 2];
            if (expressionLength != 5 || token is not (0x01 or 0x02)) {
                return false;
            }

            reference = new BiffSharedFormulaReference(
                BiffRecordReader.ReadUInt16(formulaPayload, parsedFormulaOffset + 3),
                BiffRecordReader.ReadUInt16(formulaPayload, parsedFormulaOffset + 5),
                isDataTable: token == 0x02);
            return true;
        }

        internal void RegisterFormulaCell(int row, int column, BiffSharedFormulaReference? reference, int recordOffset) {
            _lastSharedFormulaCell = null;
            _lastDataTableCell = null;
            if (reference == null) {
                return;
            }

            var pendingCell = new PendingSharedFormulaCell(row, column, reference.Value.Anchor, recordOffset);
            if (reference.Value.IsDataTable) {
                _lastDataTableCell = pendingCell;
                if (!_dataTables.TryGetValue(reference.Value.Anchor, out DataTableRange range) || !range.Contains(pendingCell)) {
                    AddPending(_pendingDataTableCells, pendingCell);
                }

                return;
            }

            _lastSharedFormulaCell = pendingCell;
            if (_definitions.TryGetValue(reference.Value.Anchor, out SharedFormulaDefinition definition)) {
                ResolveCell(pendingCell, definition);
                return;
            }

            if (_arrayDefinitions.TryGetValue(reference.Value.Anchor, out ArrayFormulaDefinition arrayDefinition)
                && arrayDefinition.Contains(row - 1, column - 1)) {
                ResolveArrayCell(pendingCell, arrayDefinition);
                return;
            }

            AddPending(_pendingCells, pendingCell);
        }

        private static void AddPending(Dictionary<SharedFormulaAnchor, List<PendingSharedFormulaCell>> pending, PendingSharedFormulaCell cell) {
            if (!pending.TryGetValue(cell.Anchor, out List<PendingSharedFormulaCell>? cells)) {
                pending.Add(cell.Anchor, cells = new List<PendingSharedFormulaCell>());
            }

            cells.Add(cell);
        }

        /// <summary>Removes and returns the waiting cells of an anchor that a definition covers, last one first.</summary>
        private static List<PendingSharedFormulaCell> TakePending(
            Dictionary<SharedFormulaAnchor, List<PendingSharedFormulaCell>> pending,
            SharedFormulaAnchor anchor,
            Predicate<PendingSharedFormulaCell> covers) {
            if (!pending.TryGetValue(anchor, out List<PendingSharedFormulaCell>? cells)) return new List<PendingSharedFormulaCell>();
            List<PendingSharedFormulaCell> taken = cells.FindAll(covers);
            taken.Reverse();
            if (taken.Count == cells.Count) pending.Remove(anchor);
            else if (taken.Count != 0) cells.RemoveAll(covers);
            return taken;
        }

        /// <summary>Reads the Table record that follows the first cell of a data table.</summary>
        internal bool TryReadDataTable(byte[] payload) {
            PendingSharedFormulaCell? lastDataTableCell = _lastDataTableCell;
            _lastDataTableCell = null;
            if (payload.Length < 16 || lastDataTableCell == null) {
                return false;
            }

            var range = new DataTableRange(
                BiffRecordReader.ReadUInt16(payload, 0),
                BiffRecordReader.ReadUInt16(payload, 2),
                payload[4],
                payload[5]);
            if (!range.Contains(lastDataTableCell.Value)) {
                return false;
            }

            ushort flags = BiffRecordReader.ReadUInt16(payload, 6);
            bool twoInputs = (flags & 0x0008) != 0;
            string? input1 = ReadInputCell(payload, 8, deleted: (flags & 0x0010) != 0);
            string? input2 = twoInputs ? ReadInputCell(payload, 12, deleted: (flags & 0x0020) != 0) : null;
            _dataTables[lastDataTableCell.Value.Anchor] = range;
            TakePending(_pendingDataTableCells, lastDataTableCell.Value.Anchor, range.Contains);
            _sheet.AddDataTable(new LegacyXlsDataTable(
                ExcelA1.CellReference(range.FirstRow + 1, range.FirstColumn + 1) + ":" + ExcelA1.CellReference(range.LastRow + 1, range.LastColumn + 1),
                range.FirstRow + 1,
                range.FirstColumn + 1,
                alwaysCalculate: (flags & 0x0001) != 0,
                twoInputs,
                rowInput: (flags & 0x0004) != 0,
                input1,
                input2));
            return true;
        }

        private string? ReadInputCell(byte[] payload, int offset, bool deleted) {
            ushort row = BiffRecordReader.ReadUInt16(payload, offset);
            ushort column = BiffRecordReader.ReadUInt16(payload, offset + 2);
            // Excel 5.0/95 has no deleted flags and marks a deleted input cell with row -1. In BIFF8 that value is row 65536.
            return deleted || (_biff5 != null && row == ushort.MaxValue) || column > byte.MaxValue ? null : ExcelA1.CellReference(row + 1, column + 1);
        }

        internal bool TryReadDefinition(byte[] payload, int recordOffset) {
            PendingSharedFormulaCell? lastSharedFormulaCell = _lastSharedFormulaCell;
            _lastSharedFormulaCell = null;
            if (payload.Length < 10 || lastSharedFormulaCell == null) {
                return false;
            }

            ushort firstRow = BiffRecordReader.ReadUInt16(payload, 0);
            ushort lastRow = BiffRecordReader.ReadUInt16(payload, 2);
            ushort firstColumn = payload[4];
            ushort lastColumn = payload[5];
            ushort expressionLength = BiffRecordReader.ReadUInt16(payload, 8);
            if (lastRow < firstRow
                || lastColumn < firstColumn
                || expressionLength == 0
                || 10 + expressionLength > payload.Length) {
                return false;
            }

            PendingSharedFormulaCell anchorCell = lastSharedFormulaCell.Value;
            if (!ContainsCell(firstRow, lastRow, firstColumn, lastColumn, anchorCell.Row - 1, anchorCell.Column - 1)) {
                return false;
            }

            byte[] formulaPayload = new byte[checked(2 + expressionLength)];
            Buffer.BlockCopy(payload, 8, formulaPayload, 0, formulaPayload.Length);
            BiffFormulaTokenScanner.ScanLengthPrefixed(
                ToBiff8(formulaPayload, 0, anchorCell.Row - 1, anchorCell.Column - 1),
                0,
                "SharedFormula",
                _sheet.Name,
                ExcelA1.ColumnIndexToLetters(anchorCell.Column) + anchorCell.Row.ToString(System.Globalization.CultureInfo.InvariantCulture),
                recordOffset,
                (ushort)BiffRecordType.ShrFmla,
                _formulaTokenRecords);
            var definition = new SharedFormulaDefinition(
                anchorCell.Anchor,
                firstRow,
                lastRow,
                firstColumn,
                lastColumn,
                formulaPayload,
                recordOffset);
            _definitions[anchorCell.Anchor] = definition;
            ResolvePendingCells(definition);
            return true;
        }

        internal bool TryConsumeArrayFormula(byte[] payload, int recordOffset) {
            PendingSharedFormulaCell? lastSharedFormulaCell = _lastSharedFormulaCell;
            if (payload.Length < 6 || lastSharedFormulaCell == null) {
                return false;
            }

            ushort firstRow = BiffRecordReader.ReadUInt16(payload, 0);
            ushort lastRow = BiffRecordReader.ReadUInt16(payload, 2);
            ushort firstColumn = payload[4];
            ushort lastColumn = payload[5];
            ushort optionFlags = payload.Length >= 8 ? BiffRecordReader.ReadUInt16(payload, 6) : (ushort)0;
            if (lastRow < firstRow
                || lastColumn < firstColumn
                || !ContainsCell(firstRow, lastRow, firstColumn, lastColumn, lastSharedFormulaCell.Value.Row - 1, lastSharedFormulaCell.Value.Column - 1)) {
                return false;
            }

            SharedFormulaAnchor anchor = lastSharedFormulaCell.Value.Anchor;
            _lastSharedFormulaCell = null;
            List<PendingSharedFormulaCell> matchingCells = TakePending(_pendingCells, anchor,
                cell => ContainsCell(firstRow, lastRow, firstColumn, lastColumn, cell.Row - 1, cell.Column - 1));

            bool formulaTextProjected = false;
            int formulaTokenByteCount = 0;
            int formulaExtraByteCount = 0;
            byte[]? formulaPayloadForDefinition = null;
            if (matchingCells.Count > 0
                && TryCreateArrayFormulaPayload(payload, out byte[] formulaPayload, out formulaTokenByteCount, out formulaExtraByteCount)) {
                PendingSharedFormulaCell formulaCell = lastSharedFormulaCell.Value;
                formulaPayload = ToBiff8(formulaPayload, 0, formulaCell.Row - 1, formulaCell.Column - 1);
                formulaPayloadForDefinition = formulaPayload;
                string cellReference = ExcelA1.ColumnIndexToLetters(formulaCell.Column) + formulaCell.Row.ToString(System.Globalization.CultureInfo.InvariantCulture);
                BiffFormulaTokenScanner.ScanLengthPrefixed(
                    formulaPayload,
                    0,
                    "ArrayFormula",
                    _sheet.Name,
                    cellReference,
                    recordOffset,
                    (ushort)BiffRecordType.Array,
                    _formulaTokenRecords);

                if (BiffFormulaTextReader.TryRead(
                    formulaPayload,
                    0,
                    formulaCell.Row - 1,
                    formulaCell.Column - 1,
                    _externSheets,
                    _externalReferences,
                    _sheetNames,
                    _definedNames,
                    out string? formulaText,
                    out BiffFormulaReadFailure? failure)) {
                    if (!string.IsNullOrWhiteSpace(formulaText)) {
                        foreach (PendingSharedFormulaCell cell in matchingCells) {
                            formulaTextProjected |= _sheet.TryReplaceFormulaText(cell.Row, cell.Column, formulaText!);
                        }
                    }
                } else if (_options.ReportUnsupportedContent) {
                    string failureDescription = failure == null ? "Unsupported array formula tokens" : failure.Description;
                    _diagnostics.Add(new XlsImportDiagnostic(
                        OfficeDiagnosticSeverity.Information,
                        "xls-biff-formula-tokens-unsupported",
                        $"{failureDescription} Array formula at {cellReference} was imported from its cached result.",
                        sheetName: _sheet.Name,
                        recordOffset: recordOffset,
                        recordType: (ushort)BiffRecordType.Array,
                        detailCode: failure?.DetailCode,
                        formulaContext: "ArrayFormula",
                        formulaToken: failure?.Token,
                        formulaTokenName: failure?.TokenName,
                        formulaTokenOffset: failure?.TokenOffset));
                }
            }

            if (formulaPayloadForDefinition != null) {
                var arrayFormulaRecord = new LegacyXlsArrayFormulaRecord(
                    firstRow + 1,
                    firstColumn + 1,
                    lastRow + 1,
                    lastColumn + 1,
                    optionFlags,
                    formulaTokenByteCount,
                    formulaExtraByteCount,
                    matchingCells.Count,
                    formulaTextProjected,
                    recordOffset,
                    (ushort)BiffRecordType.Array,
                    payload.Length);
                var definition = new ArrayFormulaDefinition(
                    anchor,
                    firstRow,
                    lastRow,
                    firstColumn,
                    lastColumn,
                    formulaPayloadForDefinition,
                    recordOffset,
                    arrayFormulaRecord);
                _arrayDefinitions[anchor] = definition;
                ResolvePendingArrayCells(definition);
                _sheet.AddArrayFormulaRecord(arrayFormulaRecord);
            } else {
                _sheet.AddArrayFormulaRecord(new LegacyXlsArrayFormulaRecord(
                    firstRow + 1,
                    firstColumn + 1,
                    lastRow + 1,
                    lastColumn + 1,
                    optionFlags,
                    formulaTokenByteCount,
                    formulaExtraByteCount,
                    matchingCells.Count,
                    formulaTextProjected,
                    recordOffset,
                    (ushort)BiffRecordType.Array,
                    payload.Length));
            }
            return true;
        }

        internal void AddUnresolvedDiagnostics() {
            if (!_options.ReportUnsupportedContent) {
                return;
            }

            foreach (PendingSharedFormulaCell cell in _pendingDataTableCells.Values.SelectMany(static cells => cells).OrderBy(static cell => cell.RecordOffset)) {
                _diagnostics.Add(new XlsImportDiagnostic(
                    OfficeDiagnosticSeverity.Information,
                    "xls-biff-formula-tokens-unsupported",
                    $"The data table of {ExcelA1.CellReference(cell.Row, cell.Column)} was not found; the cached result was imported without the table.",
                    sheetName: _sheet.Name,
                    recordOffset: cell.RecordOffset,
                    recordType: (ushort)BiffRecordType.Formula,
                    detailCode: "FormulaDataTableUnresolved",
                    formulaContext: "CellFormula",
                    formulaToken: 0x02));
            }

            foreach (PendingSharedFormulaCell cell in _pendingCells.Values.SelectMany(static cells => cells).OrderBy(static cell => cell.RecordOffset)) {
                if (_definitions.ContainsKey(cell.Anchor)) {
                    continue;
                }

                _diagnostics.Add(new XlsImportDiagnostic(
                    OfficeDiagnosticSeverity.Information,
                    "xls-biff-formula-shared-unresolved",
                    $"Shared formula for {ExcelA1.ColumnIndexToLetters(cell.Column)}{cell.Row} was not found; the cached result was imported without formula text.",
                    sheetName: _sheet.Name,
                    recordOffset: cell.RecordOffset,
                    recordType: (ushort)BiffRecordType.Formula,
                    detailCode: "FormulaSharedFormulaUnresolved"));
            }
        }

        private void ResolvePendingCells(SharedFormulaDefinition definition) {
            foreach (PendingSharedFormulaCell cell in TakePending(_pendingCells, definition.Anchor,
                cell => definition.Contains(cell.Row - 1, cell.Column - 1))) {
                ResolveCell(cell, definition);
            }
        }

        private void ResolvePendingArrayCells(ArrayFormulaDefinition definition) {
            foreach (PendingSharedFormulaCell cell in TakePending(_pendingCells, definition.Anchor,
                cell => definition.Contains(cell.Row - 1, cell.Column - 1))) {
                ResolveArrayCell(cell, definition);
            }
        }

        private void ResolveCell(PendingSharedFormulaCell cell, SharedFormulaDefinition definition) {
            if (!definition.Contains(cell.Row - 1, cell.Column - 1)
                || !_workbook.TryExpandText(definition.FormulaPayload.Length)) {
                return;
            }

            if (BiffFormulaTextReader.TryRead(
                ToBiff8(definition.FormulaPayload, 0, cell.Row - 1, cell.Column - 1),
                0,
                cell.Row - 1,
                cell.Column - 1,
                _externSheets,
                _externalReferences,
                _sheetNames,
                _definedNames,
                out string? formulaText,
                out BiffFormulaReadFailure? failure)) {
                if (!string.IsNullOrWhiteSpace(formulaText) && _workbook.TryExpandText(formulaText!.Length)) {
                    _sheet.TryReplaceFormulaText(cell.Row, cell.Column, formulaText!);
                }

                return;
            }

            if (!_options.ReportUnsupportedContent) {
                return;
            }

            string failureDescription = failure == null ? "Unsupported shared formula tokens" : failure.Description;
            _diagnostics.Add(new XlsImportDiagnostic(
                OfficeDiagnosticSeverity.Information,
                "xls-biff-formula-tokens-unsupported",
                $"{failureDescription} Shared formula at {ExcelA1.ColumnIndexToLetters(cell.Column)}{cell.Row} was imported from its cached result.",
                sheetName: _sheet.Name,
                recordOffset: definition.RecordOffset,
                recordType: (ushort)BiffRecordType.ShrFmla,
                detailCode: failure?.DetailCode,
                formulaContext: "SharedFormula",
                formulaToken: failure?.Token,
                formulaTokenName: failure?.TokenName,
                formulaTokenOffset: failure?.TokenOffset));
        }

        private void ResolveArrayCell(PendingSharedFormulaCell cell, ArrayFormulaDefinition definition) {
            if (!definition.Contains(cell.Row - 1, cell.Column - 1)) {
                return;
            }

            if (!_workbook.TryExpandText(definition.FormulaPayload.Length)) {
                definition.ArrayFormulaRecord?.AddMatchedFormulaCell(false);
                return;
            }

            bool formulaTextProjected = false;
            if (BiffFormulaTextReader.TryRead(
                definition.FormulaPayload,
                0,
                cell.Row - 1,
                cell.Column - 1,
                _externSheets,
                _externalReferences,
                _sheetNames,
                _definedNames,
                out string? formulaText,
                out BiffFormulaReadFailure? failure)) {
                if (!string.IsNullOrWhiteSpace(formulaText) && _workbook.TryExpandText(formulaText!.Length)) {
                    formulaTextProjected = _sheet.TryReplaceFormulaText(cell.Row, cell.Column, formulaText!);
                }

                definition.ArrayFormulaRecord?.AddMatchedFormulaCell(formulaTextProjected);
                return;
            }

            definition.ArrayFormulaRecord?.AddMatchedFormulaCell(formulaTextProjected);

            if (!_options.ReportUnsupportedContent) {
                return;
            }

            string failureDescription = failure == null ? "Unsupported array formula tokens" : failure.Description;
            _diagnostics.Add(new XlsImportDiagnostic(
                OfficeDiagnosticSeverity.Information,
                "xls-biff-formula-tokens-unsupported",
                $"{failureDescription} Array formula at {ExcelA1.ColumnIndexToLetters(cell.Column)}{cell.Row} was imported from its cached result.",
                sheetName: _sheet.Name,
                recordOffset: definition.RecordOffset,
                recordType: (ushort)BiffRecordType.Array,
                detailCode: failure?.DetailCode,
                formulaContext: "ArrayFormula",
                formulaToken: failure?.Token,
                formulaTokenName: failure?.TokenName,
                formulaTokenOffset: failure?.TokenOffset));
        }

        private static bool ContainsCell(ushort firstRow, ushort lastRow, ushort firstColumn, ushort lastColumn, int row, int column) {
            return row >= firstRow && row <= lastRow && column >= firstColumn && column <= lastColumn;
        }

        private static bool TryCreateArrayFormulaPayload(
            byte[] payload,
            out byte[] formulaPayload,
            out int formulaTokenByteCount,
            out int formulaExtraByteCount) {
            formulaPayload = Array.Empty<byte>();
            formulaTokenByteCount = 0;
            formulaExtraByteCount = 0;
            if (payload.Length < 14) {
                return false;
            }

            ushort expressionLength = BiffRecordReader.ReadUInt16(payload, 12);
            if (expressionLength == 0 || 14 + expressionLength > payload.Length) {
                return false;
            }

            formulaTokenByteCount = expressionLength;
            formulaExtraByteCount = payload.Length - 14 - expressionLength;
            formulaPayload = new byte[payload.Length - 12];
            Buffer.BlockCopy(payload, 12, formulaPayload, 0, formulaPayload.Length);
            return true;
        }

        private readonly struct SharedFormulaDefinition {
            internal SharedFormulaDefinition(
                SharedFormulaAnchor anchor,
                ushort firstRow,
                ushort lastRow,
                ushort firstColumn,
                ushort lastColumn,
                byte[] formulaPayload,
                int recordOffset) {
                Anchor = anchor;
                FirstRow = firstRow;
                LastRow = lastRow;
                FirstColumn = firstColumn;
                LastColumn = lastColumn;
                FormulaPayload = formulaPayload;
                RecordOffset = recordOffset;
            }

            internal SharedFormulaAnchor Anchor { get; }

            internal ushort FirstRow { get; }

            internal ushort LastRow { get; }

            internal ushort FirstColumn { get; }

            internal ushort LastColumn { get; }

            internal byte[] FormulaPayload { get; }

            internal int RecordOffset { get; }

            internal bool Contains(int row, int column) {
                return ContainsCell(FirstRow, LastRow, FirstColumn, LastColumn, row, column);
            }
        }

        private readonly struct ArrayFormulaDefinition {
            internal ArrayFormulaDefinition(
                SharedFormulaAnchor anchor,
                ushort firstRow,
                ushort lastRow,
                ushort firstColumn,
                ushort lastColumn,
                byte[] formulaPayload,
                int recordOffset,
                LegacyXlsArrayFormulaRecord? arrayFormulaRecord = null) {
                Anchor = anchor;
                FirstRow = firstRow;
                LastRow = lastRow;
                FirstColumn = firstColumn;
                LastColumn = lastColumn;
                FormulaPayload = formulaPayload;
                RecordOffset = recordOffset;
                ArrayFormulaRecord = arrayFormulaRecord;
            }

            internal SharedFormulaAnchor Anchor { get; }

            internal ushort FirstRow { get; }

            internal ushort LastRow { get; }

            internal ushort FirstColumn { get; }

            internal ushort LastColumn { get; }

            internal byte[] FormulaPayload { get; }

            internal int RecordOffset { get; }

            internal LegacyXlsArrayFormulaRecord? ArrayFormulaRecord { get; }

            internal bool Contains(int row, int column) {
                return ContainsCell(FirstRow, LastRow, FirstColumn, LastColumn, row, column);
            }
        }

        private readonly struct DataTableRange {
            internal DataTableRange(ushort firstRow, ushort lastRow, byte firstColumn, byte lastColumn) {
                FirstRow = firstRow;
                LastRow = lastRow;
                FirstColumn = firstColumn;
                LastColumn = lastColumn;
            }

            internal ushort FirstRow { get; }

            internal ushort LastRow { get; }

            internal byte FirstColumn { get; }

            internal byte LastColumn { get; }

            internal bool Contains(PendingSharedFormulaCell cell) =>
                ContainsCell(FirstRow, LastRow, FirstColumn, LastColumn, cell.Row - 1, cell.Column - 1);
        }

        private readonly struct PendingSharedFormulaCell {
            internal PendingSharedFormulaCell(int row, int column, SharedFormulaAnchor anchor, int recordOffset) {
                Row = row;
                Column = column;
                Anchor = anchor;
                RecordOffset = recordOffset;
            }

            internal int Row { get; }

            internal int Column { get; }

            internal SharedFormulaAnchor Anchor { get; }

            internal int RecordOffset { get; }
        }
    }

    internal readonly struct BiffSharedFormulaReference {
        internal BiffSharedFormulaReference(ushort anchorRow, ushort anchorColumn, bool isDataTable) {
            Anchor = new SharedFormulaAnchor(anchorRow, anchorColumn);
            IsDataTable = isDataTable;
        }

        internal bool IsDataTable { get; }

        internal SharedFormulaAnchor Anchor { get; }
    }

    internal readonly struct SharedFormulaAnchor : IEquatable<SharedFormulaAnchor> {
        internal SharedFormulaAnchor(ushort row, ushort column) {
            Row = row;
            Column = column;
        }

        internal ushort Row { get; }

        internal ushort Column { get; }

        public bool Equals(SharedFormulaAnchor other) {
            return Row == other.Row && Column == other.Column;
        }

        public override bool Equals(object? obj) {
            return obj is SharedFormulaAnchor other && Equals(other);
        }

        public override int GetHashCode() {
            unchecked {
                return (Row * 397) ^ Column;
            }
        }
    }
}
