using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {

        // Core implementation: single source of truth (no locks here)
        private void CellValueCore(int row, int column, object? value) {
            MaterializeDeferredDataSetImportIfNeeded();
            CellValueCoreNoMaterialize(row, column, value);
        }

        private bool TrySetPendingDirectCellValue(int row, int column, object? value)
            => TrySetPendingDirectCell(row, column, ExcelBufferedCell.FromValue(value));

        // Only worksheet settings whose XML the direct writers carry unchanged may precede
        // the first buffered cell; the rest depend on styles or parts those writers replace.
        private bool CanStartCellValueBuffer() {
            ExcelPartRef part = ExcelPartRef.WorksheetForMetadata(this);
            if (part.Drawings.Exists || part.FirstPartOfKind(ExcelPartKind.Table).Exists) return false;

            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            foreach (OfficeXmlNode child in WorksheetMetadataRoot.Children()) {
                if (child.NamespaceId != spreadsheet) return false;
                switch (child.LocalName) {
                    case "sheetData":
                        // A formatted row gives its format to the cells written into it, which the buffer does not carry.
                        if (GetOrCreateSheetData().Rows.Any(row => RowHasCells(row) || HasRowFormat(row))) return false;
                        break;
                    case "cols":
                        foreach (OfficeXmlNode column in child.Children(spreadsheet, "col")) {
                            if (column.Attribute("style") != null) return false;
                        }
                        break;
                    case "sheetViews":
                    case "sheetFormatPr":
                    case "conditionalFormatting":
                    case "dimension":
                    case "mergeCells":
                    case "hyperlinks":
                    case "legacyDrawing":
                    case "autoFilter":
                    case "pageMargins":
                        break;
                    default:
                        return false;
                }
            }

            return true;
        }

        private static bool HasRowFormat(ExcelGridRow row) => row.CustomFormat == true && row.StyleIndex != null;

        // Every written cell passes the methods below, so they are compiled optimized from the first call.
#if NETCOREAPP3_0_OR_GREATER
        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveOptimization)]
#endif
        private bool TrySetPendingDirectCell(int row, int column, in ExcelBufferedCell cell) {
            if (_isBatchOperation || Locking.IsNoLock) return TryAppendPendingDirectCell(row, column, cell) || TrySetPendingDirectCellLocked(row, column, cell);
            ExcelDocumentLock lck = _excelDocument.EnsureLock();
            if (lck.TryEnterOwnerAppend()) {
                bool appended;
                try {
                    // Marking the package as changed can enter the lock, so the first change goes the long way.
                    appended = _excelDocument.IsPackageDirty && TryAppendPendingDirectCell(row, column, cell);
                } finally {
                    lck.ExitOwnerAppend();
                }
                if (appended) return true;
            }
            if (lck.IsWriteLockHeld) return TryAppendPendingDirectCell(row, column, cell) || TrySetPendingDirectCellLocked(row, column, cell);
            lck.EnterWriteLock();
            try {
                return TryAppendPendingDirectCell(row, column, cell) || TrySetPendingDirectCellLocked(row, column, cell);
            } finally {
                lck.ExitWriteLock();
            }
        }

        private bool CanAcceptPendingDirectCell()
            => EnablePendingDirectCellValueBuffer
               && !_materializingPendingCellValueDirectSaveBuffer
               && !_disablePendingCellValueDirectSaveBuffer
               && !_excelDocument.HasDeferredDirectDataSetImport
               && !_excelDocument.HasDirectDataSetFastSaveState
               && (_pendingCellValueDirectSaveBuffer != null || (!_hasCellValueDomWrites && CanStartCellValueBuffer()));

#if NETCOREAPP3_0_OR_GREATER
        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveOptimization)]
#endif
        private bool TrySetPendingDirectCellLocked(int row, int column, in ExcelBufferedCell cell) {
            using var preserveFastSaveState = _excelDocument.PreserveDirectDataSetFastSaveStateForExternalCellMutation(this, row, column);
            if (TryGetTableHeader(row, column, out OfficeXmlNode table, out int headerIndex)) {
                MaterializeDeferredDataSetImportIfNeeded();
                SetTableHeaderValue(table, headerIndex, cell.ToValue());
                return true;
            }
            if (cell.Reference is DateTimeOffset textDateTimeOffset && WritesDateTimeOffsetAsText) {
                return TrySetPendingDirectCellLocked(row, column, ExcelBufferedCell.Text(CoerceValueHelper.FormatDateTimeOffsetText(textDateTimeOffset)));
            }

            if (!CanAcceptPendingDirectCell()) return false;
            if (cell.Reference is DateTimeOffset dateTimeOffset) {
                SetConvertedDateTimeOffset(row, column, dateTimeOffset);
                return true;
            }

            return CanBufferDirectCell(cell) && TrySetPendingDirectCellCore(row, column, cell);
        }

        // The conversion is the caller's code: it may read, write or save this sheet, which changes the buffer or ends it.
        // So it runs once, before the buffer is looked at, and its result goes to wherever the cells are afterwards.
        private void SetConvertedDateTimeOffset(int row, int column, DateTimeOffset value) {
            EnsureDynamicArrayCellWritable(row, column);
            if (TryPrepareDateTimeOffsetPendingDirectCellValue(value, out DateTime converted)
                && CanAcceptPendingDirectCell()
                && TrySetPendingDirectCellCore(row, column, ExcelBufferedCell.DateTimeCell(converted))) {
                return;
            }

            MaterializeDeferredDataSetImportKeepingPendingCells();
            MaterializePendingDirectCellValues();
            CellDateTimeOffsetValueCore(row, column, value, converted);
        }

        private bool TrySetPendingDirectCellFormula(int row, int column, string formula) {
            if (HasCellValueWriteAccess) {
                return TrySetPendingDirectCellFormulaLocked(row, column, formula);
            }

            var lck = _excelDocument.EnsureLock();
            lck.EnterWriteLock();
            try {
                return TrySetPendingDirectCellFormulaLocked(row, column, formula);
            } finally {
                lck.ExitWriteLock();
            }
        }

        private bool TrySetPendingDirectCellFormulaLocked(int row, int column, string formula) {
            using var preserveFastSaveState = _excelDocument.PreserveDirectDataSetFastSaveStateForExternalCellMutation(this, row, column);
            EnsureCellPayloadWritable(row, column);
            if (!EnablePendingDirectCellValueBuffer
                || _materializingPendingCellValueDirectSaveBuffer
                || _excelDocument.HasDeferredDirectDataSetImport
                || _excelDocument.HasDirectDataSetFastSaveState
                || (_pendingCellValueDirectSaveBuffer == null && _hasCellValueDomWrites)
                || (_pendingCellValueDirectSaveBuffer == null && !CanStartCellValueBuffer())) {
                return false;
            }

            // A formula that uses another workbook takes the cell route, which keeps its link in use when the save drops
            // links no formula uses.
            if (ExcelDocument.UsesAnotherWorkbook(formula)) return false;
            string stored = Utilities.ExcelSanitizer.SanitizeFormula(formula, qualifyArrayFunctions: true, definedName: DefinedNameText);
            return TrySetPendingDirectCellCore(row, column, ExcelBufferedCell.Formula(stored));
        }

        /// <summary>
        /// Adds a plain value after the last buffered cell when nothing the full checks look at can apply: no table, dynamic
        /// array or pending edit on the sheet, and no cell the worksheet mirrors. False leaves the cell to those checks.
        /// </summary>
#if NETCOREAPP3_0_OR_GREATER
        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveOptimization)]
#endif
        private bool TryAppendPendingDirectCell(int row, int column, in ExcelBufferedCell cell) {
            if (_pendingCellValueDirectSaveBuffer is not { } buffer
                || cell.Kind is not (ExcelBufferedCellKind.Text or ExcelBufferedCellKind.Number or ExcelBufferedCellKind.Int32
                    or ExcelBufferedCellKind.Int64 or ExcelBufferedCellKind.DateTime or ExcelBufferedCellKind.Boolean)
                || !buffer.CanAdd(row, column)
                || buffer.CellCount < PendingDirectCellValueMinimumCellCount
                || MirrorPendingDirectCellValueBufferToWorksheet
                || _pendingCellValueDirectSaveThreadId != Environment.CurrentManagedThreadId
                || _materializingPendingCellValueDirectSaveBuffer
                || _disablePendingCellValueDirectSaveBuffer
                || _excelDocument.HasPendingEditsOrDirectSaveState
                || !IsKnownWithoutTablesOrDynamicArrays()
                || cell.HasLineBreak
                || !CanBufferDirectCell(cell)) {
                return false;
            }

            buffer.Add(row, column, cell);
            _excelDocument.MarkFormulaInputMutation();
            if (!_excelDocument.IsPackageDirty) _excelDocument.MarkPackageDirty();
            return true;
        }

        // Every written cell passes this, so it is compiled optimized from the first call.
#if NETCOREAPP3_0_OR_GREATER
        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveOptimization)]
#endif
        private bool TrySetPendingDirectCellCore(int row, int column, in ExcelBufferedCell cell) {
            EnsureDynamicArrayCellWritable(row, column);
            int currentThreadId = Environment.CurrentManagedThreadId;
            // The document lists the sheet for as long as it has a buffer.
            if (_pendingCellValueDirectSaveBuffer == null) {
                if (!_excelDocument.TryReservePendingDirectCellValueSheet(this)) return false;
                _pendingCellValueDirectSaveThreadId = currentThreadId;
            } else if (_pendingCellValueDirectSaveThreadId != currentThreadId) {
                _disablePendingCellValueDirectSaveBuffer = true;
                MaterializePendingDirectCellValues();
                return false;
            }

            var buffer = _pendingCellValueDirectSaveBuffer ??= _excelDocument.TrackPooledCells(new ExcelCellValueBuffer());
            bool appends = buffer.CanAdd(row, column);
            int existingCell = appends ? -1 : buffer.FindCell(row, column);
            // A cell the worksheet holds on its own, such as an array formula set between buffered cells, is edited there.
            if (!appends && (HasTableDefinitions
                || (existingCell < 0
                    ? !buffer.CanAddLate(row, column) || TryGetExistingCell(row, column) != null
                    : FormulaWouldReplaceCachedValue(buffer.GetCell(existingCell), cell)))) {
                MaterializePendingDirectCellValues();
                return false;
            }

            if (appends) {
                buffer.Add(row, column, cell);
                if (cell.HasLineBreak) {
                    SetBufferedAutomaticStyle(buffer, buffer.FindCell(row, column), 0U, cell);
                }

                if (MirrorPendingDirectCellValueBufferToWorksheet || buffer.CellCount < PendingDirectCellValueMinimumCellCount) {
                    ApplyPendingDirectCellValueToDom(row, column, cell);
                }
            } else if (existingCell >= 0) {
                ReplaceBufferedCell(buffer, existingCell, row, column, cell);
            } else {
                int lateCell = buffer.AddLate(row, column, cell);
                if (cell.HasLineBreak) SetBufferedAutomaticStyle(buffer, lateCell, 0U, cell);
                if (buffer.IsMirrored(lateCell)) ApplyPendingDirectCellValueToDom(row, column, cell);
            }

            if (cell.Kind != ExcelBufferedCellKind.Formula) {
                _excelDocument.MarkFormulaInputMutation();
            }

            if (!_excelDocument.IsPackageDirty) {
                _excelDocument.MarkPackageDirty();
            }

            return true;
        }

        // CellFormula keeps the cell's existing value as its typed cached result. The
        // buffer carries formulas without a typed cache, so that write takes the DOM route.
        private static bool FormulaWouldReplaceCachedValue(in ExcelBufferedCell existing, in ExcelBufferedCell incoming)
            => incoming.Kind == ExcelBufferedCellKind.Formula
               && existing.Kind is not (ExcelBufferedCellKind.StyleOnly or ExcelBufferedCellKind.Blank or ExcelBufferedCellKind.Formula);

        // Overwriting keeps the cell's format, as the DOM does.
        private void ReplaceBufferedCell(ExcelCellValueBuffer buffer, int cellIndex, int row, int column, in ExcelBufferedCell cell) {
            uint baseStyle = GetEffectiveBufferedStyle(buffer, cellIndex);
            buffer.Replace(cellIndex, cell);
            if (buffer.IsMirrored(cellIndex)) {
                ApplyPendingDirectCellValueToDom(row, column, cell);
                buffer.SetStyle(cellIndex, GetCell(row, column).StyleIndex ?? 0U);
                return;
            }

            buffer.SetStyle(cellIndex, baseStyle);
            SetBufferedAutomaticStyle(buffer, cellIndex, baseStyle, cell);
        }

        // Date and time cells without a format take the automatic one when written, on top of the style a new cell
        // inherits from its row or column.
        private uint GetEffectiveBufferedStyle(ExcelCellValueBuffer buffer, int cellIndex, uint inheritedStyle = 0U) {
            uint style = buffer.GetStyle(cellIndex);
            if (style != 0U) {
                return style;
            }

            ExcelBufferedCell cell = buffer.GetCell(cellIndex);
            if (cell.Kind == ExcelBufferedCellKind.DateTime || IsBufferedDateValue(cell.Reference)) {
                return GetAutomaticNumberFormatStyleIndex(inheritedStyle, duration: false);
            }

            return IsBufferedTimeValue(cell.Reference)
                ? GetAutomaticNumberFormatStyleIndex(inheritedStyle, duration: true)
                : inheritedStyle;
        }

        private static bool IsBufferedDateValue(object? value) {
#if NET6_0_OR_GREATER
            return value is DateOnly;
#else
            return false;
#endif
        }

        private static bool IsBufferedTimeValue(object? value) {
#if NET6_0_OR_GREATER
            return value is TimeSpan or TimeOnly;
#else
            return value is TimeSpan;
#endif
        }

        private void SetBufferedAutomaticStyle(ExcelCellValueBuffer buffer, int cellIndex, uint baseStyle, in ExcelBufferedCell cell) {
            object? value = cell.ToValue();
            bool wroteNumber = cell.Kind != ExcelBufferedCellKind.Text;
            if (RequiresAutomaticCellFormatting(value, wroteNumber)) {
                ExcelGridCell scratch = StyleScratchCell(baseStyle);
                ApplyAutomaticCellFormatting(scratch, value, wroteNumber);
                buffer.SetStyle(cellIndex, scratch.StyleIndex ?? 0U);
            }
        }

        private ExcelGridCell StyleScratchCell(uint styleIndex) {
            ExcelGridCell scratch = _styleScratchCell ??= new ExcelGridCell();
            scratch.StyleIndex = styleIndex == 0U ? null : styleIndex;
            return scratch;
        }

        private static readonly Action<ExcelSheet, ExcelGridCell, Action<ExcelGridCell>> InvokeCellStyle = static (_, cell, apply) => apply(cell);
        private static readonly Action<ExcelSheet, ExcelGridCell, ExcelStyleOperation> ApplyCellStyleOperation =
            static (sheet, cell, operation) => sheet.ApplyOwnedStyle(cell, operation);

        private void WriteCellStyle(int row, int column, Action<ExcelGridCell> apply) => WriteCellStyle(row, column, InvokeCellStyle, apply);

        /// <summary>Applies a style operation to one cell without allocating a delegate for it.</summary>
        private void WriteCellStyle(int row, int column, ExcelStyleOperation operation) =>
            WriteCellStyle(row, column, ApplyCellStyleOperation, operation);

        // The style change travels as a static delegate and its state, so styling a cell allocates no closure.
        private void WriteCellStyle<TState>(int row, int column, Action<ExcelSheet, ExcelGridCell, TState> apply, TState state) {
            bool buffered;
            if (HasCellValueWriteAccess) {
                buffered = TryWritePendingCellStyle(row, column, apply, state);
            } else {
                var lck = _excelDocument.EnsureLock();
                lck.EnterWriteLock();
                try {
                    buffered = TryWritePendingCellStyle(row, column, apply, state);
                } finally {
                    lck.ExitWriteLock();
                }
            }

            if (!buffered) {
                WriteCellStyleThroughModel(row, column, apply, state);
            }
        }

        private void WriteCellStyleThroughModel<TState>(int row, int column, Action<ExcelSheet, ExcelGridCell, TState> apply, TState state) {
            if (_isBatchOperation || Locking.IsNoLock || _excelDocument.EnsureLock().IsWriteLockHeld) {
                // The caller holds the lock, as a range edit does, so the cell is styled in place.
                MaterializeDeferredDataSetImportIfNeeded();
                WriteCellStyleCore(row, column, apply, state);
                MarkRequiresSavePreparation();
                return;
            }

            WriteCellStyleUnderLock(row, column, apply, state);
        }

        // Kept apart so the lambda's captured state is allocated only when the cell is styled outside a held lock.
        private void WriteCellStyleUnderLock<TState>(int row, int column, Action<ExcelSheet, ExcelGridCell, TState> apply, TState state) =>
            WriteLockConditional(() => WriteCellStyleCore(row, column, apply, state));

        private void WriteCellStyleCore<TState>(int row, int column, Action<ExcelSheet, ExcelGridCell, TState> apply, TState state) {
            if (!TryWriteStoredCellStyle(row, column, apply, state)) apply(this, GetCell(row, column), state);
        }

        // A stored cell takes its new format in place; only its style changes, so it keeps no markup.
        private bool TryWriteStoredCellStyle<TState>(int row, int column, Action<ExcelSheet, ExcelGridCell, TState> apply, TState state) {
            if (!UsesCellStore || !TryGetStoredCell(row, column, out ExcelGridRow storedRow, out int index)
                || !storedRow.HasOrderedCells) {
                return false;
            }

            ref ExcelStoredCell stored = ref storedRow.CompactCellAt(index);
            if (TryDeriveBufferedStyle(apply, state, stored.HasStyle ? stored.Style : 0U, out uint derived)) {
                stored = stored.WithStyle(derived, hasStyle: true);
                return true;
            }

            ExcelGridCell scratch = StyleScratchCell(stored.Style);
            if (!stored.HasStyle) scratch.StyleIndex = null;
            apply(this, scratch, state);
            stored = stored.WithStyle(scratch.StyleIndex ?? 0U, scratch.StyleIndex != null);
            return true;
        }

        private bool TryWritePendingCellStyle(int row, int column, Action<ExcelGridCell> apply) =>
            TryWritePendingCellStyle(row, column, InvokeCellStyle, apply);

        private bool TryWritePendingCellStyle<TState>(int row, int column, Action<ExcelSheet, ExcelGridCell, TState> apply, TState state) {
            if (!CanAcceptPendingDirectCell()) {
                return false;
            }

            ExcelCellValueBuffer? buffer = _pendingCellValueDirectSaveBuffer;
            int cellIndex = buffer?.FindCell(row, column) ?? -1;
            if (cellIndex < 0) {
                if (!TrySetPendingDirectCellCore(row, column, ExcelBufferedCell.StyleOnly)) {
                    return false;
                }

                buffer = _pendingCellValueDirectSaveBuffer!;
                cellIndex = buffer.FindCell(row, column);
            }

            if (buffer!.IsMirrored(cellIndex)) {
                ExcelGridCell cell = GetCell(row, column);
                apply(this, cell, state);
                buffer!.SetStyle(cellIndex, cell.StyleIndex ?? 0U);
                return true;
            }

            uint effective = GetEffectiveBufferedStyle(buffer!, cellIndex);
            if (TryDeriveBufferedStyle(apply, state, effective, out uint derived)) {
                buffer!.SetStyle(cellIndex, derived);
                return true;
            }

            ExcelGridCell scratch = StyleScratchCell(effective);
            apply(this, scratch, state);
            buffer!.SetStyle(cellIndex, scratch.StyleIndex ?? 0U);
            return true;
        }

        // A style operation, range style or number format derives the buffered cell's new style directly, as it would on a scratch
        // cell, without writing the index into markup and reading it back. Replaying recorded cells does this per cell.
        private bool TryDeriveBufferedStyle<TState>(Action<ExcelSheet, ExcelGridCell, TState> apply, TState state, uint effective,
            out uint derived) {
            if (state is ExcelStyleOperation operation && ReferenceEquals(apply, ApplyCellStyleOperation)) {
                derived = _excelDocument.ApplyCellStyle(effective, operation);
                return true;
            }

            if (state is RangeStyle range && ReferenceEquals(apply, ApplyRangeStyleToCell)) {
                derived = range.Resolve(_excelDocument, effective);
                return true;
            }

            if (state is CellNumberFormat change && ReferenceEquals(apply, ApplyCellNumberFormat)) {
                derived = _excelDocument.ApplyCellStyle(effective, change.Operation);
                ClearHeaderCacheForCellMutation(change.Row, change.Column);
                return true;
            }

            derived = 0U;
            return false;
        }

        // A link cell is text; its relationship stays on the worksheet part.
        private bool TrySetPendingHyperlinkCell(int row, int column, string text) {
            if (!CanAcceptPendingDirectCell()) {
                return false;
            }

            ExcelBufferedCell cell = ExcelBufferedCell.Text(text);
            return CanBufferDirectCell(cell) && TrySetPendingDirectCellCore(row, column, cell);
        }

        private void ApplyPendingDirectCellValueToDom(int row, int column, in ExcelBufferedCell cell) {
            if (cell.Kind == ExcelBufferedCellKind.StyleOnly) {
                GetCell(row, column);
                return;
            }

            // Numbers and dates go to their writers unboxed; the table-header check they would skip does not run while
            // buffered cells are replayed.
            if (_materializingPendingCellValueDirectSaveBuffer || _excelDocument.IsMaterializingDeferredDataSetImport) {
                if (cell.Kind == ExcelBufferedCellKind.Number) {
                    CellDoubleValueCore(row, column, cell.NumberValue);
                    return;
                }
                if (cell.Kind == ExcelBufferedCellKind.DateTime) {
                    CellDateTimeValueCore(row, column, cell.DateTimeValue);
                    return;
                }
            }

            ApplyPendingDirectCellValueToDom(row, column, cell.ToValue());
        }

        private void ApplyPendingDirectCellValueToDom(int row, int column, object? value) {
            if (value is DirectFormulaCellValue formula) {
                CellFormulaCore(row, column, formula.Formula);
                if (formula.CalculateCell && ExcelWorksheetScan.FindFormula(GetCell(row, column)) is { } written) written.CalculateCell = true;
                return;
            }

            CellValueCoreNoMaterialize(row, column, value);
        }

        private static bool CanBufferDirectCell(in ExcelBufferedCell cell) {
            switch (cell.Kind) {
                case ExcelBufferedCellKind.Text:
                    CoerceValueHelper.ValidateSharedStringLength((string)cell.Reference!, "value");
                    return true;
                case ExcelBufferedCellKind.DateTime:
                    _ = cell.DateTimeValue.ToOADate();
                    return true;
                case ExcelBufferedCellKind.Value:
                    switch (cell.Reference) {
                        case float:
                        case decimal:
                        case short:
                        case uint:
                        case ulong:
                        case ushort:
                        case byte:
                        case sbyte:
                        case TimeSpan:
                            return true;
#if NET6_0_OR_GREATER
                        case DateOnly dateOnly:
                            _ = dateOnly.ToDateTime(TimeOnly.MinValue).ToOADate();
                            return true;
                        case TimeOnly:
                            return true;
#endif
                        default:
                            return false;
                    }
                default:
                    return true;
            }
        }

        private bool TryPrepareDateTimeOffsetPendingDirectCellValue(DateTimeOffset value, out DateTime converted) {
            converted = ConvertDateTimeOffsetForCell(value);

            if (value.UtcDateTime < CellValueExcelMinimumSupportedDate) {
                return false;
            }

            try {
                _ = converted.ToOADate();
                return true;
            } catch (ArgumentException) {
                return false;
            } catch (OverflowException) {
                return false;
            }
        }

        internal void MaterializePendingDirectCellValues(CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            var buffer = _pendingCellValueDirectSaveBuffer;
            if (buffer == null) {
                return;
            }

            _materializingPendingCellValueDirectSaveBuffer = true;
            try {
                // The first cells were mirrored as they arrived and may since have been edited in place.
                ApplyCellValueBufferToWorksheet(buffer, buffer.MirroredCellCount, cancellationToken);
                if (ReferenceEquals(_pendingCellValueDirectSaveBuffer, buffer)) {
                    _pendingCellValueDirectSaveBuffer = null;
                    _excelDocument.ClearPendingDirectCellValueSheet(this);
                }
            } finally {
                _materializingPendingCellValueDirectSaveBuffer = false;
            }
        }

        internal void ApplyCellValueBufferToWorksheet(ExcelCellValueBuffer buffer, int firstCellIndex, CancellationToken cancellationToken) {
            int cells = buffer.CellCount - firstCellIndex;
            ExcelWorksheetGrid grid = GetOrCreateSheetData();
            if (cells > 0 && !grid.UsesCompactRows) {
                // A cell is an element, a value element and its text, with a reference, type and style; rows add one of each.
                grid.Root.Tree?.EnsureCapacity(cells * 3 + buffer.WrittenRowCount, cells * 3 + buffer.WrittenRowCount);
            }
            for (int rowIndex = 0; rowIndex < buffer.WrittenRowCount; rowIndex++) {
                int row = buffer.GetRowNumber(rowIndex);
                int end = buffer.GetEndCellIndex(rowIndex);
                for (int cellIndex = Math.Max(firstCellIndex, buffer.GetFirstCellIndex(rowIndex)); cellIndex < end; cellIndex++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    int column = buffer.GetColumn(cellIndex);
                    ApplyPendingDirectCellValueToDom(row, column, buffer.GetCell(cellIndex));
                    uint style = buffer.GetStyle(cellIndex);
                    if (style != 0U) {
                        GetCell(row, column).StyleIndex = style;
                    }
                }
            }
        }

        internal bool IsMaterializingPendingDirectCellValues
            => Volatile.Read(ref _materializingPendingCellValueDirectSaveBuffer);

        private bool CanWriteCellValueBuffer(ExcelCellValueBuffer buffer)
            => buffer.HasCompactRectangle && !WorksheetHoldsCellsOutsideBuffer(buffer);

        // Hands the buffer to an extended save; cells that cannot go direct stay for the DOM.
        internal ExcelCellValueBuffer? TryTakeCellValueBufferForDirectWorksheet() {
            var buffer = _pendingCellValueDirectSaveBuffer;
            return buffer != null && CanWriteCellValueBuffer(buffer) ? buffer : null;
        }

        internal void ReleaseCellValueBuffer() {
            _pendingCellValueDirectSaveBuffer = null;
            _excelDocument.ClearPendingDirectCellValueSheet(this);
        }

        internal ExcelDocument.DirectWorkbookCellStyles CreateWorkbookCellStyles()
            => new ExcelDocument.DirectWorkbookCellStyles(
                GetAutomaticNumberFormatStyleIndex(0U, duration: false),
                GetAutomaticNumberFormatStyleIndex(0U, duration: true));

        internal bool HasStyledPendingCells => _pendingCellValueDirectSaveBuffer?.HasCellStyles == true;

        internal int PendingCellValueCount => _pendingCellValueDirectSaveBuffer?.CellCount ?? 0;

        // A DOM-only cell inside the buffer's rectangle, such as an array formula set
        // between buffered cells, would be lost to a writer that sees only the buffer.
        private bool WorksheetHoldsCellsOutsideBuffer(ExcelCellValueBuffer buffer) {
            ExcelWorksheetGrid? sheetData = GetOrCreateSheetData();
            if (sheetData == null) {
                return false;
            }

            foreach (ExcelGridRow row in sheetData.Rows) {
                foreach (ExcelGridCell cell in row.Cells()) {
                    if (cell.Reference is not string reference) {
                        return true;
                    }

                    (int rowNumber, int column) = ExcelA1.ParseCellRef(reference);
                    if (rowNumber <= buffer.RowCount && column <= buffer.ColumnCount && !buffer.Contains(rowNumber, column)) {
                        return true;
                    }
                }
            }

            return false;
        }

        internal bool TryPromotePendingDirectCellValuesToSaveCandidate() {
            var buffer = _pendingCellValueDirectSaveBuffer;
            if (buffer == null) {
                return false;
            }

            if (buffer.CellCount < PendingDirectCellValueMinimumCellCount
                || buffer.HasCellStyles
                || !CanWriteCellValueBuffer(buffer)
                || !IsOnlyVisibleWorksheetWithoutParts()) {
                return false;
            }

            bool registered = _excelDocument.RegisterDeferredCellValueBufferSaveCandidate(this, buffer);
            if (registered) {
                _pendingCellValueDirectSaveBuffer = null;
                _excelDocument.ClearPendingDirectCellValueSheet(this);
            }

            return registered;
        }
    }
}
