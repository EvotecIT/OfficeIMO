using System.Data;
using OfficeIMO.Excel.OpenXml;
using System.Globalization;
using System.ComponentModel;
using System.Text;
using OfficeIMO.OpenXml.Internal;
using SpreadsheetNamespaces = OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private bool TryRegisterDeferredDirectDataSetImport(
            DataSet dataSet,
            bool createTables,
            ExcelTableStyle tableStyle,
            bool includeHeaderRow,
            bool includeAutoFilter,
            bool autoFit,
            CancellationToken ct,
            out IReadOnlyList<ExcelDataSetImportResult> results) {
            results = Array.Empty<ExcelDataSetImportResult>();
            if (!TryBeginDeferredDirectSaveCandidateRegistration(cancellationToken: ct)) {
                return false;
            }

            try {
                var model = DirectDataSetWorkbookModel.Create(
                    dataSet,
                    createTables,
                    tableStyle,
                    includeHeaderRow,
                    includeAutoFilter,
                    autoFit,
                    EffectiveDateTimeOffsetWriteStrategy,
                    ct,
                    snapshotTables: true,
                    dateSystem: DateSystem);
                _directDataSetSaveCandidate = new DirectDataSetSaveCandidate(dataSet, model, MaterializeDeferredDataSetImport, isDeferred: true, subscribeToSourceChanges: false);
                _directDataSetMetadataSourceSheet = null;
                _packageDirty = true;
                _unchangedPackageBytes = null;
                _requiresSavePreflight = false;
                results = model.Results;
                return true;
            } catch {
                ClearDirectDataSetSaveCandidate();
                return false;
            }
        }

        private void ClearDirectDataSetSaveCandidate() {
            var candidate = _directDataSetSaveCandidate;
            if (candidate == null) {
                _directDataSetMetadataSourceSheet = null;
                return;
            }

            _directDataSetSaveCandidate = null;
            _directDataSetMetadataSourceSheet = null;
            candidate.Dispose();
        }

        private bool TryBeginDeferredDirectSaveCandidateRegistration(bool replacingPendingDirectCellValues = false, CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            var candidate = _directDataSetSaveCandidate;
            if (candidate != null) {
                if (candidate.IsDeferred && candidate.IsValid) {
                    MaterializeDeferredDataSetImport(cancellationToken);
                    return false;
                } else {
                    ClearDirectDataSetSaveCandidate();
                }
            }

            if (_pendingDirectCellValueSheets.Count > 0 && !replacingPendingDirectCellValues) {
                MaterializePendingDirectCellValueSheetIfNeeded(cancellationToken);
                return false;
            }

            return true;
        }

        internal bool TryReservePendingDirectCellValueSheet(ExcelSheet sheet) {
            ArgumentNullException.ThrowIfNull(sheet);
            if (!ReferenceEquals(sheet.Document, this)) {
                return false;
            }

            if (!_pendingDirectCellValueSheets.Contains(sheet)) {
                if (_pendingDirectCellValueSheets.Count == 0) {
                    _pendingDirectCellValueRequiresSavePreflight = false;
                }

                _pendingDirectCellValueSheets.Add(sheet);
            }

            return true;
        }

        internal void ClearPendingDirectCellValueSheet(ExcelSheet sheet) {
            if (_pendingDirectCellValueSheets.Remove(sheet) && _pendingDirectCellValueSheets.Count == 0) {
                _pendingDirectCellValueRequiresSavePreflight = false;
            }
        }

        private ExcelSheet? MaterializePendingDirectCellValueSheetIfNeeded(CancellationToken ct = default) {
            ct.ThrowIfCancellationRequested();
            ExcelSheet? first = null;
            foreach (ExcelSheet sheet in _pendingDirectCellValueSheets.ToArray()) {
                first ??= sheet;
                sheet.MaterializePendingDirectCellValues(ct);
            }

            return first;
        }

        private bool TryPromotePendingDirectCellValueSheet() {
            return _pendingDirectCellValueSheets.Count == 1
                && _pendingDirectCellValueSheets[0].TryPromotePendingDirectCellValuesToSaveCandidate();
        }

        private void PromotePendingDirectCellValueSheetIfPossible() {
            if (_pendingDirectCellValueSheets.Count > 0 && !TryPromotePendingDirectCellValueSheet()) {
                MaterializePendingDirectCellValueSheetIfNeeded();
            }
        }

        // Worksheet metadata can stay on the direct model; a rejected promotion leaves the
        // pending cells for the caller's DOM route.
        private void PromotePendingDirectCellValuesForMetadata(ExcelSheet sheet) {
            bool requiresSavePreflight = _pendingDirectCellValueRequiresSavePreflight;
            if (_pendingDirectCellValueSheets.Contains(sheet)
                && !sheet.HasStyledPendingCells
                && TryPromotePendingDirectCellValueSheet()) {
                _requiresSavePreflight |= requiresSavePreflight;
            }
        }

        internal void MaterializeDeferredDataSetImport() =>
            MaterializeDeferredDataSetImport(CancellationToken.None);

        /// <summary>
        /// Materializes the deferred import for a caller that only adds worksheet data beside it, such as a new sheet.
        /// Plain selector cells may then stay in the sheet's pending cell buffer instead of the cell DOM; every other
        /// caller gets fully materialized worksheet cells.
        /// </summary>
        internal void MaterializeDeferredDataSetImportKeepingCellBuffers(CancellationToken ct) {
            if (!RequiresDeferredMaterialization) {
                ct.ThrowIfCancellationRequested();
                return;
            }

            if (Locking.IsNoLock || (_lock != null && _lock.IsWriteLockHeld)) {
                MaterializeDeferredDataSetImportLocked(ct, keepCellBuffers: true);
                return;
            }

            Locking.ExecuteWrite(EnsureLock(), () => MaterializeDeferredDataSetImportLocked(ct, keepCellBuffers: true));
        }

        internal void MaterializeDeferredDataSetImport(CancellationToken ct) {
            OpenDeferredPackageBeforeReadingRecordedChanges();
            if (!RequiresDeferredMaterialization) {
                ct.ThrowIfCancellationRequested();
                return;
            }

            if (Locking.IsNoLock || (_lock != null && _lock.IsWriteLockHeld)) {
                MaterializeDeferredDataSetImportLocked(ct);
                return;
            }

            Locking.ExecuteWrite(EnsureLock(), () => MaterializeDeferredDataSetImportLocked(ct));
        }

        /// <param name="ct">Cancels materialization.</param>
        /// <param name="preserveFastSaveModel">
        /// Keeps the rows on the direct worksheet writer at save, as a read leaves them unchanged.
        /// </param>
        /// <param name="keepCellBuffers">
        /// Lets plain selector cells stay in the sheet's pending cell buffer; set only under the workbook write lock, so
        /// a concurrent reader never sees partly materialized cells.
        /// </param>
        private void MaterializeDeferredDataSetImportLocked(CancellationToken ct, bool preserveFastSaveModel = false, bool keepCellBuffers = false) {
            ct.ThrowIfCancellationRequested();
            if (_materializingDeferredDataSetImport) {
                return;
            }

            MaterializePendingDirectCellValueSheetIfNeeded(ct);
            ct.ThrowIfCancellationRequested();

            var candidate = _directDataSetSaveCandidate;
            if (candidate == null || !candidate.IsDeferred) {
                if (_materializedDirectDataSetFastSaveModelPreservationDepth == 0) {
                    MaterializeDirectDataSetFastSaveModelIfNeeded(ct);
                }
                return;
            }

            DirectDataSetWorkbookModel? fastSaveModel = null;
            if (preserveFastSaveModel
                && TryCreateDirectPackageModel(candidate.Model, out DirectDataSetWorkbookModel? packageModel, out _, allowDrawings: true)) {
                fastSaveModel = packageModel;
            }

            _directDataSetSaveCandidate = null;
            _materializingDeferredDataSetImport = true;
            _keepMaterializedCellsInBuffers = keepCellBuffers;
            try {
                MaterializeDirectDataSetModel(candidate.Model, cancellationToken: ct);
                candidate.Dispose();
                if (fastSaveModel != null) {
                    _materializedDirectDataSetFastSaveModel = fastSaveModel;
                    // A read changes nothing, so the next edit must still drop the model.
                    _materializedDirectDataSetFastSaveModelHasMaterializedWorksheet = true;
                }
            } catch {
                if (_directDataSetSaveCandidate == null) {
                    _directDataSetSaveCandidate = candidate;
                } else {
                    candidate.Dispose();
                }
                throw;
            } finally {
                _materializingDeferredDataSetImport = false;
                _keepMaterializedCellsInBuffers = false;
            }
        }

        internal bool HasDeferredDirectDataSetImport
            => !_materializingDeferredDataSetImport
               && _directDataSetSaveCandidate?.IsDeferred == true;

        internal bool HasUnmaterializedDirectDataSetRows
            => HasDeferredDirectDataSetImport
               || (!_materializingDeferredDataSetImport
                   && _materializedDirectDataSetFastSaveModel != null
                   && !_materializedDirectDataSetFastSaveModelHasMaterializedWorksheet);

        internal bool HasPendingDirectCellValues => _pendingDirectCellValueSheets.Count > 0;

        /// <summary>The workbook will be written by a direct package writer that bypasses the cell model.</summary>
        internal bool UsesDirectPackageWriter => _directDataSetSaveCandidate?.IsValid == true
            || HasDeferredDirectDataSetImport || HasUnmaterializedDirectDataSetRows;

        internal IReadOnlyList<ExcelSheet> PendingDirectCellValueSheets => _pendingDirectCellValueSheets;

        internal void RefreshDeferredDirectDataSetDateSystem(ExcelDateSystem dateSystem) {
            var candidate = _directDataSetSaveCandidate;
            if (candidate == null || !candidate.IsDeferred || !candidate.IsValid) {
                return;
            }

            var updated = candidate.WithModel(candidate.Model.WithDateSystem(dateSystem));
            _directDataSetSaveCandidate = updated;
            candidate.Dispose();
        }

        /// <summary>
        /// Moves plain selector cells from the workbook's direct model into the sheet's pending cell buffer, where
        /// later edits and other sheets keep them out of the cell DOM, as when the sheet was written beside others.
        /// </summary>
        private static bool TryMaterializeTypedCellsToCellValueBuffer(ExcelSheet sheet, DirectDataSetSheetModel sheetModel, CancellationToken ct) {
            if (sheetModel.Table.TypedCells is not { } typedCells
                || sheetModel.HasTable || sheetModel.AutoFitColumns || sheetModel.IncludeAutoFilter
                || sheetModel.ColumnWidths != null || sheetModel.Metadata != null || sheetModel.ColumnNumberFormats != null
                || sheetModel.UseCellValueNumberFormats || !sheetModel.OmitBlankCells || !sheetModel.IncludeCellReferences
                || !sheetModel.Range.StartsWith("A1:", StringComparison.Ordinal)) {
                return false;
            }

            string[]? headers = null;
            if (sheetModel.IncludeHeaderRow) {
                headers = new string[sheetModel.Table.ColumnCount];
                for (int i = 0; i < headers.Length; i++) headers[i] = sheetModel.Table.GetColumnName(i);
            }

            return sheet.TryBufferFreshSheetTabularValues(headers, typedCells, 1, ct);
        }

        private void MaterializeDirectDataSetModel(
            DirectDataSetWorkbookModel model,
            bool preserveExistingWorksheetStructure = false,
            CancellationToken cancellationToken = default) {
            bool canCancel = cancellationToken.CanBeCanceled;
            foreach (var sheetModel in model.Sheets) {
                if (canCancel) {
                    cancellationToken.ThrowIfCancellationRequested();
                }

                ExcelSheet sheet = TryGetExistingSheet(sheetModel.SheetName)
                    ?? AddSheet(sheetModel.SheetName, ExcelSheetNameValidationMode.Strict);
                if (sheetModel.Range.Length == 0) {
                    continue;
                }

                if (sheetModel.Table.CellValueBuffer is { } cellValueBuffer) {
                    // The worksheet already holds these cells' settings and its first cells.
                    using var bufferNoLock = sheet.BeginNoLock();
                    sheet.ApplyCellValueBufferToWorksheet(cellValueBuffer, cellValueBuffer.MirroredCellCount, cancellationToken);
                    continue;
                }

                if (_keepMaterializedCellsInBuffers && TryMaterializeTypedCellsToCellValueBuffer(sheet, sheetModel, cancellationToken)) {
                    if (sheetModel.CreateDateColumnWidths() is { } bufferedWidths) sheet.ApplyDateColumnWidths(1, bufferedWidths);
                    continue;
                }

                DirectWorksheetMetadata? preservedMetadata = sheetModel.Metadata;
                bool hasExistingTablePart = preserveExistingWorksheetStructure && ExcelPartRef.Worksheet(sheet).PartsOfKind(ExcelPartKind.Table).Any();
                bool preserveWorksheet = preserveExistingWorksheetStructure;
                if (!preserveWorksheet) {
                    if (TryCaptureDirectWorksheetMetadata(sheetModel, out DirectWorksheetMetadata? sheetMetadata, out _, allowDrawings: true, allowUnsupportedOverlayStyles: true)) {
                        preservedMetadata = MergeDirectWorksheetMetadata(sheetModel.Metadata, sheetMetadata, replaceOverlayCells: true);
                    } else {
                        // Merges, comments and hyperlinks have no metadata form; a reset would drop them.
                        preserveWorksheet = !sheetModel.HasTable;
                    }
                }

                if (preserveWorksheet) {
                    ExcelWorksheetGrid sheetData = sheet.GetOrCreateSheetData();
                    IReadOnlyList<DirectOverlayCell> overlayCells = Array.Empty<DirectOverlayCell>();
                    if (sheetData != null) {
                        TryCaptureDirectWorksheetOverlayCells(
                            sheet,
                            sheetModel,
                            sheetData,
                            ReadWorkbookStyles(ExcelPartRef.WorkbookIfPresent(this)),
                            allowUnsupportedOverlayStyles: true,
                            out overlayCells,
                            out _);
                        sheetData.ClearRows();
                    }

                    preservedMetadata = MergeDirectMaterializationOverlayCells(preservedMetadata, overlayCells);
                } else {
                    ResetWorksheetForDirectDataSetMaterialization(sheet);
                }

                using var noLock = sheet.BeginNoLock();
                if (sheetModel.HasTable) {
                    string tableRange;
                    if (hasExistingTablePart) {
                        tableRange = sheet.TryInsertTabularRowSourceForDeferredMaterialization(
                            sheetModel.Table,
                            includeHeaderRow: sheetModel.IncludeHeaderRow,
                            ct: cancellationToken,
                            preserveMissingValues: sheetModel.OmitBlankCells)
                            ? sheetModel.Range
                            : string.Empty;
                    } else {
                        tableRange = sheet.InsertTabularRowSourceAsTableForDeferredMaterialization(
                            sheetModel.Table,
                            includeHeaderRow: sheetModel.IncludeHeaderRow,
                            tableName: sheetModel.TableName,
                            style: sheetModel.TableStyle,
                            includeAutoFilter: sheetModel.IncludeAutoFilter,
                            ct: cancellationToken,
                            preserveMissingValues: sheetModel.OmitBlankCells);
                    }

                    if (tableRange.Length == 0) {
                        tableRange = sheet.InsertDataTableAsTable(
                            sheetModel.Table.ToDataTable(preserveMissingValues: sheetModel.OmitBlankCells),
                            includeHeaderRow: sheetModel.IncludeHeaderRow,
                            tableName: sheetModel.TableName,
                            style: sheetModel.TableStyle,
                            includeAutoFilter: sheetModel.IncludeAutoFilter,
                            ct: cancellationToken);
                        if (!sheetModel.IncludeHeaderRow && tableRange.Length > 0) {
                            sheet.SetTableSchema(tableRange, sheetModel.Table.CreateColumnNameArray());
                        }
                    }

                    if (tableRange.Length > 0) {
                        sheet.SetTableStyle(
                            tableRange,
                            sheetModel.TableStyle,
                            sheetModel.FirstColumn,
                            sheetModel.LastColumn,
                            sheetModel.BandedRows,
                            sheetModel.BandedColumns);
                    }
                } else {
                    if (!sheet.TryInsertTabularRowSourceForDeferredMaterialization(
                        sheetModel.Table,
                        includeHeaderRow: sheetModel.IncludeHeaderRow,
                        ct: cancellationToken,
                        preserveMissingValues: sheetModel.OmitBlankCells)) {
                        sheet.InsertDataTable(
                            sheetModel.Table.ToDataTable(preserveMissingValues: sheetModel.OmitBlankCells),
                            includeHeaderRow: sheetModel.IncludeHeaderRow,
                            ct: cancellationToken);
                    }
                }

                if (canCancel) {
                    cancellationToken.ThrowIfCancellationRequested();
                }

                if (sheetModel.ColumnWidths is { Length: > 0 } columnWidths) {
                    sheet.ApplyAutoFitColumnWidthsForDeferredMaterialization(columnWidths);
                } else if (sheetModel.AutoFitColumns && sheetModel.Table.ColumnCount > 0) {
                    sheet.AutoFitColumnsFor(
                        Enumerable.Range(1, sheetModel.Table.ColumnCount),
                        cancellationToken: cancellationToken);
                }

                if (sheetModel.CreateDateColumnWidths() is { } dateWidths) sheet.ApplyDateColumnWidths(1, dateWidths);
                ApplyDirectMaterializedColumnNumberFormats(sheet, sheetModel, cancellationToken);
                ApplyCapturedDirectWorksheetMetadata(
                    sheet,
                    preservedMetadata,
                    DateSystem,
                    cancellationToken);
            }
        }

        private static void ApplyDirectMaterializedColumnNumberFormats(
            ExcelSheet sheet,
            DirectDataSetSheetModel sheetModel,
            CancellationToken cancellationToken) {
            var formats = sheetModel.ColumnNumberFormats;
            if (formats == null || formats.Count == 0 || sheetModel.Table.RowCount == 0) {
                return;
            }

            int startRow = sheetModel.IncludeHeaderRow ? 2 : 1;
            int endRow = startRow + sheetModel.Table.RowCount - 1;
            bool canCancel = cancellationToken.CanBeCanceled;
            for (int i = 0; i < formats.Count && i < sheetModel.Table.ColumnCount; i++) {
                if (canCancel) {
                    cancellationToken.ThrowIfCancellationRequested();
                }

                string? numberFormat = formats[i];
                if (string.IsNullOrWhiteSpace(numberFormat)) {
                    continue;
                }

                string column = ExcelA1.ColumnIndexToLetters(i + 1);
                sheet.FormatRange(
                    column + startRow.ToString(CultureInfo.InvariantCulture) + ":" + column + endRow.ToString(CultureInfo.InvariantCulture),
                    numberFormat!);
            }
        }

        private static void ApplyCapturedDirectWorksheetMetadata(
            ExcelSheet sheet,
            DirectWorksheetMetadata? metadata,
            ExcelDateSystem dateSystem,
            CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            if (metadata == null || metadata.IsEmpty) {
                return;
            }

            OfficeXmlNode worksheet = sheet.WorksheetMetadataRoot;
            if (!string.IsNullOrEmpty(metadata.SheetPropertiesXml)) {
                InsertWorksheetMetadataElement(worksheet, CreateWorksheetMetadataElement(worksheet, "sheetPr", metadata.SheetPropertiesXml!), "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData");
            }

            if (!string.IsNullOrEmpty(metadata.SheetViewsXml)) {
                InsertWorksheetMetadataElement(worksheet, CreateWorksheetMetadataElement(worksheet, "sheetViews", metadata.SheetViewsXml!), "sheetFormatPr", "cols", "sheetData");
            }

            if (!string.IsNullOrEmpty(metadata.SheetFormatPropertiesXml)) {
                InsertWorksheetMetadataElement(worksheet, CreateElementWithAttributes(worksheet, "sheetFormatPr", metadata.SheetFormatPropertiesXml!), "cols", "sheetData");
            }

            if (!string.IsNullOrEmpty(metadata.SheetProtectionXml)) {
                InsertWorksheetMetadataElement(worksheet, CreateElementWithAttributes(worksheet, "sheetProtection", metadata.SheetProtectionXml!), "autoFilter", "conditionalFormatting", "dataValidations", "tableParts");
            }

            if (!string.IsNullOrEmpty(metadata.AutoFilterXml)) {
                InsertWorksheetMetadataElement(worksheet, CreateWorksheetMetadataElement(worksheet, "autoFilter", metadata.AutoFilterXml!), "conditionalFormatting", "dataValidations", "tableParts");
            }

            foreach (var conditionalFormattingXml in metadata.ConditionalFormattingXml) {
                cancellationToken.ThrowIfCancellationRequested();
                bool present = false;
                foreach (OfficeXmlNode existing in worksheet.Children(SpreadsheetNamespaces.SpreadsheetML, "conditionalFormatting")) {
                    if (string.Equals(Encoding.UTF8.GetString(existing.OuterXml()), conditionalFormattingXml, StringComparison.Ordinal)) {
                        present = true;
                        break;
                    }
                }
                if (present) continue;

                InsertWorksheetMetadataElement(worksheet, CreateWorksheetMetadataElement(worksheet, "conditionalFormatting", conditionalFormattingXml), false, "dataValidations", "tableParts");
            }

            if (!string.IsNullOrEmpty(metadata.DataValidationsXml)) {
                InsertWorksheetMetadataElement(worksheet, CreateWorksheetMetadataElement(worksheet, "dataValidations", metadata.DataValidationsXml!), "tableParts");
            }

            foreach (var xml in metadata.PostDataValidationXml) {
                cancellationToken.ThrowIfCancellationRequested();
                OfficeXmlNode element = CreatePostDataValidationElement(worksheet, xml);
                if (element.Exists) {
                    InsertWorksheetMetadataElement(worksheet, element, "tableParts");
                }
            }

            if (!string.IsNullOrEmpty(metadata.DrawingXml)) {
                InsertWorksheetMetadataElement(worksheet, CreateElementWithAttributes(worksheet, "drawing", metadata.DrawingXml!), "tableParts");
            }

            ApplyCapturedDirectOverlayCells(
                sheet.GetOrCreateSheetData(),
                metadata.OverlayCells,
                dateSystem,
                cancellationToken);
        }

        private static void ApplyCapturedDirectOverlayCells(
            ExcelWorksheetGrid sheetData,
            IReadOnlyList<DirectOverlayCell> overlayCells,
            ExcelDateSystem dateSystem,
            CancellationToken cancellationToken) {
            if (overlayCells.Count == 0) {
                return;
            }

            foreach (var overlayCell in overlayCells.OrderBy(static cell => cell.Row).ThenBy(static cell => cell.Column)) {
                cancellationToken.ThrowIfCancellationRequested();
                if (overlayCell.IsDeleted) {
                    continue;
                }

                ExcelGridRow row = GetOrCreateDirectOverlayRow(sheetData, overlayCell.Row);
                ExcelGridCell cell = GetOrCreateDirectOverlayCell(row, overlayCell.Row, overlayCell.Column);
                cell.StyleIndex = overlayCell.StyleIndex.HasValue ? overlayCell.StyleIndex.Value : null;
                ApplyCapturedDirectOverlayCellValue(cell, overlayCell.Value, dateSystem);
            }
        }

        private static ExcelGridRow GetOrCreateDirectOverlayRow(ExcelWorksheetGrid grid, int rowIndex) =>
            grid.GetOrCreateRow(rowIndex, out _);

        private static ExcelGridCell GetOrCreateDirectOverlayCell(ExcelGridRow row, int rowIndex, int columnIndex) {
            int compact = row.FindCompactCell(columnIndex);
            if (compact >= 0) return row.PromoteCompactCell(compact, rowIndex);
            if (row.FindMarkupCell(columnIndex) is { } existing) return existing;

            var node = row.Markup.CreateElement(row.Markup.NamespaceId, "c");
            node.SetAttribute("r", ExcelA1.CellReference(rowIndex, columnIndex));
            return row.AddMarkupCell(node, row.FindFollowingMarkupCell(columnIndex));
        }

        private static void ApplyCapturedDirectOverlayCellValue(ExcelGridCell cell, object? value, ExcelDateSystem dateSystem) {
            cell.CellFormula = null;
            cell.InlineString = default;

            switch (value) {
                case null:
                case DBNull _:
                    cell.ValueText = string.Empty;
                    cell.ValueType = ExcelCellValueType.String;
                    break;
                case DirectFormulaCellValue formula:
                    cell.CellFormula = !string.IsNullOrEmpty(formula.FormulaXml)
                        ? CreateCellFormulaFromXml(formula.FormulaXml!)
                        : new ExcelGridFormula(formula.Formula);
                    cell.ValueText = formula.CachedValue;
                    cell.ValueType = null;
                    break;
                case DirectTypedCellValue typed:
                    cell.ValueText = typed.Value;
                    cell.ValueType = GetDirectTypedCellDataType(typed.DataType);
                    cell.InlineString = !string.IsNullOrEmpty(typed.InlineStringXml)
                        ? ExcelGridMarkup.Parse(typed.InlineStringXml!)
                        : default;
                    break;
                case bool boolean:
                    cell.ValueText = boolean ? "1" : "0";
                    cell.ValueType = ExcelCellValueType.Boolean;
                    break;
                case decimal or long or ulong when CoerceValueHelper.TryGetWideNumberText(value, out string wideNumberText):
                    cell.ValueText = wideNumberText;
                    cell.ValueType = ExcelCellValueType.String;
                    break;
                case byte number:
                    ApplyCapturedDirectOverlayNumber(cell, number);
                    break;
                case sbyte number:
                    ApplyCapturedDirectOverlayNumber(cell, number);
                    break;
                case short number:
                    ApplyCapturedDirectOverlayNumber(cell, number);
                    break;
                case ushort number:
                    ApplyCapturedDirectOverlayNumber(cell, number);
                    break;
                case int number:
                    ApplyCapturedDirectOverlayNumber(cell, number);
                    break;
                case uint number:
                    ApplyCapturedDirectOverlayNumber(cell, number);
                    break;
                case long number:
                    ApplyCapturedDirectOverlayNumber(cell, number);
                    break;
                case ulong number:
                    ApplyCapturedDirectOverlayNumber(cell, number);
                    break;
                case float number:
                    ApplyCapturedDirectOverlayNumber(cell, InvariantNumberText.Get(number));
                    break;
                case double number:
                    ApplyCapturedDirectOverlayNumber(cell, InvariantNumberText.Get(number));
                    break;
                case decimal number:
                    ApplyCapturedDirectOverlayNumber(cell, number);
                    break;
                case DateTime dateTime:
                    ApplyCapturedDirectOverlayNumber(cell, InvariantNumberText.Get(ExcelDateSystemConverter.ToSerial(dateTime, dateSystem)));
                    break;
                default:
                    cell.ValueText = Utilities.ExcelSanitizer.EncodeXString(System.Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty);
                    cell.ValueType = ExcelCellValueType.String;
                    break;
            }
        }

        private static void ApplyCapturedDirectOverlayNumber<T>(ExcelGridCell cell, T value) where T : IFormattable =>
            ApplyCapturedDirectOverlayNumber(cell, value.ToString(null, CultureInfo.InvariantCulture));

        private static void ApplyCapturedDirectOverlayNumber(ExcelGridCell cell, string text) {
            cell.ValueText = text;
            cell.ValueType = ExcelCellValueType.Number;
        }

        private static int GetDirectOverlayColumnIndex(string cellReference) {
            int column = 0;
            for (int i = 0; i < cellReference.Length; i++) {
                char ch = cellReference[i];
                if (ch >= 'A' && ch <= 'Z') {
                    column = checked((column * 26) + ch - 'A' + 1);
                } else if (ch >= 'a' && ch <= 'z') {
                    column = checked((column * 26) + ch - 'a' + 1);
                } else {
                    break;
                }
            }

            return column;
        }

        internal void MaterializeDeferredDataSetImportPreservingFastSaveModel() {
            if (_materializingDeferredDataSetImport) {
                return;
            }

            if (_directDataSetSaveCandidate?.IsDeferred != true && !HasPendingDirectCellValues) {
                return;
            }

            MaterializeDeferredDataSetImportLocked(CancellationToken.None, preserveFastSaveModel: true);
        }

        private static void InsertWorksheetMetadataElement(OfficeXmlNode worksheet, OfficeXmlNode element, params string[] beforeNames) {
            InsertWorksheetMetadataElement(worksheet, element, removeExistingSameType: true, beforeNames);
        }

        /// <summary>
        /// Inserts a worksheet child before the first child named in <paramref name="beforeNames"/>, or last. Names are
        /// SpreadsheetML local names.
        /// </summary>
        private static void InsertWorksheetMetadataElement(OfficeXmlNode worksheet, OfficeXmlNode element, bool removeExistingSameType, params string[] beforeNames) {
            if (removeExistingSameType) {
                worksheet.RemoveChildren(element.NamespaceId, element.LocalName);
            }

            for (OfficeXmlNode child = worksheet.FirstChild; child.Exists; child = child.NextSibling) {
                for (int i = 0; i < beforeNames.Length; i++) {
                    if (child.Is(SpreadsheetNamespaces.SpreadsheetML, beforeNames[i])) {
                        worksheet.InsertBefore(element, child);
                        return;
                    }
                }
            }

            worksheet.Append(element);
        }

        private static OfficeXmlNode CreatePostDataValidationElement(OfficeXmlNode worksheet, string xml) {
            string localName = GetXmlRootLocalName(xml);
            return localName switch {
                "printOptions" or "pageMargins" or "pageSetup" => CreateElementWithAttributes(worksheet, localName, xml),
                "headerFooter" or "rowBreaks" or "colBreaks" or "cellWatches" or "ignoredErrors" => CreateWorksheetMetadataElement(worksheet, localName, xml),
                _ => default
            };
        }

        /// <summary>Creates the SpreadsheetML worksheet child with this name, carrying only the root attributes of <paramref name="xml"/>.</summary>
        private static OfficeXmlNode CreateElementWithAttributes(OfficeXmlNode worksheet, string localName, string xml) {
            OfficeXmlNode element = worksheet.CreateElement(SpreadsheetNamespaces.SpreadsheetML, localName);
            using var reader = System.Xml.XmlReader.Create(new StringReader(xml), new System.Xml.XmlReaderSettings {
                DtdProcessing = System.Xml.DtdProcessing.Prohibit,
                IgnoreComments = true,
                IgnoreProcessingInstructions = true,
                IgnoreWhitespace = true
            });

            if (!reader.Read() || reader.NodeType != System.Xml.XmlNodeType.Element) {
                return element;
            }

            if (reader.HasAttributes) {
                while (reader.MoveToNextAttribute()) {
                    if (reader.Prefix == "xmlns" || string.Equals(reader.Name, "xmlns", StringComparison.Ordinal)) {
                        continue;
                    }

                    SetMarkupAttribute(element, reader.Prefix, reader.LocalName, reader.NamespaceURI, reader.Value);
                }
            }

            return element;
        }

        private static ExcelGridFormula CreateCellFormulaFromXml(string xml) =>
            new ExcelGridFormula(ExcelGridMarkup.Parse(xml));


        private static ExcelCellValueType GetDirectTypedCellDataType(string dataType) {
            return dataType switch {
                "b" => ExcelCellValueType.Boolean,
                "d" => ExcelCellValueType.Date,
                "e" => ExcelCellValueType.Error,
                "inlineStr" => ExcelCellValueType.InlineString,
                "n" => ExcelCellValueType.Number,
                "s" => ExcelCellValueType.SharedString,
                "str" => ExcelCellValueType.String,
                _ => ExcelCellValueType.String
            };
        }

        private static string GetXmlRootLocalName(string xml) {
            if (string.IsNullOrWhiteSpace(xml)) {
                return string.Empty;
            }

            int start = 0;
            while (start < xml.Length && char.IsWhiteSpace(xml[start])) start++;
            if (start >= xml.Length || xml[start] != '<') {
                return string.Empty;
            }

            start++;
            if (start < xml.Length && xml[start] == '/') start++;
            int end = start;
            while (end < xml.Length && !char.IsWhiteSpace(xml[end]) && xml[end] != '>' && xml[end] != '/') end++;
            if (end <= start) {
                return string.Empty;
            }

            string qualifiedName = xml.Substring(start, end - start);
            int separator = qualifiedName.IndexOf(':');
            return separator >= 0 ? qualifiedName.Substring(separator + 1) : qualifiedName;
        }
    }
}
