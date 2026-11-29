using System.Data;
using OfficeIMO.Excel.OpenXml;
using System.Globalization;
using System.ComponentModel;
using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private bool TryRegisterDeferredDirectDataSetImport(
            DataSet dataSet,
            bool createTables,
            ExcelTableStyle tableStyle,
            bool includeHeaders,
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
                    includeHeaders,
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
            OpenDeferredSdkBeforeReadingRecordedChanges();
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
            if (sheetModel.IncludeHeaders) {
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
                    sheet.ApplyCellValueBufferToWorksheet(cellValueBuffer, sheet.MirroredCellCount, cancellationToken);
                    continue;
                }

                if (_keepMaterializedCellsInBuffers && TryMaterializeTypedCellsToCellValueBuffer(sheet, sheetModel, cancellationToken)) {
                    continue;
                }

                DirectWorksheetMetadata? preservedMetadata = sheetModel.Metadata;
                bool hasExistingTablePart = preserveExistingWorksheetStructure && sheet.WorksheetPart.TableDefinitionParts.Any();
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
                    var worksheet = sheet.WorksheetPart.Worksheet;
                    var sheetData = worksheet?.GetFirstChild<SheetData>();
                    IReadOnlyList<DirectOverlayCell> overlayCells = Array.Empty<DirectOverlayCell>();
                    if (sheetData != null) {
                        TryCaptureDirectWorksheetOverlayCells(
                            sheet,
                            sheetModel,
                            sheetData,
                            ReadWorkbookStyles(ExcelPartRef.FromSdk(_spreadSheetDocument.WorkbookPart)),
                            allowUnsupportedOverlayStyles: true,
                            out overlayCells,
                            out _);
                        sheetData.RemoveAllChildren();
                    }

                    preservedMetadata = MergeDirectMaterializationOverlayCells(preservedMetadata, overlayCells);
                } else {
                    ResetWorksheetForDirectDataSetMaterialization(sheet.WorksheetPart);
                }

                using var noLock = sheet.BeginNoLock();
                if (sheetModel.HasTable) {
                    string tableRange;
                    if (hasExistingTablePart) {
                        tableRange = sheet.TryInsertTabularRowSourceForDeferredMaterialization(
                            sheetModel.Table,
                            includeHeaders: sheetModel.IncludeHeaders,
                            ct: cancellationToken,
                            preserveMissingValues: sheetModel.OmitBlankCells)
                            ? sheetModel.Range
                            : string.Empty;
                    } else {
                        tableRange = sheet.InsertTabularRowSourceAsTableForDeferredMaterialization(
                            sheetModel.Table,
                            includeHeaders: sheetModel.IncludeHeaders,
                            tableName: sheetModel.TableName,
                            style: sheetModel.TableStyle,
                            includeAutoFilter: sheetModel.IncludeAutoFilter,
                            ct: cancellationToken,
                            preserveMissingValues: sheetModel.OmitBlankCells);
                    }

                    if (tableRange.Length == 0) {
                        tableRange = sheet.InsertDataTableAsTable(
                            sheetModel.Table.ToDataTable(preserveMissingValues: sheetModel.OmitBlankCells),
                            includeHeaders: sheetModel.IncludeHeaders,
                            tableName: sheetModel.TableName,
                            style: sheetModel.TableStyle,
                            includeAutoFilter: sheetModel.IncludeAutoFilter,
                            ct: cancellationToken);
                        if (!sheetModel.IncludeHeaders && tableRange.Length > 0) {
                            sheet.SetTableSchema(tableRange, sheetModel.Table.CreateColumnNameArray());
                        }
                    }

                    if (tableRange.Length > 0) {
                        sheet.SetTableStyle(
                            tableRange,
                            sheetModel.TableStyle,
                            sheetModel.ShowFirstColumn,
                            sheetModel.ShowLastColumn,
                            sheetModel.ShowRowStripes,
                            sheetModel.ShowColumnStripes);
                    }
                } else {
                    if (!sheet.TryInsertTabularRowSourceForDeferredMaterialization(
                        sheetModel.Table,
                        includeHeaders: sheetModel.IncludeHeaders,
                        ct: cancellationToken,
                        preserveMissingValues: sheetModel.OmitBlankCells)) {
                        sheet.InsertDataTable(
                            sheetModel.Table.ToDataTable(preserveMissingValues: sheetModel.OmitBlankCells),
                            includeHeaders: sheetModel.IncludeHeaders,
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
                        ct: cancellationToken);
                }

                ApplyDirectMaterializedColumnNumberFormats(sheet, sheetModel, cancellationToken);
                ApplyCapturedDirectWorksheetMetadata(
                    sheet.WorksheetPart.Worksheet!,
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

            int startRow = sheetModel.IncludeHeaders ? 2 : 1;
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
            Worksheet worksheet,
            DirectWorksheetMetadata? metadata,
            ExcelDateSystem dateSystem,
            CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            if (metadata == null || metadata.IsEmpty) {
                return;
            }

            if (!string.IsNullOrEmpty(metadata.SheetPropertiesXml)) {
                InsertWorksheetMetadataElement(worksheet, new SheetProperties(metadata.SheetPropertiesXml!), typeof(SheetDimension), typeof(SheetViews), typeof(SheetFormatProperties), typeof(Columns), typeof(SheetData));
            }

            if (!string.IsNullOrEmpty(metadata.SheetViewsXml)) {
                InsertWorksheetMetadataElement(worksheet, new SheetViews(metadata.SheetViewsXml!), typeof(SheetFormatProperties), typeof(Columns), typeof(SheetData));
            }

            if (!string.IsNullOrEmpty(metadata.SheetFormatPropertiesXml)) {
                InsertWorksheetMetadataElement(worksheet, CreateElementWithAttributes<SheetFormatProperties>(metadata.SheetFormatPropertiesXml!), typeof(Columns), typeof(SheetData));
            }

            if (!string.IsNullOrEmpty(metadata.SheetProtectionXml)) {
                InsertWorksheetMetadataElement(worksheet, CreateElementWithAttributes<SheetProtection>(metadata.SheetProtectionXml!), typeof(AutoFilter), typeof(DocumentFormat.OpenXml.Spreadsheet.ConditionalFormatting), typeof(DataValidations), typeof(TableParts));
            }

            if (!string.IsNullOrEmpty(metadata.AutoFilterXml)) {
                InsertWorksheetMetadataElement(worksheet, new AutoFilter(metadata.AutoFilterXml!), typeof(DocumentFormat.OpenXml.Spreadsheet.ConditionalFormatting), typeof(DataValidations), typeof(TableParts));
            }

            foreach (var conditionalFormattingXml in metadata.ConditionalFormattingXml) {
                cancellationToken.ThrowIfCancellationRequested();
                if (worksheet.Elements<DocumentFormat.OpenXml.Spreadsheet.ConditionalFormatting>()
                    .Any(existing => string.Equals(existing.OuterXml, conditionalFormattingXml, StringComparison.Ordinal))) {
                    continue;
                }

                InsertWorksheetMetadataElement(worksheet, new DocumentFormat.OpenXml.Spreadsheet.ConditionalFormatting(conditionalFormattingXml), false, typeof(DataValidations), typeof(TableParts));
            }

            if (!string.IsNullOrEmpty(metadata.DataValidationsXml)) {
                InsertWorksheetMetadataElement(worksheet, new DataValidations(metadata.DataValidationsXml!), typeof(TableParts));
            }

            foreach (var xml in metadata.PostDataValidationXml) {
                cancellationToken.ThrowIfCancellationRequested();
                var element = CreatePostDataValidationElement(xml);
                if (element != null) {
                    InsertWorksheetMetadataElement(worksheet, element, typeof(TableParts));
                }
            }

            if (!string.IsNullOrEmpty(metadata.DrawingXml)) {
                InsertWorksheetMetadataElement(worksheet, CreateElementWithAttributes<DocumentFormat.OpenXml.Spreadsheet.Drawing>(metadata.DrawingXml!), typeof(TableParts));
            }

            ApplyCapturedDirectOverlayCells(
                worksheet,
                metadata.OverlayCells,
                dateSystem,
                cancellationToken);
        }

        private static void ApplyCapturedDirectOverlayCells(
            Worksheet worksheet,
            IReadOnlyList<DirectOverlayCell> overlayCells,
            ExcelDateSystem dateSystem,
            CancellationToken cancellationToken) {
            if (overlayCells.Count == 0) {
                return;
            }

            SheetData sheetData = worksheet.GetFirstChild<SheetData>() ?? worksheet.AppendChild(new SheetData());
            foreach (var overlayCell in overlayCells.OrderBy(static cell => cell.Row).ThenBy(static cell => cell.Column)) {
                cancellationToken.ThrowIfCancellationRequested();
                if (overlayCell.IsDeleted) {
                    continue;
                }

                Row row = GetOrCreateDirectOverlayRow(sheetData, overlayCell.Row);
                Cell cell = GetOrCreateDirectOverlayCell(row, overlayCell.Row, overlayCell.Column);
                cell.StyleIndex = overlayCell.StyleIndex.HasValue ? overlayCell.StyleIndex.Value : null;
                ApplyCapturedDirectOverlayCellValue(cell, overlayCell.Value, dateSystem);
            }
        }

        private static Row GetOrCreateDirectOverlayRow(SheetData sheetData, int rowIndex) {
            Row? insertAfter = null;
            foreach (Row row in sheetData.Elements<Row>()) {
                uint currentIndex = row.RowIndex?.Value ?? 0U;
                if (currentIndex == (uint)rowIndex) {
                    return row;
                }

                if (currentIndex > (uint)rowIndex) {
                    break;
                }

                insertAfter = row;
            }

            var created = new Row { RowIndex = (uint)rowIndex };
            if (insertAfter == null) {
                var first = sheetData.Elements<Row>().FirstOrDefault();
                if (first == null) {
                    sheetData.Append(created);
                } else {
                    sheetData.InsertBefore(created, first);
                }
            } else if (insertAfter.NextSibling<Row>() == null) {
                sheetData.Append(created);
            } else {
                sheetData.InsertAfter(created, insertAfter);
            }

            return created;
        }

        private static Cell GetOrCreateDirectOverlayCell(Row row, int rowIndex, int columnIndex) {
            string reference = ExcelA1.CellReference(rowIndex, columnIndex);
            Cell? insertAfter = null;
            foreach (Cell cell in row.Elements<Cell>()) {
                if (string.Equals(cell.CellReference?.Value, reference, StringComparison.Ordinal)) {
                    return cell;
                }

                if (cell.CellReference?.Value is string currentReference
                    && currentReference.Length > 0
                    && GetDirectOverlayColumnIndex(currentReference) > columnIndex) {
                    break;
                }

                insertAfter = cell;
            }

            var created = new Cell { CellReference = reference };
            if (insertAfter == null) {
                var first = row.Elements<Cell>().FirstOrDefault();
                if (first == null) {
                    row.Append(created);
                } else {
                    row.InsertBefore(created, first);
                }
            } else if (insertAfter.NextSibling<Cell>() == null) {
                row.Append(created);
            } else {
                row.InsertAfter(created, insertAfter);
            }

            return created;
        }

        private static void ApplyCapturedDirectOverlayCellValue(Cell cell, object? value, ExcelDateSystem dateSystem) {
            cell.CellFormula = null;
            cell.InlineString = null;

            switch (value) {
                case null:
                case DBNull _:
                    cell.CellValue = new CellValue(string.Empty);
                    cell.DataType = CellValues.String;
                    break;
                case DirectFormulaCellValue formula:
                    cell.CellFormula = !string.IsNullOrEmpty(formula.FormulaXml)
                        ? CreateCellFormulaFromXml(formula.FormulaXml!)
                        : new CellFormula(formula.Formula);
                    cell.CellValue = formula.CachedValue != null ? new CellValue(formula.CachedValue) : null;
                    cell.DataType = null;
                    break;
                case DirectTypedCellValue typed:
                    cell.CellValue = typed.Value != null ? new CellValue(typed.Value) : null;
                    cell.DataType = GetDirectTypedCellDataType(typed.DataType);
                    cell.InlineString = !string.IsNullOrEmpty(typed.InlineStringXml)
                        ? CreateInlineStringFromXml(typed.InlineStringXml!)
                        : null;
                    break;
                case bool boolean:
                    cell.CellValue = new CellValue(boolean ? "1" : "0");
                    cell.DataType = CellValues.Boolean;
                    break;
                case decimal or long or ulong when CoerceValueHelper.TryGetWideNumberText(value, out string wideNumberText):
                    cell.CellValue = new CellValue(wideNumberText);
                    cell.DataType = CellValues.String;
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
                    cell.CellValue = new CellValue(Utilities.ExcelSanitizer.EncodeXString(System.Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty));
                    cell.DataType = CellValues.String;
                    break;
            }
        }

        private static void ApplyCapturedDirectOverlayNumber<T>(Cell cell, T value) where T : IFormattable =>
            ApplyCapturedDirectOverlayNumber(cell, value.ToString(null, CultureInfo.InvariantCulture));

        private static void ApplyCapturedDirectOverlayNumber(Cell cell, string text) {
            cell.CellValue = new CellValue(text);
            cell.DataType = CellValues.Number;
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

        private static void InsertWorksheetMetadataElement(Worksheet worksheet, DocumentFormat.OpenXml.OpenXmlElement element, params Type[] beforeTypes) {
            InsertWorksheetMetadataElement(worksheet, element, removeExistingSameType: true, beforeTypes);
        }

        private static void InsertWorksheetMetadataElement(Worksheet worksheet, DocumentFormat.OpenXml.OpenXmlElement element, bool removeExistingSameType, params Type[] beforeTypes) {
            if (removeExistingSameType) {
                foreach (var existing in worksheet.ChildElements.Where(child => child.GetType() == element.GetType()).ToList()) {
                    worksheet.RemoveChild(existing);
                }
            }

            foreach (var child in worksheet.ChildElements) {
                for (int i = 0; i < beforeTypes.Length; i++) {
                    if (beforeTypes[i].IsInstanceOfType(child)) {
                        worksheet.InsertBefore(element, child);
                        return;
                    }
                }
            }

            worksheet.Append(element);
        }

        private static DocumentFormat.OpenXml.OpenXmlElement? CreatePostDataValidationElement(string xml) {
            return GetXmlRootLocalName(xml) switch {
                "printOptions" => CreateElementWithAttributes<PrintOptions>(xml),
                "pageMargins" => CreateElementWithAttributes<PageMargins>(xml),
                "pageSetup" => CreateElementWithAttributes<PageSetup>(xml),
                "headerFooter" => new HeaderFooter(xml),
                "rowBreaks" => new RowBreaks(xml),
                "colBreaks" => new ColumnBreaks(xml),
                "cellWatches" => new CellWatches(xml),
                "ignoredErrors" => new DocumentFormat.OpenXml.Spreadsheet.IgnoredErrors(xml),
                _ => null
            };
        }

        private static T CreateElementWithAttributes<T>(string xml) where T : DocumentFormat.OpenXml.OpenXmlElement, new() {
            var element = new T();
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

                    element.SetAttribute(new DocumentFormat.OpenXml.OpenXmlAttribute(
                        reader.Prefix,
                        reader.LocalName,
                        reader.NamespaceURI,
                        reader.Value));
                }
            }

            return element;
        }

        private static CellFormula CreateCellFormulaFromXml(string xml) {
            var formula = new CellFormula();
            using var reader = System.Xml.XmlReader.Create(new StringReader(xml), new System.Xml.XmlReaderSettings {
                DtdProcessing = System.Xml.DtdProcessing.Prohibit,
                IgnoreComments = true,
                IgnoreProcessingInstructions = true,
                IgnoreWhitespace = true
            });

            if (!reader.Read() || reader.NodeType != System.Xml.XmlNodeType.Element) {
                return formula;
            }

            if (reader.HasAttributes) {
                while (reader.MoveToNextAttribute()) {
                    if (reader.Prefix == "xmlns" || string.Equals(reader.Name, "xmlns", StringComparison.Ordinal)) {
                        continue;
                    }

                    formula.SetAttribute(new DocumentFormat.OpenXml.OpenXmlAttribute(
                        reader.Prefix,
                        reader.LocalName,
                        reader.NamespaceURI,
                        reader.Value));
                }

                reader.MoveToElement();
            }

            formula.Text = reader.IsEmptyElement ? string.Empty : reader.ReadElementContentAsString();
            return formula;
        }

        private static InlineString CreateInlineStringFromXml(string xml) {
            try {
                return new InlineString(xml);
            } catch (ArgumentException) {
                return new InlineString();
            }
        }

        private static CellValues GetDirectTypedCellDataType(string dataType) {
            return dataType switch {
                "b" => CellValues.Boolean,
                "d" => CellValues.Date,
                "e" => CellValues.Error,
                "inlineStr" => CellValues.InlineString,
                "n" => CellValues.Number,
                "s" => CellValues.SharedString,
                "str" => CellValues.String,
                _ => CellValues.String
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
