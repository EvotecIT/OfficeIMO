using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Xml.Linq;
using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private string?[]?[] _movedCellReferences = Array.Empty<string?[]?>();

        /// <summary>
        /// Inserts blank worksheet rows immediately before <paramref name="firstRow"/> and shifts existing rows down.
        /// Formulas, defined names, tables, merges, comments, hyperlinks, validations, conditional formatting,
        /// sparklines, drawings, and chart references owned by the workbook are adjusted where supported.
        /// </summary>
        /// <param name="firstRow">The 1-based row before which new rows are inserted.</param>
        /// <param name="count">The number of rows to insert.</param>
        /// <exception cref="ArgumentOutOfRangeException">
        /// Thrown when the requested rows fall outside the worksheet row limit.
        /// </exception>
        /// <exception cref="InvalidOperationException">
        /// Thrown when content or a dependent reference would exceed the worksheet row limit, or when the insertion
        /// would split an array formula, data-table, or PivotTable output range, when the workbook uses R1C1 reference
        /// mode, or when the worksheet contains unsupported form controls, OLE objects, or single-cell XML mappings.
        /// </exception>
        public void InsertRows(int firstRow, int count = 1) {
            ValidateStructuralRowArguments(firstRow, count);
            void Insert() {
                MaterializeDeferredDataSetImportKeepingPendingCells();
                if (!CanShiftPendingCells()) MaterializeDeferredDataSetImportIfNeeded();
                ShiftRowsDown(firstRow, count);
                MarkRequiresSavePreparation();
            }

            if (_isBatchOperation || Locking.IsNoLock) Insert();
            else Locking.ExecuteWrite(_excelDocument.EnsureLock(), Insert);
        }

        /// <summary>
        /// Deletes worksheet rows starting at <paramref name="firstRow"/> and shifts following rows up.
        /// Formula references to cells fully removed by the operation become <c>#REF!</c>; partially overlapping
        /// ranges are reduced to the surviving cells.
        /// </summary>
        /// <param name="firstRow">The 1-based first row to delete.</param>
        /// <param name="count">The number of rows to delete.</param>
        /// <exception cref="ArgumentOutOfRangeException">
        /// Thrown when the requested rows fall outside the worksheet row limit.
        /// </exception>
        /// <exception cref="InvalidOperationException">
        /// Thrown when the deletion would remove an owned table boundary or intersect an array-formula, data-table,
        /// or PivotTable output range that cannot be rebuilt safely, when the workbook uses R1C1 reference mode,
        /// or when the worksheet contains unsupported form controls, OLE objects, or single-cell XML mappings.
        /// </exception>
        public void DeleteRows(int firstRow, int count = 1) {
            ValidateStructuralRowArguments(firstRow, count);
            using ExcelDocument.PendingRowDeleteScope scope = _excelDocument.EnterPendingRowDeletes(this);
            WriteLockConditional(() => {
                if (!TryDeferRowDeletion(firstRow, count)) RemoveRowsAndShiftUp(firstRow, count);
            });
        }

        /// <summary>Plans and transactionally inserts rows with bounded rollback and post-edit diagnostics.</summary>
        public ExcelMutationResult InsertRowsTransactional(
            int firstRow,
            int count = 1,
            ExcelMutationPlanOptions? options = null,
            System.Threading.CancellationToken cancellationToken = default) =>
            PlanInsertRows(firstRow, count, options).Apply(cancellationToken);

        /// <summary>Plans and transactionally deletes rows with bounded rollback and post-edit diagnostics.</summary>
        public ExcelMutationResult DeleteRowsTransactional(
            int firstRow,
            int count = 1,
            ExcelMutationPlanOptions? options = null,
            System.Threading.CancellationToken cancellationToken = default) =>
            PlanDeleteRows(firstRow, count, options).Apply(cancellationToken);

        internal void ApplyStructuralRowMutationPlan(
            ExcelRowMutationKind kind,
            int firstRow,
            int count,
            CancellationToken cancellationToken = default) {
            ValidateStructuralRowArguments(firstRow, count);
            void ApplyCore() {
                cancellationToken.ThrowIfCancellationRequested();
                MaterializeDeferredDataSetImportIfNeeded();
                cancellationToken.ThrowIfCancellationRequested();
                if (kind == ExcelRowMutationKind.Insert) {
                    ShiftRowsDown(firstRow, count, cancellationToken);
                } else {
                    RemoveRowsAndShiftUp(firstRow, count, cancellationToken);
                }
                cancellationToken.ThrowIfCancellationRequested();
                MarkRequiresSavePreparation();
            }

            if (_isBatchOperation || Locking.IsNoLock) {
                ApplyCore();
            } else {
                Locking.ExecuteWrite(_excelDocument.EnsureLock(), ApplyCore);
            }
        }

        private static void ValidateStructuralRowArguments(int firstRow, int count) {
            if (firstRow < 1 || firstRow > ExcelA1.MaxRows) {
                throw new ArgumentOutOfRangeException(nameof(firstRow), $"Row must be between 1 and {ExcelA1.MaxRows}.");
            }
            if (count < 1) {
                throw new ArgumentOutOfRangeException(nameof(count), "Row count must be greater than zero.");
            }
            if ((long)firstRow + count - 1L > ExcelA1.MaxRows) {
                throw new ArgumentOutOfRangeException(nameof(count), "The requested row block must fit inside the worksheet row limit.");
            }
        }

        private void ShiftRowsDown(int firstRow, int count, CancellationToken cancellationToken = default) {
            if (count <= 0) {
                return;
            }

            using ExcelWorksheetScan.FormulaScope formulaScope = ExcelWorksheetScan.BeginFormulaScope();
            cancellationToken.ThrowIfCancellationRequested();
            PreflightPendingDirectCellsForRowInsertion(firstRow, count);
            PreflightRowInsertion(firstRow, count);
            cancellationToken.ThrowIfCancellationRequested();
            MaterializeWorkbookSharedFormulasForStructuralEdit();
            ExcelWorksheetGrid? sheetData = GetOrCreateSheetData();

            if (sheetData != null) {
                NormalizeImplicitRowIndices(sheetData);
                foreach (ExcelGridRow row in sheetData.Rows) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (row.RowIndex.GetValueOrDefault() >= (uint)firstRow) {
                        MoveRow(row, checked((int)(row.RowIndex.GetValueOrDefault() + (uint)count)));
                    }
                }
            }

            cancellationToken.ThrowIfCancellationRequested();
            RewriteWorksheetFormulaReferences(firstRow, count);
            ShiftPendingCellsDown(firstRow, count);
            cancellationToken.ThrowIfCancellationRequested();
            RemapShiftedRowMetadata(firstRow, count, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            ShiftMergeCellsRows(firstRow, count);
            cancellationToken.ThrowIfCancellationRequested();
            InvalidateStructuralFormulaResults();
            ResetStructuralMutationCaches();
        }

        private void RemoveRowsAndShiftUp(int firstRow, int count, CancellationToken cancellationToken = default) {
            if (count <= 0) {
                return;
            }

            using ExcelWorksheetScan.FormulaScope formulaScope = ExcelWorksheetScan.BeginFormulaScope();
            cancellationToken.ThrowIfCancellationRequested();
            int lastRemovedRow = firstRow + count - 1;
            PreflightRowDeletion(firstRow, count);
            cancellationToken.ThrowIfCancellationRequested();
            MaterializeWorkbookSharedFormulasForStructuralEdit();
            ExcelWorksheetGrid? sheetData = GetOrCreateSheetData();
            if (sheetData != null) {
                NormalizeImplicitRowIndices(sheetData);
                foreach (ExcelGridRow row in sheetData.Rows.ToArray()) {
                    cancellationToken.ThrowIfCancellationRequested();
                    int rowIndex = checked((int)row.RowIndex!.Value);
                    if (rowIndex >= firstRow && rowIndex <= lastRemovedRow) {
                        row.ClearCompactCells();
                        foreach (ExcelGridCell cell in GetDomCells(row)) {
                            cancellationToken.ThrowIfCancellationRequested();
                            RemoveCellWithValueMetadataCleanup(cell);
                        }
                        row.Remove();
                    } else if (rowIndex > lastRemovedRow) {
                        MoveRow(row, rowIndex - count);
                    }
                }
                formulaScope.Refresh(GetOrCreateSheetData());
            }

            cancellationToken.ThrowIfCancellationRequested();
            RewriteDeletedWorksheetFormulaReferences(firstRow, lastRemovedRow, -count);
            cancellationToken.ThrowIfCancellationRequested();
            RemapDeletedRowMetadata(firstRow, lastRemovedRow, -count, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            ShiftMergeCellsRows(firstRow, -count, lastRemovedRow);
            cancellationToken.ThrowIfCancellationRequested();
            InvalidateStructuralFormulaResults();
            ResetStructuralMutationCaches();
        }

        /// <summary>Renumbers a row and its cells, updating the existing attribute values rather than replacing them.</summary>
        private void MoveRow(ExcelGridRow row, int newRowIndex) {
            NormalizeReadRuleRow(row);
            row.RowIndex = (uint)newRowIndex;
            // Stored cells take their reference from the row index, so only DOM cells are rewritten.
            foreach (ExcelGridCell cell in row.MarkupCells) {
                if (cell.Reference is not { Length: > 0 } reference) continue;
                int column = GetColumnIndex(reference);
                if (column > 0) cell.Reference = GetMovedCellReference(newRowIndex, column);
            }
        }

        /// <summary>Shares reference text between repeated row edits, which rewrite the same addresses for every row below.</summary>
        private string GetMovedCellReference(int row, int column) {
            if (row >= _movedCellReferences.Length) {
                Array.Resize(ref _movedCellReferences, Math.Max(row + 1, _movedCellReferences.Length * 2));
            }
            string?[]? columns = _movedCellReferences[row];
            if (columns == null || column >= columns.Length) {
                Array.Resize(ref columns, Math.Max(column + 1, columns == null ? 32 : columns.Length * 2));
                _movedCellReferences[row] = columns;
            }
            return columns[column] ??= BuildCellReference(row, column);
        }

        private void PreflightRowInsertion(int firstRow, int count) {
            ValidatePackageMutationReferenceSafety("Structural row edits");
            ValidateStructuralVmlControlSafety();
            ValidateRowInsertionAgainstArrayFormulas(firstRow);
            ValidateRowInsertionAgainstPivotOutputs(firstRow);
            ExcelWorksheetGrid? sheetData = GetOrCreateSheetData();
            uint maxShiftedRow = GetMaximumEffectiveRowIndex(sheetData, firstRow);
            if (maxShiftedRow > 0U && (long)maxShiftedRow + count > ExcelA1.MaxRows) {
                throw new InvalidOperationException("Inserting rows would move worksheet content beyond Excel's row limit.");
            }
            ValidateWorkbookSharedFormulasForStructuralEdit();
            ValidateStructuralRowReferenceCapacity(firstRow, count);
        }

        private void PreflightRowDeletion(int firstRow, int count) {
            int lastRemovedRow = firstRow + count - 1;
            ValidatePackageMutationReferenceSafety("Structural row edits");
            ValidateStructuralVmlControlSafety();
            ValidateRowDeletionAgainstOwnedRanges(firstRow, lastRemovedRow);
            ValidateWorkbookSharedFormulasForStructuralEdit();
        }

        private void ValidateRowInsertionAgainstArrayFormulas(int firstRow) {
            foreach (ExcelGridFormula formula in ExcelWorksheetScan.CellFormulas(GetOrCreateSheetData())
                .Where(item => item.FormulaType == ExcelFormulaKind.Array
                    || item.FormulaType == ExcelFormulaKind.DataTable)) {
                if (formula.Reference is not string reference
                    || !ExcelA1.TryParseRange(
                        reference.Replace("$", string.Empty),
                        out int arrayFirstRow,
                        out _,
                        out int arrayLastRow,
                        out _)) {
                    continue;
                }

                if (firstRow > arrayFirstRow && firstRow <= arrayLastRow) {
                    string formulaKind = formula.FormulaType == ExcelFormulaKind.DataTable
                        ? "data-table"
                        : "array formula";
                    throw new InvalidOperationException(
                        $"Cannot insert rows through {formulaKind} range '{reference}'. Insert before or after the complete range.");
                }
            }
        }

        private void ValidateRowDeletionAgainstOwnedRanges(int firstDeletedRow, int lastDeletedRow) {
            foreach (ExcelGridFormula formula in ExcelWorksheetScan.CellFormulas(GetOrCreateSheetData())
                .Where(item => item.FormulaType == ExcelFormulaKind.Array
                    || item.FormulaType == ExcelFormulaKind.DataTable)) {
                if (formula.Reference is not string reference
                    || !ExcelA1.TryParseRange(
                        reference.Replace("$", string.Empty),
                        out int ownedFirstRow,
                        out _,
                        out int ownedLastRow,
                        out _)) {
                    continue;
                }

                bool deletesOwner = ownedFirstRow >= firstDeletedRow && ownedFirstRow <= lastDeletedRow;
                bool deletesWholeRange = firstDeletedRow <= ownedFirstRow && lastDeletedRow >= ownedLastRow;
                if (deletesOwner && !deletesWholeRange) {
                    string formulaKind = formula.FormulaType == ExcelFormulaKind.DataTable
                        ? "data-table"
                        : "array formula";
                    throw new InvalidOperationException(
                        $"Cannot delete the owner row of {formulaKind} range '{reference}' while part of the range survives.");
                }
            }

            foreach (ExcelPartRef tablePart in ExcelPartRef.WorksheetForMetadata(this).PartsOfKind(ExcelPartKind.Table)) {
                OfficeXmlNode table = tablePart.Root;
                if (table.Attribute("ref") is not string reference
                    || !ExcelA1.TryParseRange(
                        reference.Replace("$", string.Empty),
                        out int tableFirstRow,
                        out _,
                        out int tableLastRow,
                        out _)) {
                    continue;
                }

                string tableName = table.Attribute("name") ?? table.Attribute("displayName") ?? reference;
                if (firstDeletedRow <= tableFirstRow && lastDeletedRow >= tableLastRow) {
                    throw new InvalidOperationException(
                        $"Cannot delete the complete range of table '{tableName}'. Remove the table first.");
                }

                bool hasHeaderRow = (table.UInt32Attribute("headerRowCount") ?? 1U) > 0U;
                if (hasHeaderRow && tableFirstRow >= firstDeletedRow && tableFirstRow <= lastDeletedRow) {
                    throw new InvalidOperationException(
                        $"Cannot delete the header row of table '{tableName}'. Remove or resize the table first.");
                }

                bool hasTotalsRow = HasActiveTotalsRow(table);
                if (hasTotalsRow && tableLastRow >= firstDeletedRow && tableLastRow <= lastDeletedRow) {
                    throw new InvalidOperationException(
                        $"Cannot delete the totals row of table '{tableName}'. Disable totals or resize the table first.");
                }
            }

            foreach (var cachePart in GetWorkbookPivotCacheDefinitionParts()) {
                PivotXml.WorksheetSource? source = cachePart.ReadPivotXml<PivotXml.PivotCacheDefinition>()?.CacheSource?.WorksheetSource;
                if (source?.Reference is string reference
                    && string.IsNullOrWhiteSpace(source.Id)
                    && string.Equals(source.Sheet, Name, StringComparison.OrdinalIgnoreCase)
                    && ExcelA1.TryParseRange(
                        reference.Replace("$", string.Empty),
                        out int sourceFirstRow,
                        out _,
                        out _,
                        out _)
                    && sourceFirstRow >= firstDeletedRow
                    && sourceFirstRow <= lastDeletedRow) {
                    throw new InvalidOperationException(
                        $"Cannot delete the header row of pivot cache source range '{reference}'. Update or remove the pivot source first.");
                }
                if (string.IsNullOrWhiteSpace(source?.Id)
                    && source?.Name is string sourceName) {
                    bool resolvedNamedSource = TryResolveDefinedNameRange(
                            sourceName,
                            currentRow: null,
                            out ExcelSheet sourceSheet,
                            out int namedSourceFirstRow,
                            out _,
                            out _,
                            out _);
                    bool deletesResolvedHeader = resolvedNamedSource
                        && (ExcelPartRef.WorksheetForMetadata(sourceSheet) == ExcelPartRef.WorksheetForMetadata(this)
                            || string.Equals(sourceSheet.Name, Name, StringComparison.OrdinalIgnoreCase))
                        && namedSourceFirstRow >= firstDeletedRow
                        && namedSourceFirstRow <= lastDeletedRow;
                    if (deletesResolvedHeader
                        || (!resolvedNamedSource && UnresolvedNamedPivotSourceBecomesInvalid(
                            sourceName,
                            firstDeletedRow,
                            lastDeletedRow))) {
                        throw new InvalidOperationException(
                            $"Cannot delete the header row of named pivot cache source '{sourceName}'. Update or remove the pivot source first.");
                    }
                }

                foreach (PivotXml.RangeSet rangeSet in cachePart.ReadPivotXml<PivotXml.PivotCacheDefinition>()?.CacheSource?
                    .Consolidation?.RangeSets?.Elements<PivotXml.RangeSet>() ?? Enumerable.Empty<PivotXml.RangeSet>()) {
                    if (string.IsNullOrWhiteSpace(rangeSet.Id)
                        && string.Equals(rangeSet.Sheet, Name, StringComparison.OrdinalIgnoreCase)
                        && rangeSet.Reference is string consolidationReference
                        && ExcelA1.TryParseRange(
                            consolidationReference.Replace("$", string.Empty),
                            out int consolidationFirstRow,
                            out _,
                            out int consolidationLastRow,
                            out _)
                        && firstDeletedRow <= consolidationFirstRow
                        && lastDeletedRow >= consolidationLastRow) {
                        throw new InvalidOperationException(
                            $"Cannot delete the complete consolidation source range '{consolidationReference}' of a pivot cache. Update or remove the pivot source first.");
                    }
                }
            }

            foreach (ExcelPartRef pivotPart in ExcelPartRef.WorksheetForMetadata(this).PartsOfKind(ExcelPartKind.Pivot)) {
                string? reference = pivotPart.ReadPivotXml<PivotXml.PivotTableDefinition>()?.Location?.Reference;
                if (reference == null
                    || !ExcelA1.TryParseRange(reference.Replace("$", string.Empty), out int pivotFirstRow, out _, out int pivotLastRow, out _)) {
                    continue;
                }

                if (firstDeletedRow <= pivotLastRow && lastDeletedRow >= pivotFirstRow) {
                    throw new InvalidOperationException(
                        $"Cannot delete rows through pivot table output range '{reference}'. Remove or move the pivot table first.");
                }
            }

            ValidateConnectionParameterDeletion(firstDeletedRow, lastDeletedRow);
        }

        private void ValidateRowInsertionAgainstPivotOutputs(int firstRow) {
            foreach (ExcelPartRef pivotPart in ExcelPartRef.WorksheetForMetadata(this).PartsOfKind(ExcelPartKind.Pivot)) {
                string? reference = pivotPart.ReadPivotXml<PivotXml.PivotTableDefinition>()?.Location?.Reference;
                if (reference != null
                    && ExcelA1.TryParseRange(reference.Replace("$", string.Empty), out int pivotFirstRow, out _, out int pivotLastRow, out _)
                    && firstRow > pivotFirstRow
                    && firstRow <= pivotLastRow) {
                    throw new InvalidOperationException(
                        $"Cannot insert rows through pivot table output range '{reference}'. Insert before or after the pivot table.");
                }
            }
        }

        private bool UnresolvedNamedPivotSourceBecomesInvalid(
            string sourceName,
            int firstDeletedRow,
            int lastDeletedRow) {
            var catalog = new FormulaDefinedNameResolutionCatalog(this);
            int? localSheetIndex = catalog.TryGetSheet(Name, out int sheetIndex, out _)
                ? sheetIndex
                : null;
            if (!catalog.TryGetDefinedName(
                    localSheetIndex,
                    sourceName,
                    allowGlobal: true,
                    out ExcelFormulaDefinedName definedName,
                    out _)) {
                return false;
            }

            int rowDelta = -(lastDeletedRow - firstDeletedRow + 1);
            string formula = definedName.Text ?? string.Empty;
            if (formula.Length == 0 || formula.IndexOf("#REF!", StringComparison.OrdinalIgnoreCase) >= 0) {
                return false;
            }

            string rewritten = RewriteDeletedFormulaReferences(
                formula,
                firstDeletedRow,
                lastDeletedRow,
                rowDelta,
                Name);
            return rewritten.IndexOf("#REF!", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private static uint GetMaximumEffectiveRowIndex(ExcelWorksheetGrid? sheetData, int firstRow) {
            uint maximum = 0U;
            uint previous = 0U;
            foreach (ExcelGridRow row in sheetData?.Rows ?? Enumerable.Empty<ExcelGridRow>()) {
                uint effective = GetEffectiveRowIndex(row, previous);
                if (effective >= (uint)firstRow && effective > maximum) {
                    maximum = effective;
                }
                previous = effective;
            }
            return maximum;
        }

        private static void NormalizeImplicitRowIndices(ExcelWorksheetGrid sheetData) {
            uint previous = 0U;
            foreach (ExcelGridRow row in sheetData.Rows) {
                uint effective = GetEffectiveRowIndex(row, previous);
                if (row.RowIndex != effective) row.RowIndex = effective;
                previous = effective;
            }
        }

        private static uint GetEffectiveRowIndex(ExcelGridRow row, uint previous) {
            if (row.RowIndex is uint explicitIndex && explicitIndex > 0U) {
                return explicitIndex;
            }

            foreach (ExcelGridCell cell in row.MarkupCells) {
                if (cell.Reference is string reference
                    && TryParseReference(reference, out var bounds)
                    && bounds.r1 > 0) {
                    return (uint)bounds.r1;
                }
            }

            return checked(previous + 1U);
        }

        private void ValidateStructuralRowReferenceCapacity(int firstRow, int count) {
            ExcelPartRef workbook = ExcelPartRef.Workbook(_excelDocument);
            ExcelPartRef mutatedPart = ExcelPartRef.WorksheetForMetadata(this);
            foreach ((OfficeXmlNode entry, ExcelPartRef worksheetPart) in ReadStructuralWorksheetBindings(workbook)) {
                bool rewriteUnqualified = worksheetPart == mutatedPart || string.Equals(entry.Attribute("name"), Name, StringComparison.OrdinalIgnoreCase);
                ExcelSheet formulaSheet = worksheetPart == mutatedPart
                    ? this : new ExcelSheet(_excelDocument, workbook, entry, registerSheetWrapper: false);
                foreach (string formula in formulaSheet.ResolveSharedFormulaTextsForStructuralValidation()) {
                    ThrowIfFormulaReferenceOverflows(formula, firstRow, count, rewriteUnqualified);
                }

                OfficeXmlNode worksheet = formulaSheet.WorksheetMetadataRoot;
                foreach (string formula in formulaSheet.ReadRuleFormulasForFirstCell(static (_, references) => FirstRuleCells(references))) {
                    ThrowIfFormulaReferenceOverflows(formula, firstRow, count, rewriteUnqualified);
                }
                foreach (OfficeXmlNode formula in ReadOtherWorksheetStructuralFormulas(worksheet)) {
                    if (!ExcelDocument.IsInRule(formula)) ThrowIfFormulaReferenceOverflows(formula.InnerText, firstRow, count, rewriteUnqualified);
                }
                foreach (OfficeXmlNode group in FindSparklineGroups(worksheet)) {
                    ThrowIfFormulaReferenceOverflows(group.Child(ExcelFormulaNamespace, "f").InnerText, firstRow, count, rewriteUnqualified);
                    foreach (OfficeXmlNode sparkline in FindSparklines(group)) {
                        ThrowIfFormulaReferenceOverflows(sparkline.Child(ExcelFormulaNamespace, "f").InnerText, firstRow, count, rewriteUnqualified);
                    }
                }
                foreach (OfficeXmlNode hyperlink in SelectedWorksheetMetadataChildren(worksheet, "hyperlinks")
                    .SelectMany(group => SelectedWorksheetMetadataChildren(group, "hyperlink"))) {
                    if (string.IsNullOrWhiteSpace(hyperlink.Attribute(OfficeXmlNamespaces.Relationships, "id")))
                        ThrowIfFormulaReferenceOverflows(hyperlink.Attribute("location"), firstRow, count, rewriteUnqualified);
                }

                foreach (OfficeXmlNode source in DataConsolidationCollections(worksheet)
                    .SelectMany(LocalDataConsolidationSources)) {
                    ValidateReferenceListDoesNotOverflow(source.Attribute("ref"), firstRow, count);
                }

                foreach (ExcelPartRef table in worksheetPart.PartsOfKind(ExcelPartKind.Table)) {
                    foreach (OfficeXmlNode formula in ReadTableColumnFormulas(table.Root)) {
                        ThrowIfFormulaReferenceOverflows(formula.InnerText, firstRow, count, rewriteUnqualified);
                    }
                }
                ValidateChartFormulaCapacity(worksheetPart.Drawings, firstRow, count, rewriteUnqualifiedReferences: worksheetPart == mutatedPart);
                ValidateDrawingShapeTextLinkCapacity(worksheetPart.Drawings, firstRow, count, rewriteUnqualifiedReferences: worksheetPart == mutatedPart);

            }

            ValidatePivotReferenceCapacity(firstRow, count);
            ValidateConnectionParameterCapacity(firstRow, count);

            foreach (ExcelPartRef chartsheet in ExcelPartRef.ChartsheetParts(_excelDocument)) {
                ValidateChartFormulaCapacity(chartsheet.Drawings, firstRow, count, rewriteUnqualifiedReferences: false);
                ValidateDrawingShapeTextLinkCapacity(chartsheet.Drawings, firstRow, count, rewriteUnqualifiedReferences: false);
            }

            List<OfficeXmlNode> sheets = workbook.Root.Child(WorksheetMarkup, "sheets").Children(WorksheetMarkup, "sheet").ToList();
            int mutatedSheetIndex = sheets.FindIndex(sheet => string.Equals(sheet.Attribute("name"), Name, StringComparison.OrdinalIgnoreCase));
            foreach (OfficeXmlNode name in workbook.Root.Child(WorksheetMarkup, "definedNames").Children(WorksheetMarkup, "definedName")) {
                ThrowIfFormulaReferenceOverflows(name.InnerText, firstRow, count,
                    mutatedSheetIndex >= 0 && name.UInt32Attribute("localSheetId") == (uint)mutatedSheetIndex);
            }

            OfficeXmlNode worksheetMarkup = WorksheetMetadataRoot;
            ValidateReferenceAttributesDoNotOverflow(worksheetMarkup, firstRow, count, checkOwnedWorksheetReferencesSeparately: true);
            foreach (ExcelGridFormula dataTableFormula in ExcelWorksheetScan.CellFormulas(GetOrCreateSheetData())
                .Where(formula => formula.FormulaType == ExcelFormulaKind.DataTable)) {
                ValidateReferenceListDoesNotOverflow(dataTableFormula.Markup.Attribute("r1"), firstRow, count);
                ValidateReferenceListDoesNotOverflow(dataTableFormula.Markup.Attribute("r2"), firstRow, count);
            }
            foreach (OfficeXmlNode cellWatch in StructuralWorksheetMarkup(worksheetMarkup, "cellWatch")) {
                ValidateReferenceListDoesNotOverflow(cellWatch.Attribute("r"), firstRow, count);
            }
            foreach (OfficeXmlNode input in StructuralWorksheetMarkup(worksheetMarkup, "inputCells")) {
                ValidateReferenceListDoesNotOverflow(input.Attribute("r"), firstRow, count);
            }
            OfficeXmlNode viewRoot = WorksheetMetadataRoot;
            // A selection without room to move stays where it is.
            foreach (string? reference in WorksheetViewReferenceNodes(viewRoot).Where(static node => node.LocalName != "selection").SelectMany(WorksheetViewReferences)) {
                ValidateReferenceListDoesNotOverflow(reference, firstRow, count);
            }
            foreach (string? reference in WorksheetSortStates(viewRoot).SelectMany(SortStateReferences)) {
                ValidateReferenceListDoesNotOverflow(reference, firstRow, count);
            }
            foreach (ExcelPartRef part in NamedSheetViewParts()) {
                foreach (OfficeXmlNode filter in NamedSheetViewFilters(part.Root)) {
                    ValidateReferenceListDoesNotOverflow(filter.Attribute("ref"), firstRow, count);
                }
            }
            foreach (ExcelPartRef part in ExcelPackageQueryTableParts.Enumerate(ExcelPartRef.WorksheetForMetadata(this))) {
                foreach (string? reference in QueryTableSortStates(part.Root).SelectMany(SortStateReferences)) {
                    ValidateReferenceListDoesNotOverflow(reference, firstRow, count);
                }
            }
            foreach (OfficeXmlNode smartTag in SmartTagGroups(viewRoot).SelectMany(SmartTagEntries)) {
                ValidateReferenceListDoesNotOverflow(smartTag.Attribute("r"), firstRow, count);
            }
            foreach (OfficeXmlNode item in workbook.Root.ContentDescendants(WorksheetMarkup, "webPublishItem")) {
                if (item.Attribute("sourceType") == "range"
                    && string.Equals(item.Attribute("sourceObject"), Name, StringComparison.OrdinalIgnoreCase)) {
                    ValidateReferenceListDoesNotOverflow(item.Attribute("sourceRef"), firstRow, count);
                }
            }
            foreach (ExcelPartRef table in mutatedPart.PartsOfKind(ExcelPartKind.Table)) {
                foreach (string? reference in TableRangeReferences(table.Root)) ValidateReferenceListDoesNotOverflow(reference, firstRow, count);
            }
            ValidateReferenceAttributesDoNotOverflow(mutatedPart.FirstPartOfKind(ExcelPartKind.WorksheetComments).Root, firstRow, count);
            foreach (ExcelPartRef comments in mutatedPart.PartsOfKind(ExcelPartKind.ThreadedComments)) {
                ValidateReferenceAttributesDoNotOverflow(comments.Root, firstRow, count);
            }
            foreach (OfficeXmlNode reference in ReadExtendedStructuralReferenceNodes(worksheetMarkup)) {
                ValidateReferenceListDoesNotOverflow(reference.InnerText, firstRow, count);
            }

            foreach (OfficeXmlNode pageBreak in StructuralPageBreakNodes(WorksheetMetadataRoot, isRowBreak: true)) {
                if (pageBreak.UInt32Attribute("id") is uint row && row <= ExcelA1.MaxRows
                    && row >= firstRow && (long)row + count > ExcelA1.MaxRows) {
                    throw new InvalidOperationException("Inserting rows would move a page break beyond Excel's row limit.");
                }
            }

            const int drawingNamespace = OfficeXmlNamespaces.SpreadsheetDrawing;
            bool IsAffectedMarker(OfficeXmlNode marker) =>
                int.TryParse(marker.Child(drawingNamespace, "row").InnerText, out int row) && row + 1 >= firstRow;
            foreach (OfficeXmlNode marker in ReadStructuralDrawingMarkers(mutatedPart.Drawings.Root, allDrawingBranches: true)) {
                if (DrawingMarkerMovesWithPlacement(marker, IsAffectedMarker)
                    && int.TryParse(marker.Child(drawingNamespace, "row").InnerText, out int zeroBasedRow)
                    && zeroBasedRow + 1 >= firstRow
                    && (long)zeroBasedRow + (IsZeroOffsetDrawingBoundary(marker) ? 0L : 1L) + count > ExcelA1.MaxRows) {
                    throw new InvalidOperationException("Inserting rows would move a drawing anchor beyond Excel's row limit.");
                }
            }

            ValidateCommentVmlAnchorCapacity(firstRow, count);
        }

        private void ValidatePivotReferenceCapacity(int firstRow, int count) {
            foreach (ExcelPartRef cachePart in GetWorkbookPivotCacheDefinitionParts()) {
                PivotXml.WorksheetSource? source = cachePart.ReadPivotXml<PivotXml.PivotCacheDefinition>()?.CacheSource?.WorksheetSource;
                if (source != null
                    && string.IsNullOrWhiteSpace(source.Id)
                    && string.Equals(source.Sheet, Name, StringComparison.OrdinalIgnoreCase)) {
                    ValidateReferenceListDoesNotOverflow(source.Reference, firstRow, count);
                }
                foreach (PivotXml.RangeSet rangeSet in cachePart.ReadPivotXml<PivotXml.PivotCacheDefinition>()?.CacheSource?
                    .Consolidation?.RangeSets?.Elements<PivotXml.RangeSet>() ?? Enumerable.Empty<PivotXml.RangeSet>()) {
                    if (string.IsNullOrWhiteSpace(rangeSet.Id)
                        && string.Equals(rangeSet.Sheet, Name, StringComparison.OrdinalIgnoreCase)) {
                        ValidateReferenceListDoesNotOverflow(rangeSet.Reference, firstRow, count);
                    }
                }
            }

            foreach (ExcelPartRef pivotPart in ExcelPartRef.WorksheetForMetadata(this).PartsOfKind(ExcelPartKind.Pivot)) {
                ValidateReferenceListDoesNotOverflow(
                    pivotPart.ReadPivotXml<PivotXml.PivotTableDefinition>()?.Location?.Reference,
                    firstRow,
                    count);
            }
        }

        private void ValidateConnectionParameterCapacity(int firstRow, int count) {
            HashSet<uint> connectionIds = GetWorksheetQueryConnectionIds(ExcelPartRef.WorksheetForMetadata(this));
            foreach (WorkbookConnectionRoot root in LoadWorkbookConnectionRoots()) {
                foreach (OfficeXmlNode connection in root.Connections) {
                    foreach (OfficeXmlNode parameter in EnumerateConnectionParameters(connection)) {
                        if (parameter.Attribute("cell") is string text
                            && ExcelReference.TryParse(text, out ExcelReference? reference)
                            && ConnectionParameterTargetsCurrentSheet(connection, reference!, connectionIds)) {
                            ValidateReferenceListDoesNotOverflow(text, firstRow, count);
                        }
                    }
                }
            }
        }

        private void ValidateConnectionParameterDeletion(int firstDeletedRow, int lastDeletedRow) {
            HashSet<uint> connectionIds = GetWorksheetQueryConnectionIds(ExcelPartRef.WorksheetForMetadata(this));
            foreach (WorkbookConnectionRoot root in LoadWorkbookConnectionRoots()) {
                foreach (OfficeXmlNode connection in root.Connections) {
                    foreach (OfficeXmlNode parameter in EnumerateConnectionParameters(connection)) {
                        if (parameter.Attribute("cell") is not string reference
                            || !ExcelReference.TryParse(reference, out ExcelReference? parsed)
                            || !ConnectionParameterTargetsCurrentSheet(connection, parsed!, connectionIds)
                            || !TryParseReference(reference, out var bounds)
                            || bounds.r1 < firstDeletedRow
                            || bounds.r1 > lastDeletedRow) {
                            continue;
                        }

                        throw new InvalidOperationException(
                            $"Cannot delete cell-backed connection parameter reference '{reference}'. Update or remove the parameter first.");
                    }
                }
            }
        }

        private void ValidateCommentVmlAnchorCapacity(int firstRow, int count) {
            XNamespace excelNamespace = "urn:schemas-microsoft-com:office:excel";
            foreach (ExcelPartRef vmlPart in ExcelPartRef.WorksheetForMetadata(this).PartsOfKind(ExcelPartKind.VmlDrawing)) {
                XDocument document = LoadOrCreateVmlDocument(vmlPart);
                foreach (XElement clientData in document.Descendants(excelNamespace + "ClientData")
                    .Where(element => string.Equals(
                        element.Attribute("ObjectType")?.Value,
                        "Note",
                        StringComparison.OrdinalIgnoreCase))) {
                    VmlAnchorPlacement placement = GetVmlAnchorPlacement(clientData, excelNamespace);
                    if (placement == VmlAnchorPlacement.Absolute) {
                        continue;
                    }
                    if (!TryParseVmlAnchor(clientData.Element(excelNamespace + "Anchor"), out int[] values)) {
                        continue;
                    }

                    if (placement == VmlAnchorPlacement.OneCell) {
                        int oneBasedFromRow = values[2] + 1;
                        if (oneBasedFromRow >= firstRow
                            && (long)values[6] + count >= ExcelA1.MaxRows) {
                            throw new InvalidOperationException(
                                "Inserting rows would move a comment note anchor beyond Excel's row limit.");
                        }
                        continue;
                    }

                    int firstSpannedRow = values[2] + 1;
                    int lastSpannedRow = values[6];
                    if (lastSpannedRow >= firstSpannedRow
                        && TryRemapShiftedReferenceRows(
                            (firstSpannedRow, 1, lastSpannedRow, 1),
                            firstRow,
                            count,
                            lastDeletedRow: null,
                            out var remappedRows)
                        && (remappedRows == null || remappedRows.Value.r2 >= ExcelA1.MaxRows)) {
                        throw new InvalidOperationException(
                            "Inserting rows would move a comment note anchor beyond Excel's row limit.");
                    }
                }
            }
        }

        private static bool IsZeroOffsetDrawingBoundary(OfficeXmlNode marker) {
            const int drawingNamespace = OfficeXmlNamespaces.SpreadsheetDrawing;
            return marker.Is(drawingNamespace, "to") && long.TryParse(marker.Child(drawingNamespace, "rowOff").InnerText,
                System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out long rowOffset) && rowOffset == 0L;
        }

        private void ValidateChartFormulaCapacity(ExcelPartRef drawings, int firstRow, int count, bool rewriteUnqualifiedReferences) {
            foreach ((_, ExcelPartRef part) in drawings.Parts) {
                if (part.Kind is not (ExcelPartKind.Chart or ExcelPartKind.ExtendedChart)) continue;
                foreach (OfficeXmlNode formula in ExcelDocument.ReadSchemaFormulaLeaves(part.Root)) {
                    ThrowIfFormulaReferenceOverflows(formula.InnerText, firstRow, count, rewriteUnqualifiedReferences);
                }
            }
        }

        private void ValidateDrawingShapeTextLinkCapacity(ExcelPartRef drawings, int firstRow, int count, bool rewriteUnqualifiedReferences) {
            foreach (OfficeXmlNode shape in ReadSelectedStructuralMarkup(drawings.Root)) {
                if (shape.Is(OfficeXmlNamespaces.SpreadsheetDrawing, "sp"))
                    ThrowIfFormulaReferenceOverflows(shape.Attribute("textlink"), firstRow, count, rewriteUnqualifiedReferences);
            }
        }

        private void ThrowIfFormulaReferenceOverflows(
            string? formula,
            int firstRow,
            int count,
            bool rewriteUnqualifiedReferences) {
            if (formula is not string formulaText || formulaText.Length == 0) {
                return;
            }

            bool overflow = ExcelFormulaReferenceRewriter.FindReferences(formulaText).Any(match => {
                if (IsFormulaFunctionReferenceToken(formulaText, match)
                    || !CanRewriteFormulaReference(match.Reference, Name, rewriteUnqualifiedReferences)
                    || match.Reference.Kind == ExcelReferenceKind.WholeColumn) return false;
                int last = Math.Max(match.Reference.Start.Row, match.Reference.End.Row);
                return last >= firstRow && (long)last + count > ExcelA1.MaxRows;
            });

            if (overflow) {
                throw new InvalidOperationException("Inserting rows would move a formula reference beyond Excel's row limit.");
            }
        }

        private static void ValidateReferenceAttributesDoNotOverflow(
            OfficeXmlNode root, int firstRow, int count, bool checkOwnedWorksheetReferencesSeparately = false) {
            foreach (OfficeXmlNode element in ReadSelectedStructuralMarkup(root).Prepend(root)) {
                if (element.NamespaceUri != root.NamespaceUri || element.LocalName is ("dimension" or "dataRef")) continue;
                if (checkOwnedWorksheetReferencesSeparately && element.LocalName is ("selection" or "sortState" or "sortCondition")) continue;
                ValidateReferenceListDoesNotOverflow(element.Attribute("ref"), firstRow, count);
                ValidateReferenceListDoesNotOverflow(element.Attribute("sqref"), firstRow, count);
            }
        }

        private static IEnumerable<OfficeXmlNode> ReadExtendedStructuralReferenceNodes(OfficeXmlNode worksheet) {
            foreach (OfficeXmlNode extensionList in SelectedWorksheetMetadataChildren(worksheet, "extLst")) {
                foreach (OfficeXmlNode extension in extensionList.Children(WorksheetMarkup, "ext")) {
                    string? uri = extension.Attribute("uri");
                    if (!string.Equals(uri, ExcelExtensionUris.Sparklines, StringComparison.OrdinalIgnoreCase)
                        && !string.Equals(uri, ExcelExtensionUris.ConditionalFormatting, StringComparison.OrdinalIgnoreCase)
                        && !string.Equals(uri, ExcelExtensionUris.DataValidation, StringComparison.OrdinalIgnoreCase)
                        && !string.Equals(uri, ExcelExtensionUris.IgnoredErrors, StringComparison.OrdinalIgnoreCase)) continue;
                    foreach (OfficeXmlNode reference in ReadSelectedStructuralMarkup(extension)) {
                        if (reference.Is(ExcelFormulaNamespace, "sqref")) yield return reference;
                    }
                }
            }
        }

        private static void ValidateReferenceListDoesNotOverflow(string? referenceList, int firstRow, int count) {
            if (FindOverflowingReference(referenceList, firstRow, count) is { } part) {
                throw new InvalidOperationException($"Inserting rows would move reference '{part}' beyond Excel's row limit.");
            }
        }

        /// <summary>Finds a reference that has no room to move when rows are inserted.</summary>
        private static string? FindOverflowingReference(string? referenceList, int firstRow, int count) {
            if (string.IsNullOrWhiteSpace(referenceList)) return null;
            foreach (ReferenceListPart part in SplitReferenceList(referenceList!)) {
                if (TryParseReference(part, out var bounds) && bounds.r2 >= firstRow && (long)bounds.r2 + count > ExcelA1.MaxRows) return part.ToString();
            }
            return null;
        }

        private void InvalidateStructuralFormulaResults() {
            ExcelPartRef mutatedPart = ExcelPartRef.WorksheetForMetadata(this);
            foreach (ExcelPartRef worksheetPart in ExcelPartRef.WorksheetParts(_excelDocument)) {
                ExcelSheet owner = worksheetPart == mutatedPart ? this : _excelDocument.GetWorksheetForPart(worksheetPart);
                bool changed = false;
                foreach (ExcelGridFormula formula in ExcelWorksheetScan.CellFormulas(owner.GetOrCreateSheetData())) {
                    if (formula.CalculateCell != true) {
                        formula.CalculateCell = true;
                        changed = true;
                    }
                }

                // Only the edited sheet is prepared at save; the others must carry this themselves.
                if (changed && worksheetPart != mutatedPart) {
                    owner.SaveWorksheetMetadata();
                }
            }

            _excelDocument.CleanupCalculationArtifacts(
                save: false,
                policy: ExcelCalculationCleanupPolicy.RequestFullCalculationOnOpen);
        }

        private void ShiftMergeCellsRows(int firstAffectedRow, int delta, int? lastDeletedRow = null) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode merges = WorksheetMetadataRoot.Child(spreadsheet, "mergeCells");
            if (merges.IsNone || delta == 0) return;

            InvalidateMergeReferenceIndex();
            bool changed = false;
            uint count = 0U;
            OfficeXmlNode merge = merges.Child(spreadsheet, "mergeCell");
            while (merge.Exists) {
                OfficeXmlNode next = merge.NextSiblingNamed(spreadsheet, "mergeCell");
                string? reference = merge.Attribute("ref");
                if (reference != null && TryParseReference(reference, out var bounds)
                    && TryRemapShiftedReferenceRows(bounds, firstAffectedRow, delta, lastDeletedRow, out var remappedBounds)) {
                    if (remappedBounds is { } replacement) {
                        string updated = ToReference(replacement.r1, replacement.c1, replacement.r2, replacement.c2);
                        if (!string.Equals(reference, updated, StringComparison.Ordinal)) {
                            merge.SetAttribute("ref", updated);
                            changed = true;
                        }
                        count++;
                    } else {
                        merge.Remove();
                        changed = true;
                    }
                } else {
                    count++;
                }
                merge = next;
            }

            if (!changed) return;
            if (count == 0U) merges.Remove();
            else merges.SetUInt32Attribute("count", count);
        }

        private void ResetStructuralMutationCaches() {
            _excelDocument.ResetStructuralMutationCaches(ExcelPartRef.WorksheetForMetadata(this));
        }

        internal void ResetStructuralMutationCachesLocal() {
            _hasWorksheetMutations = true;
            _lastAccessedRow = null;
            _lastAccessedRowIndex = 0;
            _lastAccessedCell = null;
            _lastAccessedCellRowIndex = 0;
            _lastAccessedCellColumnIndex = 0;
            ClearHeaderCache();
            ClearFindFirstCache();
        }
    }
}

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private static IEnumerable<(OfficeXmlNode Entry, ExcelPartRef Part)> ReadStructuralWorksheetBindings(ExcelPartRef workbook) {
            foreach (OfficeXmlNode entry in workbook.Root.Child(WorksheetMarkup, "sheets").Children(WorksheetMarkup, "sheet")) {
                ExcelPartRef part = workbook.GetPartById(entry.Attribute(OfficeXmlNamespaces.Relationships, "id"));
                if (part.Kind == ExcelPartKind.Worksheet) yield return (entry, part);
            }
        }

        private IEnumerable<ExcelSheet> ReadStructuralWorksheetOwners() {
            ExcelPartRef workbook = ExcelPartRef.Workbook(_excelDocument);
            ExcelPartRef mutatedPart = ExcelPartRef.WorksheetForMetadata(this);
            foreach ((OfficeXmlNode entry, ExcelPartRef part) in ReadStructuralWorksheetBindings(workbook)) {
                yield return part == mutatedPart ? this : new ExcelSheet(_excelDocument, workbook, entry, registerSheetWrapper: false);
            }
        }

        private void MaterializeWorkbookSharedFormulasForStructuralEdit(bool movesCells = true) {
            if (movesCells) _excelDocument.NoteMovedXlsbCells(this);
            foreach (ExcelSheet sheet in ReadStructuralWorksheetOwners()) sheet.MaterializeSharedFormulasForStructuralEdit();
        }

        private void ValidateWorkbookSharedFormulasForStructuralEdit() {
            foreach (ExcelSheet sheet in ReadStructuralWorksheetOwners()) sheet.ResolveSharedFormulaTextsForStructuralValidation();
        }
    }
}
