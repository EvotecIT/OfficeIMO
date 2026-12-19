using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Xml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Validates and describes an insertion without changing the workbook.
        /// </summary>
        public ExcelRowMutationPlan PlanInsertRows(
            int firstRow,
            int count = 1,
            ExcelMutationPlanOptions? options = null) {
            ValidateStructuralRowArguments(firstRow, count);
            ExcelMutationPlanOptions effective = (options ?? new ExcelMutationPlanOptions()).CloneAndValidate();
            return Locking.ExecuteRead(_excelDocument.EnsureLock(), () => {
                EnsureMutationPlanCanInspectWithoutMaterializing();
                EnsureMutationPlanPartsFitWithinBudget(effective);
                ExcelRowMutationPlan plan = BuildRowMutationPlan(
                    ExcelRowMutationKind.Insert,
                    firstRow,
                    count,
                    effective);
                PreflightPendingDirectCellsForRowInsertion(firstRow, count);
                PreflightRowInsertion(firstRow, count);
                return plan;
            });
        }

        /// <summary>
        /// Validates and describes a deletion without changing the workbook.
        /// </summary>
        public ExcelRowMutationPlan PlanDeleteRows(
            int firstRow,
            int count = 1,
            ExcelMutationPlanOptions? options = null) {
            ValidateStructuralRowArguments(firstRow, count);
            ExcelMutationPlanOptions effective = (options ?? new ExcelMutationPlanOptions()).CloneAndValidate();
            return Locking.ExecuteRead(_excelDocument.EnsureLock(), () => {
                EnsureMutationPlanCanInspectWithoutMaterializing();
                EnsureMutationPlanPartsFitWithinBudget(effective);
                ExcelRowMutationPlan plan = BuildRowMutationPlan(
                    ExcelRowMutationKind.Delete,
                    firstRow,
                    count,
                    effective);
                PreflightRowDeletion(firstRow, count);
                return plan;
            });
        }

        private ExcelRowMutationPlan BuildRowMutationPlan(
            ExcelRowMutationKind kind,
            int firstRow,
            int count,
            ExcelMutationPlanOptions effective) {
            var budget = new MutationPlanScanBudget(
                effective.MaxScannedElements,
                effective.MaxScannedCharacters);
            var impacts = new List<ExcelMutationImpact>();
            int lastRow = firstRow + count - 1;
            int cells = 0;
            int rows = 0;
            int formulas = 0;
            int definedNames = 0;
            int validation = 0;
            int conditionalFormatting = 0;
            int mergedCells = 0;
            int hyperlinks = 0;
            int dataConsolidation = 0;
            int namedSheetViews = 0;
            int protectedRanges = 0;
            int worksheetRangeMetadata = 0;
            int queryTableSorts = 0;
            int webPublishItems = 0;
            int tables = 0;
            int sparklines = 0;
            int drawings = 0;
            int pivots = 0;
            int comments = 0;
            int connectionParameters = 0;
            var targetCellCoordinates = new HashSet<long>();
            var externalValidationImpacts = new HashSet<OfficeXmlNode>();
            var externalConditionalFormattingImpacts = new HashSet<OfficeXmlNode>();
            var externalSparklineImpacts = new HashSet<OfficeXmlNode>();
            var pendingCellsByOwner = new Dictionary<ExcelPartRef, Dictionary<long, object?>>();
            var pendingDirectCells = new List<(ExcelSheet Owner, int Row, int Column, object? Value)>();
            var inspectedDrawingRoots = new HashSet<ExcelPartRef>();
            var drawingOwners = new List<(ExcelPartRef Part, bool RewriteUnqualifiedReferences)>();
            ExcelPartRef workbook = ExcelPartRef.Workbook(_excelDocument);
            ExcelPartRef mutatedPart = ExcelPartRef.WorksheetForMetadata(this);
            int mutatedSheetIndex = -1;
            int sheetIndex = 0;

            foreach (ExcelSheet pendingOwner in _excelDocument.PendingDirectCellValueSheets) {
                if (pendingOwner._pendingCellValueDirectSaveBuffer == null) {
                    continue;
                }

                var ownerCells = new Dictionary<long, object?>();
                pendingCellsByOwner[ExcelPartRef.WorksheetForMetadata(pendingOwner)] = ownerCells;
                foreach ((int Row, int Column, object? Value) pending in
                    pendingOwner._pendingCellValueDirectSaveBuffer.EnumerateWrittenCells()) {
                    budget.Consume();
                    long coordinate = ((long)pending.Row << 32) | (uint)pending.Column;
                    ownerCells[coordinate] = pending.Value;
                    pendingDirectCells.Add((pendingOwner, pending.Row, pending.Column, pending.Value));
                }
            }

            foreach (OfficeXmlNode sheetElement in workbook.Root.Child(WorksheetMarkup, "sheets").Children(WorksheetMarkup, "sheet")) {
                budget.Consume();
                if (mutatedSheetIndex < 0
                    && string.Equals(sheetElement.Attribute("name"), Name, StringComparison.OrdinalIgnoreCase)) {
                    mutatedSheetIndex = sheetIndex;
                }
                sheetIndex++;
                ExcelPartRef worksheetPart = workbook.GetPartById(sheetElement.Attribute(OfficeXmlNamespaces.Relationships, "id"));
                if (worksheetPart.Kind != ExcelPartKind.Worksheet) continue;

                bool rewriteUnqualified = worksheetPart == mutatedPart || string.Equals(sheetElement.Attribute("name"), Name, StringComparison.OrdinalIgnoreCase);
                ExcelSheet inspectedSheet = worksheetPart == mutatedPart
                    ? this : new ExcelSheet(_excelDocument, workbook, sheetElement, registerSheetWrapper: false);
                List<object> worksheetElements = LoadWorksheetElementsWithinBudget(inspectedSheet, worksheetPart, budget);
                IReadOnlyDictionary<ExcelFormulaCell, (int Row, int Column)> effectiveCoordinates =
                    inspectedSheet.BuildEffectiveCellCoordinates(
                        worksheetElements.OfType<ExcelGridRow>(),
                        worksheetElements.OfType<ExcelGridCell>());
                IReadOnlyDictionary<uint, SharedFormulaDefinition> sharedFormulaDefinitions =
                    inspectedSheet.BuildSharedFormulaDefinitions(
                        effectiveCoordinates,
                        worksheetElements.OfType<ExcelGridCell>().Select(inspectedSheet.WrapFormulaCell));
                bool isPendingOwner = pendingCellsByOwner.TryGetValue(worksheetPart, out Dictionary<long, object?>? pendingOwnerCells);
                if (rewriteUnqualified) {
                    rows += CountAffectedRowRecords(worksheetElements, firstRow);
                }
                foreach (object element in worksheetElements) {
                    if (element is ExcelGridCell cell) {
                        if (!effectiveCoordinates.TryGetValue(inspectedSheet.WrapFormulaCell(cell), out var effectiveCoordinate)) {
                            continue;
                        }

                        long coordinate = ((long)effectiveCoordinate.Row << 32) | (uint)effectiveCoordinate.Column;
                        object? pendingValue = null;
                        bool pendingValueIsAuthoritative = isPendingOwner
                            && pendingOwnerCells!.TryGetValue(coordinate, out pendingValue);
                        if (rewriteUnqualified
                            && targetCellCoordinates.Add(coordinate)
                            && effectiveCoordinate.Row >= firstRow) {
                            cells++;
                        }

                        if ((!pendingValueIsAuthoritative || pendingValue is not DirectFormulaCellValue)
                            && cell.CellFormula is ExcelGridFormula cellFormula) {
                            bool formulaImpactRecorded =
                                rewriteUnqualified
                                && kind == ExcelRowMutationKind.Delete
                                && effectiveCoordinate.Row >= firstRow
                                && effectiveCoordinate.Row <= lastRow;
                            formulaImpactRecorded |= FormulaChangesForPlan(
                                inspectedSheet.ResolveCellFormulaText(
                                    inspectedSheet.WrapFormulaCell(cell),
                                    sharedFormulaDefinitions,
                                    effectiveCoordinates),
                                kind,
                                firstRow,
                                lastRow,
                                count,
                                rewriteUnqualified);
                            if (rewriteUnqualified
                                && cellFormula.FormulaType != ExcelFormulaKind.Shared
                                && ReferenceListChangesForPlan(
                                    cellFormula.Reference,
                                    kind,
                                    firstRow,
                                    lastRow,
                                    count)) {
                                formulaImpactRecorded = true;
                            }
                            if (rewriteUnqualified
                                && cellFormula.FormulaType == ExcelFormulaKind.DataTable
                                && (ReferenceListChangesForPlan(
                                        cellFormula.Markup.Attribute("r1"),
                                        kind,
                                        firstRow,
                                        lastRow,
                                        count)
                                    || ReferenceListChangesForPlan(
                                        cellFormula.Markup.Attribute("r2"),
                                        kind,
                                        firstRow,
                                        lastRow,
                                        count))) {
                                formulaImpactRecorded = true;
                            }
                            if (cellFormula.FormulaType == ExcelFormulaKind.Shared) {
                                formulaImpactRecorded = true;
                            }
                            if (!formulaImpactRecorded
                                && cellFormula.CalculateCell != true) {
                                formulaImpactRecorded = true;
                            }
                            if (formulaImpactRecorded) {
                                formulas++;
                            }
                        }
                    } else if (element is OfficeXmlNode formula
                        && IsStructuralFormulaElement(formula)
                        && (!rewriteUnqualified || !UsesAnchoredTargetFormulaSemantics(formula))
                        && FormulaChangesForPlan(
                            formula.InnerText,
                            kind,
                            firstRow,
                            lastRow,
                            count,
                            rewriteUnqualified)) {
                        formulas++;
                        if (!rewriteUnqualified
                            || formula.Parent.Is(SparklineNamespace, "sparklineGroup")) {
                            ClassifyExternalFormulaPlanImpact(
                                formula,
                                externalValidationImpacts,
                                externalConditionalFormattingImpacts,
                                externalSparklineImpacts);
                        }
                    }
                    if (element is not OfficeXmlNode metadata) continue;
                    if (metadata.Is(WorksheetMarkup, "hyperlink")) {
                        bool anchorChanges = rewriteUnqualified
                            && ReferenceListChangesForPlan(
                                metadata.Attribute("ref"),
                                kind,
                                firstRow,
                                lastRow,
                                count);
                        bool internalLocationChanges = string.IsNullOrWhiteSpace(metadata.Attribute(OfficeXmlNamespaces.Relationships, "id"))
                            && FormulaChangesForPlan(
                                metadata.Attribute("location"),
                                kind,
                                firstRow,
                                lastRow,
                                count,
                                rewriteUnqualified);
                        if (anchorChanges || internalLocationChanges) {
                            hyperlinks++;
                        }
                        if (internalLocationChanges) {
                            formulas++;
                        }
                    }
                    if (!rewriteUnqualified
                        && metadata.Is(WorksheetMarkup, "cfvo") && metadata.Attribute("type") == "formula"
                        && FormulaChangesForPlan(
                            metadata.Attribute("val"),
                            kind,
                            firstRow,
                            lastRow,
                            count,
                            rewriteUnqualifiedReferences: false)) {
                        formulas++;
                        ClassifyExternalFormulaPlanImpact(
                            metadata,
                            externalValidationImpacts,
                            externalConditionalFormattingImpacts,
                            externalSparklineImpacts);
                    }
                    if (!rewriteUnqualified) {
                        continue;
                    }
                    bool isValidation = IsStructuralWorksheetMetadata(metadata, "dataValidation");
                    if (isValidation || IsStructuralWorksheetMetadata(metadata, "conditionalFormatting")) {
                        bool isExtended = metadata.NamespaceUri == Spreadsheet2010Namespace;
                        string? references = ReadActiveMetadataReferences(metadata, isValidation, isExtended);
                        if (references == null) continue;
                        int metadataFormulaImpacts = CountAnchoredMetadataFormulaPlanImpacts(
                            metadata, references, isValidation, isExtended, kind, firstRow, lastRow, count);
                        formulas += metadataFormulaImpacts;
                        if (ReferenceListChangesForPlan(references, kind, firstRow, lastRow, count) || metadataFormulaImpacts > 0) {
                            if (isValidation) validation++;
                            else conditionalFormatting++;
                        }
                    } else if (metadata.Is(WorksheetMarkup, "mergeCell")
                        && metadata.Attribute("ref") is string mergeReference
                        && TryParseReference(mergeReference, out var mergeBounds)
                        && TryRemapShiftedReferenceRows(
                            mergeBounds,
                            firstRow,
                            kind == ExcelRowMutationKind.Insert ? count : -count,
                            kind == ExcelRowMutationKind.Delete ? lastRow : (int?)null,
                            out _)) {
                        mergedCells++;
                    } else if (metadata.Is(SparklineNamespace, "sparkline")
                        && SparklineChangesForPlan(
                            metadata,
                            kind,
                            firstRow,
                            lastRow,
                            count)) {
                        sparklines++;
                    } else if (metadata.Is(WorksheetMarkup, "protectedRange")
                        && ReferenceListChangesForPlan(
                            metadata.Attribute("sqref"),
                            kind,
                            firstRow,
                            lastRow,
                            count)) {
                        protectedRanges++;
                    }
                }

                OfficeXmlNode worksheet = inspectedSheet.WorksheetMetadataRoot;
                dataConsolidation += DataConsolidationCollections(worksheet).SelectMany(LocalDataConsolidationSources)
                    .Count(source => ReferenceListChangesForPlan(source.Attribute("ref"), kind, firstRow, lastRow, count));

                if (rewriteUnqualified) {
                    worksheetRangeMetadata += CountWorksheetRangeMetadataPlanImpacts(
                        worksheet,
                        worksheetElements,
                        kind,
                        firstRow,
                        lastRow,
                        count);
                }

                if (worksheetPart.Drawings.Exists) {
                    drawingOwners.Add((worksheetPart.Drawings, rewriteUnqualified));
                }

                foreach (ExcelPartRef tablePart in worksheetPart.PartsOfKind(ExcelPartKind.Table)) {
                    int tableFormulaImpacts = CountTableFormulaPlanImpacts(
                        tablePart,
                        rewriteUnqualified,
                        kind,
                        firstRow,
                        lastRow,
                        count,
                        budget);
                    formulas += tableFormulaImpacts;
                    if ((rewriteUnqualified
                            && TableMetadataChangesForPlan(
                                tablePart.Root,
                                kind,
                                firstRow,
                                lastRow,
                                count))
                        || tableFormulaImpacts > 0) {
                        tables++;
                    }
                }
            }

            foreach ((ExcelSheet Owner, int Row, int Column, object? Value) pending in pendingDirectCells) {
                bool ownerIsTarget = ExcelPartRef.WorksheetForMetadata(pending.Owner) == mutatedPart;
                long coordinate = ((long)pending.Row << 32) | (uint)pending.Column;
                if (ownerIsTarget
                    && targetCellCoordinates.Add(coordinate)
                    && pending.Row >= firstRow) {
                    cells++;
                }
                if (pending.Value is DirectFormulaCellValue) {
                    formulas++;
                }
            }

            foreach ((ExcelPartRef Part, bool RewriteUnqualifiedReferences) drawingOwner in
                drawingOwners.OrderByDescending(owner => owner.RewriteUnqualifiedReferences)) {
                CountDrawingPlanImpacts(
                    drawingOwner.Part,
                    drawingOwner.RewriteUnqualifiedReferences,
                    kind,
                    firstRow,
                    lastRow,
                    count,
                    budget,
                    inspectedDrawingRoots,
                    ref drawings,
                    ref formulas);
            }

            foreach (ExcelPartRef chartsheetPart in ExcelPartRef.ChartsheetParts(_excelDocument)) {
                budget.Consume();
                CountDrawingPlanImpacts(
                    chartsheetPart.Drawings,
                    rewriteUnqualifiedReferences: false,
                    kind,
                    firstRow,
                    lastRow,
                    count,
                    budget,
                    inspectedDrawingRoots,
                    ref drawings,
                    ref formulas);
            }

            foreach (ExcelPartRef pivotPart in mutatedPart.PartsOfKind(ExcelPartKind.Pivot)) {
                budget.Consume();
                PivotXml.PivotTableDefinition? definition = pivotPart.ReadPivotXml<PivotXml.PivotTableDefinition>();
                if (definition == null) {
                    continue;
                }
                budget.Consume();
                foreach (PivotXml.Element _ in definition.Descendants()) {
                    budget.Consume();
                }
                if (ReferenceListChangesForPlan(
                        definition.Location?.Reference,
                        kind,
                        firstRow,
                        lastRow,
                        count)) {
                    pivots++;
                }
            }
            foreach (ExcelPartRef cachePart in GetWorkbookPivotCacheDefinitionParts()) {
                budget.Consume();
                var rangeSets = new List<PivotXml.RangeSet>();
                foreach (PivotXml.Element _ in cachePart.ReadPivotXml<PivotXml.PivotCacheDefinition>()?.Descendants()
                    ?? Enumerable.Empty<PivotXml.Element>()) {
                    budget.Consume();
                    if (_ is PivotXml.RangeSet rangeSet) {
                        rangeSets.Add(rangeSet);
                    }
                }
                if (PivotSourceChangesForPlan(
                        cachePart,
                        rangeSets,
                        firstRow,
                        lastRow,
                        count,
                        kind,
                        budget)) {
                    pivots++;
                }
            }

            HashSet<uint> queryConnectionIds = GetWorksheetQueryConnectionIds(ExcelPartRef.WorksheetForMetadata(this), budget);
            foreach (ExcelPartRef queryPart in ExcelPackageQueryTableParts.Enumerate(ExcelPartRef.WorksheetForMetadata(this))) {
                budget.Consume();
                OfficeXmlNode root = queryPart.Root;
                foreach (OfficeXmlNode _ in ExcelPackageQueryTableParts.Descendants(root)) budget.Consume();
                queryTableSorts += CountQueryTableSortPlanImpacts(root, kind, firstRow, lastRow, count);
            }
            foreach (WorkbookConnectionRoot connectionRoot in LoadWorkbookConnectionRoots(budget)) {
                budget.Consume();
                foreach (OfficeXmlNode connection in connectionRoot.Connections) {
                    budget.Consume();
                    foreach (OfficeXmlNode element in ExcelPackageQueryTableParts.Descendants(connection)) {
                        budget.Consume();
                        if (element.Is(ConnectionMarkup, "parameter")
                            && element.Parent.Is(ConnectionMarkup, "parameters") && element.Parent.Parent == connection
                            && ExcelReference.TryParse(element.Attribute("cell"), out ExcelReference? reference)
                            && ConnectionParameterTargetsCurrentSheet(connection, reference!, queryConnectionIds)
                            && TryRemapConnectionParameterRows(reference!, firstRow,
                                kind == ExcelRowMutationKind.Insert ? count : -count,
                                kind == ExcelRowMutationKind.Delete ? lastRow : null, out _)) {
                            connectionParameters++;
                        }
                    }
                }
            }

            comments += CountCommentPlanImpacts(
                kind,
                firstRow,
                lastRow,
                count,
                budget);

            namedSheetViews += CountNamedSheetViewPlanImpacts(
                kind,
                firstRow,
                lastRow,
                count,
                budget);

            foreach (OfficeXmlNode element in ReadSelectedStructuralMarkup(workbook.Root)) {
                budget.Consume();
                if (element.Is(WorksheetMarkup, "definedName")
                    && FormulaChangesForPlan(
                    element.InnerText,
                    kind,
                    firstRow,
                    lastRow,
                    count,
                    rewriteUnqualifiedReferences:
                        mutatedSheetIndex >= 0
                        && element.UInt32Attribute("localSheetId") == (uint)mutatedSheetIndex)) {
                    definedNames++;
                }
                if (element.Is(WorksheetMarkup, "webPublishItem")
                    && element.Attribute("sourceType") == "range"
                    && string.Equals(element.Attribute("sourceObject"), Name, StringComparison.OrdinalIgnoreCase)
                    && ReferenceListChangesForPlan(
                        element.Attribute("sourceRef"),
                        kind,
                        firstRow,
                        lastRow,
                        count)) {
                    webPublishItems++;
                }
            }
            validation += externalValidationImpacts.Count;
            conditionalFormatting += externalConditionalFormattingImpacts.Count;
            sparklines += externalSparklineImpacts.Count;
            if (cells > effective.MaxAffectedCells) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxAffectedCells", effective.MaxAffectedCells, message: $"Row mutation affects {cells} cells, exceeding MaxAffectedCells ({effective.MaxAffectedCells}).");
            }
            AddImpact(
                impacts,
                "worksheet-cells",
                cells,
                "Cells at or below the structural boundary can move or be removed.");
            AddImpact(
                impacts,
                "worksheet-rows",
                rows,
                "Worksheet row records at or below the structural boundary can move or be removed.");
            AddImpact(
                impacts,
                "formula-references",
                formulas,
                "Formula-bearing cells and metadata whose references will be rewritten.");
            AddImpact(
                impacts,
                "defined-names",
                definedNames,
                "Workbook or worksheet names whose formulas will be rewritten.");

            AddImpact(
                impacts,
                "tables",
                tables,
                "Worksheet tables are checked for range, filter, and calculated-column changes.");
            AddImpact(
                impacts,
                "validation",
                validation,
                "Data-validation ranges and formulas are checked and remapped.");
            AddImpact(
                impacts,
                "conditional-formatting",
                conditionalFormatting,
                "Conditional-format ranges and formulas are checked and remapped.");
            AddImpact(
                impacts,
                "merged-cells",
                mergedCells,
                "Merged ranges crossing or following the boundary are remapped.");
            AddImpact(
                impacts,
                "hyperlinks",
                hyperlinks,
                "Internal link destinations and cell anchors are checked and remapped.");
            AddImpact(
                impacts,
                "data-consolidation",
                dataConsolidation,
                "Workbook data-consolidation sources that target this worksheet are checked and remapped.");
            AddImpact(
                impacts,
                "named-sheet-views",
                namedSheetViews,
                "Named-sheet-view filter ranges are checked and remapped.");
            AddImpact(
                impacts,
                "protected-ranges",
                protectedRanges,
                "Editable protected-range metadata is checked and remapped.");
            AddImpact(
                impacts,
                "worksheet-range-metadata",
                worksheetRangeMetadata,
                "Worksheet filters, views, scenarios, watches, errors, and page ranges are checked and remapped.");
            AddImpact(
                impacts,
                "query-table-sorts",
                queryTableSorts,
                "Query-table sort ranges are checked and remapped.");
            AddImpact(
                impacts,
                "web-publish",
                webPublishItems,
                "Workbook web-publish source ranges are checked and remapped.");
            AddImpact(
                impacts,
                "drawings",
                drawings,
                "Drawing anchors, shapes, and embedded chart locations are checked and remapped.");
            AddImpact(
                impacts,
                "pivots",
                pivots,
                "Pivot output and source boundaries are validated before mutation.");
            AddImpact(
                impacts,
                "comments",
                comments,
                "Legacy and threaded comment anchors are checked and remapped.");
            AddImpact(
                impacts,
                "connection-parameters",
                connectionParameters,
                "Cell-backed query connection parameters are checked and remapped.");
            AddImpact(
                impacts,
                "sparklines",
                sparklines,
                "Sparkline locations and data references are checked and remapped.");

            return new ExcelRowMutationPlan(
                this,
                kind,
                Name,
                firstRow,
                count,
                budget.Scanned,
                impacts,
                effective);
        }

        private void EnsureMutationPlanCanInspectWithoutMaterializing() {
            if (_excelDocument.HasUnmaterializedDirectDataSetRows) {
                throw new InvalidOperationException(
                    "A non-mutating structural plan cannot inspect pending deferred or preserved fast-save worksheet rows. " +
                    "Materialize or save those writes before requesting the plan.");
            }
            // Planning inspects worksheet roots across the workbook. Capture the safe
            // package baseline before those roots are loaded through raw part access.
            foreach (ExcelSheet sheet in EnumerateDynamicSpillMutationSheets())
                sheet.CaptureOriginalDynamicSpillFingerprintIfSafe();
            // The edited sheet is read whatever the plan's budget; other sheets load only when their scan reaches them.
            LoadWorksheetRoot();
        }

        private bool FormulaChangesForPlan(
            string? formula,
            ExcelRowMutationKind kind,
            int firstRow,
            int lastRow,
            int count,
            bool rewriteUnqualifiedReferences) {
            if (string.IsNullOrWhiteSpace(formula)) {
                return false;
            }

            string rewritten = kind == ExcelRowMutationKind.Insert
                ? RewriteShiftedFormulaReferences(
                    formula!,
                    firstRow,
                    count,
                    Name,
                    rewriteUnqualifiedReferences)
                : RewriteDeletedFormulaReferences(
                    formula!,
                    firstRow,
                    lastRow,
                    -count,
                    Name,
                    rewriteUnqualifiedReferences);
            return !string.Equals(formula, rewritten, StringComparison.Ordinal);
        }

        private static bool ReferenceListChangesForPlan(
            string? reference,
            ExcelRowMutationKind kind,
            int firstRow,
            int lastRow,
            int count) {
            return !string.IsNullOrWhiteSpace(reference)
                && TryRemapShiftedReferenceListRows(
                    reference!,
                    firstRow,
                    kind == ExcelRowMutationKind.Insert ? count : -count,
                    kind == ExcelRowMutationKind.Delete ? lastRow : null,
                    out _);
        }

        private void PreflightPendingDirectCellsForRowInsertion(int firstRow, int count) {
            foreach (ExcelSheet pendingOwner in _excelDocument.PendingDirectCellValueSheets) {
                if (pendingOwner._pendingCellValueDirectSaveBuffer == null) {
                    continue;
                }

                bool ownerIsTarget = ExcelPartRef.WorksheetForMetadata(pendingOwner) == ExcelPartRef.WorksheetForMetadata(this);
                foreach ((int Row, int Column, object? Value) pending in
                    pendingOwner._pendingCellValueDirectSaveBuffer.EnumerateWrittenCells()) {
                    if (ownerIsTarget
                        && pending.Row >= firstRow
                        && (long)pending.Row + count > ExcelA1.MaxRows) {
                        throw new InvalidOperationException(
                            "Inserting rows would move a pending worksheet cell beyond Excel's row limit.");
                    }
                    if (pending.Value is DirectFormulaCellValue formula) {
                        ThrowIfFormulaReferenceOverflows(
                            formula.Formula,
                            firstRow,
                            count,
                            rewriteUnqualifiedReferences: ownerIsTarget);
                    }
                }
            }
        }

        private bool PivotSourceChangesForPlan(
            ExcelPartRef cachePart,
            IReadOnlyList<PivotXml.RangeSet> rangeSets,
            int firstRow,
            int lastRow,
            int count,
            ExcelRowMutationKind kind,
            MutationPlanScanBudget budget) {
            PivotXml.WorksheetSource? source = cachePart.ReadPivotXml<PivotXml.PivotCacheDefinition>()?.CacheSource?.WorksheetSource;
            if (source != null
                && string.IsNullOrWhiteSpace(source.Id)
                && string.Equals(source.Sheet, Name, StringComparison.OrdinalIgnoreCase)
                && source.Reference is string sourceReference
                && FormulaChangesForPlan(
                    sourceReference,
                    kind,
                    firstRow,
                    lastRow,
                    count,
                    rewriteUnqualifiedReferences: true)) {
                return true;
            }

            if (string.IsNullOrWhiteSpace(source?.Id)
                && source?.Name is string sourceName) {
                foreach (ExcelPartRef _ in ExcelPartRef.WorksheetForMetadata(this).PartsOfKind(ExcelPartKind.Table)) {
                    budget.Consume();
                }
                foreach (OfficeXmlNode _ in ExcelPartRef.Workbook(_excelDocument).Root
                    .Child(WorksheetMarkup, "definedNames").Children(WorksheetMarkup, "definedName")) {
                    budget.Consume();
                }
                if (IsNamedPivotSourceAffected(sourceName, firstRow)) {
                    return true;
                }
            }

            return rangeSets.Any(rangeSet =>
                    string.IsNullOrWhiteSpace(rangeSet.Id)
                    && string.Equals(rangeSet.Sheet, Name, StringComparison.OrdinalIgnoreCase)
                    && FormulaChangesForPlan(
                        rangeSet.Reference,
                        kind,
                        firstRow,
                        lastRow,
                        count,
                        rewriteUnqualifiedReferences: true));
        }

        private void CountDrawingPlanImpacts(ExcelPartRef drawing, bool rewriteUnqualifiedReferences, ExcelRowMutationKind kind,
            int firstRow, int lastRow, int count, MutationPlanScanBudget budget, ISet<ExcelPartRef> inspectedRoots,
            ref int drawings, ref int formulas) {
            if (drawing.IsNone) return;
            OfficeXmlNode root = drawing.Root;
            if (root.Exists && inspectedRoots.Add(drawing)) {
                budget.Consume();
                var changed = new HashSet<OfficeXmlNode>();
                foreach (OfficeXmlNode element in InspectMutationPlanElements(ReadSelectedStructuralMarkup(root), budget)) {
                    if (rewriteUnqualifiedReferences && IsStructuralDrawingAnchor(element)
                        && DrawingAnchorChangesForPlan(element, kind, firstRow, lastRow, count)) {
                        changed.Add(element);
                    }
                    if (element.Is(OfficeXmlNamespaces.SpreadsheetDrawing, "sp")
                        && FormulaChangesForPlan(element.Attribute("textlink"), kind, firstRow, lastRow, count, rewriteUnqualifiedReferences)) {
                        OfficeXmlNode anchor = element.Parent;
                        while (anchor.Exists && !IsStructuralDrawingAnchor(anchor)) anchor = anchor.Parent;
                        changed.Add(anchor.Exists ? anchor : element);
                        formulas++;
                    }
                }
                drawings += changed.Count;
            }

            foreach ((_, ExcelPartRef chart) in drawing.Parts) {
                if (chart.Kind is not (ExcelPartKind.Chart or ExcelPartKind.ExtendedChart) || !inspectedRoots.Add(chart) || chart.Root.IsNone) continue;
                budget.Consume();
                var cacheOwners = new HashSet<OfficeXmlNode>();
                foreach (OfficeXmlNode element in InspectMutationPlanElements(ReadSelectedStructuralMarkup(chart.Root), budget)) {
                    if (ChartChildInvalidatesFormulaCache(element)) cacheOwners.Add(element.Parent);
                }
                bool changed = false;
                foreach (OfficeXmlNode formula in ExcelDocument.ReadSchemaFormulaLeaves(chart.Root)) {
                    if (FormulaChangesForPlan(formula.InnerText, kind, firstRow, lastRow, count, rewriteUnqualifiedReferences)) {
                        formulas++;
                        changed = true;
                    }
                    if (cacheOwners.Contains(formula.Parent)) changed = true;
                }
                if (changed) drawings++;
            }
        }

        private static bool IsStructuralDrawingAnchor(OfficeXmlNode node) =>
            node.Is(OfficeXmlNamespaces.SpreadsheetDrawing, "oneCellAnchor")
            || node.Is(OfficeXmlNamespaces.SpreadsheetDrawing, "twoCellAnchor");

        private static bool DrawingAnchorChangesForPlan(OfficeXmlNode anchor, ExcelRowMutationKind kind, int firstRow, int lastRow, int count) {
            const int drawingNamespace = OfficeXmlNamespaces.SpreadsheetDrawing;
            int rowDelta = kind == ExcelRowMutationKind.Insert ? count : -count;
            int? lastDeletedRow = kind == ExcelRowMutationKind.Delete ? lastRow : null;
            string? placement = anchor.Attribute("editAs");
            if (anchor.Is(drawingNamespace, "oneCellAnchor") || placement == "oneCell") {
                return DrawingMarkerChangesForPlan(anchor.Child(drawingNamespace, "from"), firstRow, rowDelta, lastDeletedRow);
            }
            return placement != "absolute" && TwoCellDrawingAnchorChangesForPlan(anchor, firstRow, rowDelta, lastDeletedRow);
        }

        private static bool DrawingMarkerChangesForPlan(
            OfficeXmlNode marker,
            int firstAffectedRow,
            int rowDelta,
            int? lastDeletedRow) {
            if (marker.Child(OfficeXmlNamespaces.SpreadsheetDrawing, "row").InnerText is not string rowText
                || !int.TryParse(
                    rowText,
                    System.Globalization.NumberStyles.Integer,
                    System.Globalization.CultureInfo.InvariantCulture,
                    out int zeroBasedRow)) {
                return false;
            }

            int oneBasedRow = zeroBasedRow + 1;
            if (!TryRemapShiftedReferenceRows(
                    (oneBasedRow, 1, oneBasedRow, 1),
                    firstAffectedRow,
                    rowDelta,
                    lastDeletedRow,
                    out var remapped)) {
                return false;
            }
            if (remapped == null) {
                return !lastDeletedRow.HasValue
                    || firstAffectedRow - 1 != zeroBasedRow;
            }
            return remapped.Value.r1 - 1 != zeroBasedRow;
        }

        private bool SparklineChangesForPlan(
            OfficeXmlNode sparkline,
            ExcelRowMutationKind kind,
            int firstRow,
            int lastRow,
            int count) =>
            ReferenceListChangesForPlan(
                sparkline.Child(ExcelFormulaNamespace, "sqref").InnerText,
                kind,
                firstRow,
                lastRow,
                count)
            || FormulaChangesForPlan(
                sparkline.Child(ExcelFormulaNamespace, "f").InnerText,
                kind,
                firstRow,
                lastRow,
                count,
                rewriteUnqualifiedReferences: true);

        private static bool TwoCellDrawingAnchorChangesForPlan(
            OfficeXmlNode anchor,
            int firstAffectedRow,
            int rowDelta,
            int? lastDeletedRow) {
            if (rowDelta == 0
                || anchor.Child(OfficeXmlNamespaces.SpreadsheetDrawing, "from").Child(OfficeXmlNamespaces.SpreadsheetDrawing, "row").InnerText is not string fromRowText
                || anchor.Child(OfficeXmlNamespaces.SpreadsheetDrawing, "to").Child(OfficeXmlNamespaces.SpreadsheetDrawing, "row").InnerText is not string toRowText
                || !int.TryParse(
                    fromRowText,
                    System.Globalization.NumberStyles.Integer,
                    System.Globalization.CultureInfo.InvariantCulture,
                    out int fromZeroBasedRow)
                || !int.TryParse(
                    toRowText,
                    System.Globalization.NumberStyles.Integer,
                    System.Globalization.CultureInfo.InvariantCulture,
                    out int toZeroBasedRow)) {
                return false;
            }

            int firstSpannedRow = fromZeroBasedRow + 1;
            bool toMarkerInsideRow = long.TryParse(
                    anchor.Child(OfficeXmlNamespaces.SpreadsheetDrawing, "to").Child(OfficeXmlNamespaces.SpreadsheetDrawing, "rowOff").InnerText,
                    System.Globalization.NumberStyles.Integer,
                    System.Globalization.CultureInfo.InvariantCulture,
                    out long toRowOffset)
                && toRowOffset != 0L;
            int lastSpannedRow = toZeroBasedRow + (toMarkerInsideRow ? 1 : 0);
            if (lastSpannedRow < firstSpannedRow
                || !TryRemapShiftedReferenceRows(
                    (firstSpannedRow, 1, lastSpannedRow, 1),
                    firstAffectedRow,
                    rowDelta,
                    lastDeletedRow,
                    out var remapped)) {
                return false;
            }
            if (remapped == null) {
                return !lastDeletedRow.HasValue
                    || firstAffectedRow - 1 != fromZeroBasedRow
                    || firstAffectedRow - 1 != toZeroBasedRow;
            }

            int remappedFromZeroBasedRow = remapped.Value.r1 - 1;
            int remappedToZeroBasedRow = remapped.Value.r2 - (toMarkerInsideRow ? 1 : 0);
            return remappedFromZeroBasedRow != fromZeroBasedRow
                || remappedToZeroBasedRow != toZeroBasedRow;
        }

        private static bool IsStructuralFormulaElement(OfficeXmlNode element) =>
            (element.NamespaceId == WorksheetMarkup && element.LocalName is ("f" or "formula" or "formula1" or "formula2"))
            || element.Is(ExcelFormulaNamespace, "f");

        private static List<object> LoadWorksheetElementsWithinBudget(
            ExcelSheet sheet, ExcelPartRef worksheetPart, MutationPlanScanBudget budget) {
            if (!ExcelSheet.TryGetLoadedGrid(worksheetPart, out _)) {
                using (Stream stream = worksheetPart.OpenRead())
                using (XmlReader reader = XmlReader.Create(stream, new XmlReaderSettings {
                    DtdProcessing = DtdProcessing.Prohibit,
                    XmlResolver = null,
                    MaxCharactersInDocument = budget.MaxCharacters
                })) {
                    int elements = 0;
                    while (reader.Read()) {
                        if (reader.NodeType == XmlNodeType.Element && reader.Depth > 0) budget.CheckAdditionalElements(++elements);
                    }
                }
            }
            return CollectWorksheetElements(sheet, budget);
        }

        private static List<object> CollectWorksheetElements(ExcelSheet sheet, MutationPlanScanBudget budget) {
            var elements = new List<object>();
            OfficeXmlNode worksheet = sheet.WorksheetMetadataRoot;
            foreach (OfficeXmlNode element in ReadSelectedStructuralMarkup(worksheet, skipSheetData: true)) {
                budget.Consume();
                elements.Add(element);
            }
            foreach (OfficeXmlNode extensionList in SelectedWorksheetMetadataChildren(worksheet, "extLst")) {
                foreach (OfficeXmlNode extension in extensionList.Children(WorksheetMarkup, "ext")) {
                    string? uri = extension.Attribute("uri");
                    if (!string.Equals(uri, SparklineExtensionUri, StringComparison.OrdinalIgnoreCase)
                        && !string.Equals(uri, Office2010ConditionalFormattingExtensionUri, StringComparison.OrdinalIgnoreCase)
                        && !string.Equals(uri, Validation2010Extension, StringComparison.OrdinalIgnoreCase)
                        && !string.Equals(uri, IgnoredErrors2010Extension, StringComparison.OrdinalIgnoreCase)) continue;
                    foreach (OfficeXmlNode element in InspectMutationPlanElements(ReadSelectedStructuralMarkup(extension), budget)) elements.Add(element);
                }
            }
            budget.Consume(); // sheetData
            foreach (ExcelGridRow row in sheet.GetOrCreateSheetData().Rows) {
                budget.Consume();
                for (int index = 0; index < row.CompactCount; index++) {
                    budget.Consume();
                    if (row.CompactCellAt(index).HasValue) budget.Consume();
                }
                foreach (ExcelGridCell cell in row.MarkupCells) {
                    budget.Consume();
                    OfficeXmlNode boundary = cell.Markup;
                    for (OfficeXmlNode child = boundary.FirstChild; child.Exists;) {
                        budget.Consume();
                        if (child.FirstChild is { Exists: true } first) {
                            child = first;
                            continue;
                        }
                        while (child != boundary && child.NextSibling.IsNone) child = child.Parent;
                        child = child == boundary ? default : child.NextSibling;
                    }
                }
                elements.Add(row);
                foreach (ExcelGridCell cell in row.Cells()) elements.Add(cell);
            }
            return elements;
        }

        private static int CountBounded<T>(
            IEnumerable<T> items,
            MutationPlanScanBudget budget) {
            int count = 0;
            foreach (T _ in items) {
                budget.Consume();
                count++;
            }
            return count;
        }

        private static void AddImpact(
            ICollection<ExcelMutationImpact> impacts,
            string category,
            int count,
            string description) {
            if (count > 0) {
                impacts.Add(new ExcelMutationImpact(category, count, description));
            }
        }

        private sealed class MutationPlanScanBudget {
            private readonly int _maximum;
            private long _remainingXmlBytes;

            internal MutationPlanScanBudget(int maximum, long maximumCharacters) {
                _maximum = maximum;
                MaxCharacters = maximumCharacters;
                _remainingXmlBytes = maximumCharacters;
            }

            internal int Scanned { get; private set; }

            internal long MaxCharacters { get; }

            internal void Consume() {
                CheckAdditionalElements(1);
                Scanned++;
            }

            internal void CheckAdditionalElements(int count) {
                if (count > _maximum - Scanned) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxScannedElements", _maximum, message: $"Excel mutation impact analysis exceeded its limit of {_maximum} inspected elements. " +
                        "Increase ExcelMutationPlanOptions.MaxScannedElements explicitly for this workbook.");
                }

            }

            internal int GetBudgetedReadSize(int requestedBytes) {
                ArgumentOutOfRangeException.ThrowIfNegative(requestedBytes);
                long probeLimit = _remainingXmlBytes == long.MaxValue
                    ? long.MaxValue
                    : _remainingXmlBytes + 1L;
                long probeSize = Math.Min(requestedBytes, probeLimit);
                return checked((int)probeSize);
            }

            internal void ConsumeXmlBytes(int count) {
                if (count > _remainingXmlBytes) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, nameof(ExcelMutationPlanOptions.MaxScannedCharacters), MaxCharacters, message:
                        $"Excel mutation impact analysis exceeded its limit of {MaxCharacters} decompressed XML bytes. " +
                        "Increase ExcelMutationPlanOptions.MaxScannedCharacters explicitly for this workbook.");
                }
                _remainingXmlBytes -= count;
            }
        }
    }
}
