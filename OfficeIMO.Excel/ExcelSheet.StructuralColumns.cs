using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Globalization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>Builds a bounded dry-run plan for inserting complete worksheet columns.</summary>
        public ExcelStructuralMutationPlan PlanInsertColumns(int firstColumn, int count = 1, ExcelMutationPlanOptions? options = null) =>
            PlanColumnMutation(firstColumn, count, deleting: false, options);

        /// <summary>Builds a bounded dry-run plan for deleting complete worksheet columns.</summary>
        public ExcelStructuralMutationPlan PlanDeleteColumns(int firstColumn, int count = 1, ExcelMutationPlanOptions? options = null) =>
            PlanColumnMutation(firstColumn, count, deleting: true, options);

        /// <summary>
        /// Inserts blank worksheet columns immediately before <paramref name="firstColumn"/> and shifts existing
        /// columns right. Formulas, defined names, tables, merges, comments, hyperlinks, validations, conditional
        /// formatting, drawings, page breaks and connection parameters are adjusted where supported. Use
        /// <see cref="InsertColumnsTransactional"/> for rollback and post-edit diagnostics.
        /// </summary>
        /// <exception cref="ArgumentOutOfRangeException">The requested columns fall outside the worksheet column limit.</exception>
        /// <exception cref="InvalidOperationException">
        /// Content or a dependent reference would exceed the column limit, or the insertion would split an array
        /// formula, data table or PivotTable output range, or the worksheet contains unsupported controls.
        /// </exception>
        public void InsertColumns(int firstColumn, int count = 1) =>
            ApplyColumnMutationWithoutTransaction(firstColumn, count, deleting: false);

        /// <summary>
        /// Deletes worksheet columns starting at <paramref name="firstColumn"/> and shifts following columns left.
        /// Formula references to cells fully removed by the operation become <c>#REF!</c>; partially overlapping
        /// ranges are reduced to the surviving cells. Use <see cref="DeleteColumnsTransactional"/> for rollback and
        /// post-edit diagnostics.
        /// </summary>
        /// <exception cref="ArgumentOutOfRangeException">The requested columns fall outside the worksheet column limit.</exception>
        /// <exception cref="InvalidOperationException">
        /// The deletion would remove every column of a table, or intersect an array formula, data table or PivotTable
        /// output range, or the worksheet contains unsupported controls.
        /// </exception>
        public void DeleteColumns(int firstColumn, int count = 1) =>
            ApplyColumnMutationWithoutTransaction(firstColumn, count, deleting: true);

        /// <summary>Plans and transactionally inserts columns with bounded rollback and post-edit diagnostics.</summary>
        public ExcelMutationResult InsertColumnsTransactional(
            int firstColumn,
            int count = 1,
            ExcelMutationPlanOptions? options = null,
            CancellationToken cancellationToken = default) =>
            ApplyColumnMutationDirectly(firstColumn, count, deleting: false, options, cancellationToken);

        /// <summary>Plans and transactionally deletes columns with bounded rollback and post-edit diagnostics.</summary>
        public ExcelMutationResult DeleteColumnsTransactional(
            int firstColumn,
            int count = 1,
            ExcelMutationPlanOptions? options = null,
            CancellationToken cancellationToken = default) =>
            ApplyColumnMutationDirectly(firstColumn, count, deleting: true, options, cancellationToken);

        /// <summary>
        /// Runs the same safety checks and reference remapping as the transactional route, like the plain row calls:
        /// no plan budget, snapshot or package validation.
        /// </summary>
        private void ApplyColumnMutationWithoutTransaction(int firstColumn, int count, bool deleting) {
            ValidateStructuralColumnArguments(firstColumn, count);
            WriteLockConditional(() => {
                MaterializeDeferredDataSetImportIfNeeded();
                int maximumCellColumn = 0, gridCells = 0;
                if (!deleting) {
                    foreach (var item in EnumerateCellCoordinates()) {
                        gridCells++;
                        if (item.Column > maximumCellColumn) maximumCellColumn = item.Column;
                    }
                }
                var unbounded = new MutationPlanScanBudget(int.MaxValue, long.MaxValue);
                PreflightColumnMutation(firstColumn, firstColumn + count - 1, count, deleting, unbounded, maximumCellColumn, gridCells);
                ApplyColumnMutation(firstColumn, count, deleting, CancellationToken.None);
                MarkRequiresSavePreparation();
            });
        }

        /// <summary>Plans inside the write lock, because a plan applied at once would otherwise be built and checked twice.</summary>
        private ExcelMutationResult ApplyColumnMutationDirectly(
            int firstColumn,
            int count,
            bool deleting,
            ExcelMutationPlanOptions? options,
            CancellationToken cancellationToken) {
            ValidateStructuralColumnArguments(firstColumn, count);
            ExcelMutationPlanOptions effective = (options ?? new ExcelMutationPlanOptions()).CloneAndValidate();
            Locking.ExecuteRead(_excelDocument.EnsureLock(), EnsureMutationPlanCanInspectWithoutMaterializing);
            return ApplyTransactionalMutation(token => {
                token.ThrowIfCancellationRequested();
                ExcelStructuralMutationPlan current = PlanColumnMutation(firstColumn, count, deleting, effective);
                ApplyColumnMutation(firstColumn, count, deleting, token);
                return current.AffectedCells;
            }, effective, cancellationToken);
        }

        private ExcelStructuralMutationPlan PlanColumnMutation(
            int firstColumn,
            int count,
            bool deleting,
            ExcelMutationPlanOptions? options) {
            ValidateStructuralColumnArguments(firstColumn, count);
            ExcelMutationPlanOptions effective = (options ?? new ExcelMutationPlanOptions()).CloneAndValidate();
            return Locking.ExecuteRead(_excelDocument.EnsureLock(), () => {
                EnsureMutationPlanCanInspectWithoutMaterializing();
                MutationPlanScanBudget budget = CreateMutationPlanScanBudget(effective);
                int last = firstColumn + count - 1;
                // One walk of the grid serves both checks; each still charges the budget for every cell it inspects.
                int maximumCellColumn = 0, cells = 0, gridCells = 0;
                foreach (var item in EnumerateCellCoordinates()) {
                    gridCells++;
                    if (item.Column > maximumCellColumn) maximumCellColumn = item.Column;
                    if (item.Column >= firstColumn) cells++;
                }
                PreflightColumnMutation(firstColumn, last, count, deleting, budget, maximumCellColumn, gridCells);
                for (int index = 0; index < gridCells; index++) budget.Consume();
                if (cells > effective.MaximumAffectedCells) {
                    throw new InvalidOperationException($"Column mutation affects {cells} cells, exceeding MaximumAffectedCells ({effective.MaximumAffectedCells}).");
                }
                var impacts = new List<ExcelMutationImpact>();
                if (cells > 0) impacts.Add(new ExcelMutationImpact("cells", cells, "Worksheet cells will be shifted or removed."));
                ExcelFormulaAxisShift shift = ExcelFormulaAxisShift.Columns(firstColumn, count, deleting);
                int formulas = InspectMutationPlanElements(ExcelWorksheetScan.CellFormulas(WorksheetRoot), budget)
                    .Count(formula => shift.TryInspect(formula.Text ?? string.Empty, out bool hasReference)
                        ? hasReference
                        : ExcelFormulaSyntaxTree.Parse(formula.Text ?? string.Empty)
                            .Nodes.OfType<ExcelFormulaReferenceSyntax>().Any());
                if (formulas > 0) impacts.Add(new ExcelMutationImpact("formulas", formulas, "Parsed formula references may be rewritten."));
                int tables = InspectMutationPlanElements(_worksheetPart.TableDefinitionParts, budget).Count();
                if (tables > 0) impacts.Add(new ExcelMutationImpact("tables", tables, "Intersecting table ranges and schemas will be remapped."));
                int drawings = InspectMutationPlanElements(
                    _worksheetPart.DrawingsPart?.WorksheetDrawing?.ChildElements
                        ?? Enumerable.Empty<OpenXmlElement>(),
                    budget).Count();
                if (drawings > 0) impacts.Add(new ExcelMutationImpact("drawings", drawings, "Cell-anchored drawing columns will be remapped."));
                string range = ExcelA1.ColumnIndexToLetters(firstColumn) + ":" + ExcelA1.ColumnIndexToLetters(last);
                return new ExcelStructuralMutationPlan(
                    this,
                    deleting ? ExcelStructuralMutationKind.DeleteColumns : ExcelStructuralMutationKind.InsertColumns,
                    range,
                    null,
                    cells,
                    impacts,
                    effective,
                    cancellationToken => {
                        cancellationToken.ThrowIfCancellationRequested();
                        ExcelStructuralMutationPlan current = PlanColumnMutation(firstColumn, count, deleting, effective);
                        ApplyColumnMutation(firstColumn, count, deleting, cancellationToken);
                        return current.AffectedCells;
                    });
            });
        }

        private void PreflightColumnMutation(
            int firstColumn,
            int lastColumn,
            int count,
            bool deleting,
            MutationPlanScanBudget budget,
            int maximumCellColumn,
            int gridCells) {
            ValidatePackageMutationReferenceSafety(
                "Structural column edits",
                new Action(budget.Consume),
                capacityTransform: reference => ExcelDocument.TransformColumnReference(
                    reference,
                    firstColumn,
                    lastColumn,
                    count,
                    deleting),
                plainFormulaShift: ExcelFormulaAxisShift.Columns(firstColumn, count, deleting));
            ValidateWorkbookSharedFormulasForStructuralEdit();
            ValidateStructuralVmlControlSafety(budget);
            ValidateColumnConnectionParameters(firstColumn, count, deleting, budget);
            if (!deleting) ValidateColumnCommentVmlAnchorCapacity(firstColumn, count, budget);
            if (!deleting) {
                for (int index = 0; index < gridCells; index++) budget.Consume();
                int maximumDefinedColumn = InspectMutationPlanElements(WorksheetRoot.MetadataDescendants<Column>(), budget)
                    .Select(column => checked((int)(column.Max?.Value ?? column.Min?.Value ?? 0U)))
                    .DefaultIfEmpty(0).Max();
                int maximumPageBreakColumn = InspectMutationPlanElements(
                        WorksheetRoot.MetadataDescendants<ColumnBreaks>().SelectMany(columnBreaks => columnBreaks.Elements<Break>()),
                        budget)
                    .Where(pageBreak => pageBreak.Id?.Value <= ExcelA1.MaxColumns)
                    .Select(pageBreak => checked((int)(pageBreak.Id?.Value ?? 0U)))
                    .DefaultIfEmpty(0).Max();
                int maximumDrawingColumn = InspectMutationPlanElements(
                        _worksheetPart.DrawingsPart?.WorksheetDrawing?.Descendants<DocumentFormat.OpenXml.Drawing.Spreadsheet.MarkerType>()
                            ?? Enumerable.Empty<DocumentFormat.OpenXml.Drawing.Spreadsheet.MarkerType>(),
                        budget)
                    .Where(marker => ExcelDocument.DrawingMarkerMovesWithPlacement(marker, candidate =>
                        int.TryParse(candidate.ColumnId?.Text, NumberStyles.Integer, CultureInfo.InvariantCulture, out int zeroBased)
                        && zeroBased + 1 >= firstColumn))
                    .Select(marker => int.TryParse(marker.ColumnId?.Text, NumberStyles.Integer, CultureInfo.InvariantCulture, out int zeroBased)
                        ? zeroBased + 1 : 0)
                    .DefaultIfEmpty(0).Max();
                int maximumUsedColumn = Math.Max(
                    Math.Max(maximumCellColumn, maximumDefinedColumn),
                    Math.Max(maximumPageBreakColumn, maximumDrawingColumn));
                if (maximumUsedColumn >= firstColumn && (long)maximumUsedColumn + count > ExcelA1.MaxColumns) {
                    throw new InvalidOperationException("Column insertion would move worksheet content or column metadata beyond the Excel column limit.");
                }
            }
            foreach (CellFormula formula in InspectMutationPlanElements(ExcelWorksheetScan.CellFormulas(WorksheetRoot), budget).Where(item =>
                item.FormulaType?.Value == CellFormulaValues.Array || item.FormulaType?.Value == CellFormulaValues.DataTable)) {
                if (!ExcelReference.TryParse(formula.Reference?.Value, out ExcelReference? range)) continue;
                range!.GetBounds(out _, out int c1, out _, out int c2);
                bool conflict = deleting
                    ? c1 <= lastColumn && c2 >= firstColumn
                    : c1 < firstColumn && c2 >= firstColumn;
                if (conflict) throw new InvalidOperationException("Column mutation would split an array formula or data table.");
            }
            foreach (TableDefinitionPart part in InspectMutationPlanElements(_worksheetPart.TableDefinitionParts, budget)) {
                Table? table = part.Table;
                if (!deleting || !ExcelReference.TryParse(table?.Reference?.Value, out ExcelReference? range)) continue;
                range!.GetBounds(out _, out int c1, out _, out int c2);
                int overlap = Math.Max(0, Math.Min(c2, lastColumn) - Math.Max(c1, firstColumn) + 1);
                if (overlap >= c2 - c1 + 1) throw new InvalidOperationException($"Column deletion would remove every column from table '{table!.Name?.Value}'.");
            }
            foreach (PivotTablePart part in InspectMutationPlanElements(_worksheetPart.PivotTableParts, budget)) {
                if (!ExcelReference.TryParse(part.ReadPivotTableDefinitionXml()?.Location?.Reference, out ExcelReference? range)) continue;
                range!.GetBounds(out _, out int c1, out _, out int c2);
                bool conflict = deleting
                    ? c1 <= lastColumn && c2 >= firstColumn
                    : c1 < firstColumn && c2 >= firstColumn;
                if (conflict) throw new InvalidOperationException("Column mutation would intersect or split a PivotTable output range.");
            }
        }

        private void ApplyColumnMutation(int firstColumn, int count, bool deleting, CancellationToken cancellationToken) {
            int lastColumn = firstColumn + count - 1;
            NormalizeImplicitCellReferences(preserveImplicitRowIndexes: true);
            MaterializeWorkbookSharedFormulasForStructuralEdit();
            IReadOnlyList<(int Row, int Column, string Name)> pendingHeaders = AdjustTableSchemasForColumnMutation(firstColumn, lastColumn, count, deleting);
            SheetData? sheetData = WorksheetRoot.GetFirstChild<SheetData>();
            if (sheetData != null) {
                foreach (Row row in sheetData.Elements<Row>().ToList()) {
                    cancellationToken.ThrowIfCancellationRequested();
                    bool rowChanged = false;
                    List<Cell> cells;
                    bool storedCells = row is ExcelStoredRow stored && stored.IsStoreAvailable;
                    if (storedCells) {
                        // Stored cells shift by column number; their references are rebuilt when written.
                        rowChanged = ((ExcelStoredRow)row).ShiftStoredColumns(firstColumn, count, deleting);
                        cells = GetDomCells(row);
                    } else {
                        cells = row.Elements<Cell>().ToList();
                    }
                    // Removing a DOM cell of a stored row must not merge its already shifted stored cells with DOM
                    // cells that still carry their old references.
                    using (ExcelStoredRow.BeginRawAccessIf(storedCells))
                    if (deleting) {
                        foreach (Cell cell in cells) {
                            string? reference = cell.CellReference?.Value;
                            int column = reference == null ? 0 : GetColumnIndex(reference);
                            if (column >= firstColumn && column <= lastColumn) {
                                RemoveCellWithValueMetadataCleanup(cell);
                                rowChanged = true;
                            } else if (column > lastColumn) {
                                int cellRow = ExcelA1.ParseCellRef(reference!).Row;
                                cell.CellReference = ExcelA1.CellReference(cellRow, column - count);
                                rowChanged = true;
                            }
                        }
                    } else {
                        foreach (Cell cell in cells) {
                            if (cell.CellReference is { Value: { } reference } cellReference
                                && ExcelA1.TryParseCellReferenceFast(reference, out int cellRow, out int column)
                                && column >= firstColumn) {
                                cellReference.Value = GetMovedCellReference(cellRow, checked(column + count));
                                rowChanged = true;
                            }
                        }
                    }
                    if (rowChanged) row.Spans = null;
                    if (!RowHasCells(row)) row.Remove();
                }
            }
            foreach ((int row, int column, string name) in pendingHeaders) WriteOwnedTableSchemaHeader(row, column, name);
            RewriteColumnDefinitions(firstColumn, lastColumn, count, deleting);
            RemapColumnConnectionParameters(firstColumn, count, deleting, cancellationToken);
            _excelDocument.RewriteColumnMutationReferences(this, firstColumn, count, deleting);
            RemapColumnPageBreaks(firstColumn, count, deleting);
            RemapColumnCommentVml(firstColumn, count, deleting);
            _excelDocument.CleanupCalculationArtifacts(save: false, ExcelCalculationCleanupPolicy.RequestFullCalculationOnOpen);
            ResetMutationCaches();
        }

        private IReadOnlyList<(int Row, int Column, string Name)> AdjustTableSchemasForColumnMutation(int firstColumn, int lastColumn, int count, bool deleting) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            var pendingHeaders = new List<(int Row, int Column, string Name)>();
            ExcelPartRef worksheet = ExcelPartRef.WorksheetForMetadata(this);
            foreach (ExcelPartRef part in worksheet.PartsOfKind(ExcelPartKind.Table)) {
                OfficeXmlNode table = part.Root;
                if (!ExcelReference.TryParse(table.Attribute("ref"), out ExcelReference? range)) continue;
                range!.GetBounds(out int r1, out int c1, out _, out int c2);
                OfficeXmlNode columns = table.Child(spreadsheet, "tableColumns");
                if (columns.IsNone) continue;

                var existing = new List<OfficeXmlNode>();
                foreach (OfficeXmlNode column in TableColumnsOf(table)) existing.Add(column);
                OfficeXmlNode filter = table.Child(spreadsheet, "autoFilter");
                bool schemaChanged = false;
                if (!deleting && firstColumn > c1 && firstColumn <= c2) {
                    schemaChanged = true;
                    int offset = firstColumn - c1;
                    uint nextId = existing.Select(item => ReadLayoutUInt32(item, "id") ?? 0U).DefaultIfEmpty().Max() + 1U;
                    var used = new HashSet<string>(existing.Select(item => item.Attribute("name") ?? string.Empty), StringComparer.OrdinalIgnoreCase);
                    OfficeXmlNode before = offset < existing.Count ? existing[offset] : columns.LastChild;
                    if (offset >= existing.Count && !before.Is(spreadsheet, "extLst")) before = default;
                    bool hasHeader = (ReadLayoutUInt32(table, "headerRowCount") ?? 1U) > 0U;
                    for (int index = 0; index < count; index++) {
                        string name = CreateUnusedTableColumnName(used, offset + index + 1);
                        OfficeXmlNode added = columns.CreateElement(spreadsheet, "tableColumn");
                        added.SetUInt32Attribute("id", nextId++);
                        added.SetAttribute("name", name);
                        columns.InsertBefore(added, before);
                        if (hasHeader) pendingHeaders.Add((r1, firstColumn + index, name));
                    }
                    foreach (OfficeXmlNode column in filter.Children(spreadsheet, "filterColumn")) {
                        uint id = ReadLayoutUInt32(column, "colId") ?? uint.MaxValue;
                        if (id >= (uint)offset) column.SetUInt32Attribute("colId", id + (uint)count);
                    }
                } else if (deleting && firstColumn <= c2 && lastColumn >= c1) {
                    schemaChanged = true;
                    int removeStart = Math.Max(firstColumn, c1) - c1;
                    int removeEnd = Math.Min(lastColumn, c2) - c1;
                    int removed = removeEnd - removeStart + 1;
                    string[] removedNames = existing.Skip(removeStart).Take(removed)
                        .Select(item => item.Attribute("name") ?? string.Empty).Where(name => name.Length > 0).ToArray();
                    for (int index = removeEnd; index >= removeStart; index--) existing[index].Remove();
                    OfficeXmlNode column = filter.Child(spreadsheet, "filterColumn");
                    while (column.Exists) {
                        OfficeXmlNode next = column.NextSiblingNamed(spreadsheet, "filterColumn");
                        uint id = ReadLayoutUInt32(column, "colId") ?? uint.MaxValue;
                        if (id >= (uint)removeStart && id <= (uint)removeEnd) column.Remove();
                        else if (id > (uint)removeEnd) column.SetUInt32Attribute("colId", id - (uint)removed);
                        column = next;
                    }
                    string tableName = table.Attribute("name") ?? table.Attribute("displayName") ?? string.Empty;
                    if (tableName.Length > 0 && removedNames.Length > 0) {
                        _excelDocument.InvalidateTableColumnReferences(tableName, removedNames, this, table);
                    }
                }
                var names = new List<string>();
                foreach (OfficeXmlNode column in TableColumnsOf(table)) names.Add(column.Attribute("name") ?? string.Empty);
                columns.SetUInt32Attribute("count", (uint)names.Count);
                if (schemaChanged) SynchronizeQueryTableSchema(part, columns, names);
            }
            return pendingHeaders;
        }

        private static string CreateUnusedTableColumnName(HashSet<string> used, int suggestedIndex) {
            int index = Math.Max(1, suggestedIndex);
            string name;
            do name = "Column" + index++.ToString(CultureInfo.InvariantCulture); while (!used.Add(name));
            return name;
        }

        private void RewriteColumnDefinitions(int firstColumn, int lastColumn, int count, bool deleting) {
            foreach (Columns columns in WorksheetRoot.Elements<Columns>().ToList()) {
                foreach (Column column in columns.Elements<Column>().ToList()) {
                    uint min = column.Min?.Value ?? 1U;
                    uint max = column.Max?.Value ?? min;
                    if (!deleting) {
                        if (min >= (uint)firstColumn) {
                            column.Min = min + (uint)count;
                            column.Max = max + (uint)count;
                        }
                        else if (max >= (uint)firstColumn) column.Max = max + (uint)count;
                    } else if (max < (uint)firstColumn) {
                        continue;
                    } else if (min > (uint)lastColumn) {
                        column.Min = min - (uint)count;
                        column.Max = max - (uint)count;
                    } else {
                        uint survivorsLeft = min < (uint)firstColumn ? (uint)firstColumn - min : 0U;
                        uint survivorsRight = max > (uint)lastColumn ? max - (uint)lastColumn : 0U;
                        if (survivorsLeft == 0U && survivorsRight == 0U) column.Remove();
                        else {
                            column.Min = survivorsLeft > 0U ? min : (uint)firstColumn;
                            column.Max = survivorsRight > 0U ? max - (uint)count : (uint)firstColumn - 1U;
                        }
                    }
                }
                if (!columns.Elements<Column>().Any()) columns.Remove();
            }
        }

        private static void ValidateStructuralColumnArguments(int firstColumn, int count) {
            if (firstColumn < 1 || firstColumn > ExcelA1.MaxColumns) throw new ArgumentOutOfRangeException(nameof(firstColumn));
            if (count < 1 || (long)firstColumn + count - 1L > ExcelA1.MaxColumns) throw new ArgumentOutOfRangeException(nameof(count));
        }
    }
}
