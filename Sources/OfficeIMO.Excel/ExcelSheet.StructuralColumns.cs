using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Globalization;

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
        // Beyond this many inserted columns, rows are not given room for them in advance.
        private const int MaximumInsertedColumnRowSlack = 16;

        private void ApplyColumnMutationWithoutTransaction(int firstColumn, int count, bool deleting) {
            ValidateStructuralColumnArguments(firstColumn, count);
            WriteLockConditional(() => {
                MaterializeDeferredDataSetImportIfNeeded();
                int maximumCellColumn = 0, gridCells = 0;
                if (!deleting) {
                    // The inserted columns are usually filled next, so a grid this call reads keeps room for them in each row.
                    _gridLoadRowCellSlack = count <= MaximumInsertedColumnRowSlack ? count : 0;
                    try {
                        MeasureGridCells(out maximumCellColumn, out gridCells);
                    } finally {
                        _gridLoadRowCellSlack = 0;
                    }
                }
                var unbounded = new MutationPlanScanBudget(int.MaxValue, long.MaxValue);
                // The checks change nothing, so their formula walks share one list per grid.
                using (ExcelWorksheetScan.BeginFormulaScope()) {
                    PreflightColumnMutation(firstColumn, firstColumn + count - 1, count, deleting, unbounded, maximumCellColumn, gridCells);
                }
                ApplyColumnMutation(firstColumn, count, deleting, CancellationToken.None);
                MarkRequiresSavePreparation();
            });
        }

        /// <summary>
        /// Counts the cells, stored or DOM, and finds the largest column any of them is at, the way
        /// <see cref="EnumerateCellCoordinates"/> places them, without building a coordinate for each.
        /// </summary>
        private void MeasureGridCells(out int maximumColumn, out int cells) {
            maximumColumn = 0;
            cells = 0;
            ExcelWorksheetGrid? grid = GetOrCreateSheetData();
            if (grid == null) return;
            foreach (ExcelGridRow row in grid.Rows) {
                int compact = 0;
                int nextColumn = 1;
                foreach (ExcelGridCell cell in row.MarkupCells) {
                    int preceding = row.CompactsBefore(cell);
                    while (compact < preceding) {
                        int compactColumn = row.CompactCellAt(compact++).Column;
                        nextColumn = compactColumn + 1;
                        if (compactColumn > maximumColumn) maximumColumn = compactColumn;
                    }
                    int column = ExcelWorksheetCoordinates.GetColumnIndex(cell.Reference, ref nextColumn);
                    if (column > maximumColumn) maximumColumn = column;
                }
                while (compact < row.CompactCount) {
                    int compactColumn = row.CompactCellAt(compact++).Column;
                    if (compactColumn > maximumColumn) maximumColumn = compactColumn;
                }
                cells += row.CompactCount + row.MarkupCells.Count;
            }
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
                if (cells > effective.MaxAffectedCells) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxAffectedCells", effective.MaxAffectedCells, message: $"Column mutation affects {cells} cells, exceeding MaxAffectedCells ({effective.MaxAffectedCells}).");
                }
                var impacts = new List<ExcelMutationImpact>();
                if (cells > 0) impacts.Add(new ExcelMutationImpact("cells", cells, "Worksheet cells will be shifted or removed."));
                ExcelFormulaAxisShift shift = ExcelFormulaAxisShift.Columns(firstColumn, count, deleting);
                int formulas = InspectMutationPlanElements(ExcelWorksheetScan.CellFormulas(GetOrCreateSheetData()), budget)
                    .Count(formula => shift.TryInspect(formula.Text ?? string.Empty, out bool hasReference)
                        ? hasReference
                        : ExcelFormulaSyntaxTree.Parse(formula.Text ?? string.Empty)
                            .Nodes.OfType<ExcelFormulaReferenceSyntax>().Any());
                if (formulas > 0) impacts.Add(new ExcelMutationImpact("formulas", formulas, "Parsed formula references may be rewritten."));
                ExcelPartRef worksheet = ExcelPartRef.WorksheetForMetadata(this);
                int tables = InspectMutationPlanElements(worksheet.PartsOfKind(ExcelPartKind.Table), budget).Count();
                if (tables > 0) impacts.Add(new ExcelMutationImpact("tables", tables, "Intersecting table ranges and schemas will be remapped."));
                int drawings = InspectMutationPlanElements(worksheet.Drawings.Root.Children().ToList(), budget)
                    .Count(drawing => !drawing.IsExtensionMarkup());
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
                plainFormulaShift: ExcelFormulaAxisShift.Columns(firstColumn, count, deleting),
                firstRuleCell: (_, references) => FirstRuleCells(references, deleting ? ExcelDocument.WholeColumns(firstColumn, lastColumn) : null));
            ExcelPartRef worksheet = ExcelPartRef.WorksheetForMetadata(this);
            ValidateWorkbookSharedFormulasForStructuralEdit();
            ValidateStructuralVmlControlSafety(budget);
            ValidateColumnConnectionParameters(firstColumn, count, deleting, budget);
            if (!deleting) ValidateColumnCommentVmlAnchorCapacity(firstColumn, count, budget);
            if (!deleting) {
                for (int index = 0; index < gridCells; index++) budget.Consume();
                int maximumDefinedColumn = InspectMutationPlanElements(
                        SelectedWorksheetMetadataChildren(WorksheetMetadataRoot, "cols")
                            .SelectMany(group => group.Children(WorksheetMarkup, "col").ToList()), budget)
                    .Select(column => checked((int)(column.UInt32Attribute("max") ?? column.UInt32Attribute("min") ?? 0U)))
                    .DefaultIfEmpty(0).Max();
                int maximumPageBreakColumn = InspectMutationPlanElements(
                        StructuralPageBreakNodes(WorksheetMetadataRoot, isRowBreak: false), budget)
                    .Select(pageBreak => pageBreak.UInt32Attribute("id") ?? 0U)
                    .Where(index => index <= ExcelA1.MaxColumns)
                    .Select(index => checked((int)index))
                    .DefaultIfEmpty(0).Max();
                int maximumDrawingColumn = InspectMutationPlanElements(ReadStructuralDrawingMarkers(worksheet.Drawings.Root), budget)
                    .Where(marker => DrawingMarkerMovesWithPlacement(marker, candidate =>
                        int.TryParse(candidate.Child(OfficeXmlNamespaces.SpreadsheetDrawing, "col").InnerText,
                            NumberStyles.Integer, CultureInfo.InvariantCulture, out int zeroBased) && zeroBased + 1 >= firstColumn))
                    .Select(marker => int.TryParse(marker.Child(OfficeXmlNamespaces.SpreadsheetDrawing, "col").InnerText,
                        NumberStyles.Integer, CultureInfo.InvariantCulture, out int zeroBased) ? zeroBased + 1 : 0)
                    .DefaultIfEmpty(0).Max();
                int maximumUsedColumn = Math.Max(
                    Math.Max(maximumCellColumn, maximumDefinedColumn),
                    Math.Max(maximumPageBreakColumn, maximumDrawingColumn));
                if (maximumUsedColumn >= firstColumn && (long)maximumUsedColumn + count > ExcelA1.MaxColumns) {
                    throw new InvalidOperationException("Column insertion would move worksheet content or column metadata beyond the Excel column limit.");
                }
            }
            foreach (ExcelGridFormula formula in InspectMutationPlanElements(ExcelWorksheetScan.CellFormulas(GetOrCreateSheetData()), budget).Where(item =>
                item.FormulaType == ExcelFormulaKind.Array || item.FormulaType == ExcelFormulaKind.DataTable)) {
                if (!ExcelReference.TryParse(formula.Reference, out ExcelReference? range)) continue;
                range!.GetBounds(out _, out int c1, out _, out int c2);
                bool conflict = deleting
                    ? c1 <= lastColumn && c2 >= firstColumn
                    : c1 < firstColumn && c2 >= firstColumn;
                if (conflict) throw new InvalidOperationException("Column mutation would split an array formula or data table.");
            }
            foreach (ExcelPartRef part in InspectMutationPlanElements(worksheet.PartsOfKind(ExcelPartKind.Table), budget)) {
                OfficeXmlNode table = part.Root;
                if (!deleting || !ExcelReference.TryParse(table.Attribute("ref"), out ExcelReference? range)) continue;
                range!.GetBounds(out _, out int c1, out _, out int c2);
                int overlap = Math.Max(0, Math.Min(c2, lastColumn) - Math.Max(c1, firstColumn) + 1);
                if (overlap >= c2 - c1 + 1) throw new InvalidOperationException($"Column deletion would remove every column from table '{table.Attribute("name")}'.");
            }
            foreach (ExcelPartRef part in InspectMutationPlanElements(worksheet.PartsOfKind(ExcelPartKind.Pivot), budget)) {
                if (!ExcelReference.TryParse(part.ReadPivotXml<PivotXml.PivotTableDefinition>()?.Location?.Reference, out ExcelReference? range)) continue;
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
            ExcelWorksheetGrid? sheetData = GetOrCreateSheetData();
            if (sheetData != null) {
                foreach (ExcelGridRow row in sheetData.Rows.ToList()) {
                    cancellationToken.ThrowIfCancellationRequested();
                    bool rowChanged = row.ShiftCompactColumns(firstColumn, count, deleting);
                    if (deleting) {
                        foreach (ExcelGridCell cell in GetDomCells(row)) {
                            string? reference = cell.Reference;
                            int column = reference == null ? 0 : GetColumnIndex(reference);
                            if (column >= firstColumn && column <= lastColumn) {
                                RemoveCellWithValueMetadataCleanup(cell);
                                rowChanged = true;
                            } else if (column > lastColumn) {
                                int cellRow = ExcelA1.ParseCellRef(reference!).Row;
                                cell.Reference = ExcelA1.CellReference(cellRow, column - count);
                                rowChanged = true;
                            }
                        }
                    } else {
                        // Moving a cell only rewrites its reference, so the row's cells are walked in place, and each moved
                        // address is new: the reference cache shared by row edits would only hold them.
                        foreach (ExcelGridCell cell in row.MarkupCells) {
                            if (cell.Reference is string reference
                                && ExcelA1.TryParseCellReferenceFast(reference, out int cellRow, out int column)
                                && column >= firstColumn) {
                                cell.Reference = ExcelA1.CellReference(cellRow, checked(column + count));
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
            RemapStructuralPageBreaks(WorksheetMetadataRoot, isRowBreak: false,
                firstColumn, deleting ? -count : count, deleting ? lastColumn : null);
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
                    uint nextId = _excelDocument.NextTableColumnId(table, existing);
                    var used = new HashSet<string>(existing.Select(item => Utilities.ExcelSanitizer.DecodeXString(item.Attribute("name") ?? string.Empty)), StringComparer.OrdinalIgnoreCase);
                    OfficeXmlNode before = offset < existing.Count ? existing[offset] : columns.LastChild;
                    if (offset >= existing.Count && !before.Is(spreadsheet, "extLst")) before = default;
                    bool hasHeaderRow = (ReadLayoutUInt32(table, "headerRowCount") ?? 1U) > 0U;
                    for (int index = 0; index < count; index++) {
                        string name = CreateUnusedTableColumnName(used, offset + index + 1);
                        OfficeXmlNode added = columns.CreateElement(spreadsheet, "tableColumn");
                        added.SetUInt32Attribute("id", nextId++);
                        added.SetAttribute("name", Utilities.ExcelSanitizer.EncodeTableColumnName(name));
                        columns.InsertBefore(added, before);
                        if (hasHeaderRow) pendingHeaders.Add((r1, firstColumn + index, name));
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
                        .Select(item => Utilities.ExcelSanitizer.DecodeXString(item.Attribute("name") ?? string.Empty)).Where(name => name.Length > 0).ToArray();
                    for (int index = removeEnd; index >= removeStart; index--) existing[index].Remove();
                    OfficeXmlNode column = filter.Child(spreadsheet, "filterColumn");
                    while (column.Exists) {
                        OfficeXmlNode next = column.NextSiblingNamed(spreadsheet, "filterColumn");
                        uint id = ReadLayoutUInt32(column, "colId") ?? uint.MaxValue;
                        if (id >= (uint)removeStart && id <= (uint)removeEnd) column.RemoveKeepingLeadingMarkup();
                        else if (id > (uint)removeEnd) column.SetUInt32Attribute("colId", id - (uint)removed);
                        column = next;
                    }
                    string tableName = table.Attribute("name") ?? table.Attribute("displayName") ?? string.Empty;
                    if (tableName.Length > 0 && removedNames.Length > 0) {
                        _excelDocument.InvalidateTableColumnReferences(tableName, removedNames, this, table);
                    }
                }
                var names = new List<string>();
                foreach (OfficeXmlNode column in TableColumnsOf(table)) names.Add(Utilities.ExcelSanitizer.DecodeXString(column.Attribute("name") ?? string.Empty));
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
            foreach (OfficeXmlNode columns in SelectedWorksheetMetadataChildren(WorksheetMetadataRoot, "cols").ToList()) {
                foreach (OfficeXmlNode column in columns.Children(WorksheetMarkup, "col").ToList()) {
                    uint min = column.UInt32Attribute("min") ?? 1U;
                    uint max = column.UInt32Attribute("max") ?? min;
                    if (!deleting) {
                        if (min >= (uint)firstColumn) {
                            column.SetUInt32Attribute("min", min + (uint)count);
                            column.SetUInt32Attribute("max", max + (uint)count);
                        }
                        else if (max >= (uint)firstColumn) column.SetUInt32Attribute("max", max + (uint)count);
                    } else if (max < (uint)firstColumn) {
                        continue;
                    } else if (min > (uint)lastColumn) {
                        column.SetUInt32Attribute("min", min - (uint)count);
                        column.SetUInt32Attribute("max", max - (uint)count);
                    } else {
                        uint survivorsLeft = min < (uint)firstColumn ? (uint)firstColumn - min : 0U;
                        uint survivorsRight = max > (uint)lastColumn ? max - (uint)lastColumn : 0U;
                        if (survivorsLeft == 0U && survivorsRight == 0U) column.RemoveKeepingLeadingMarkup();
                        else {
                            column.SetUInt32Attribute("min", survivorsLeft > 0U ? min : (uint)firstColumn);
                            column.SetUInt32Attribute("max", survivorsRight > 0U ? max - (uint)count : (uint)firstColumn - 1U);
                        }
                    }
                }
                if (columns.FirstChild.IsNone) columns.RemoveKeepingLeadingMarkup(keepEmptyElementMarkup: true);
            }
        }

        private static IEnumerable<OfficeXmlNode> ReadStructuralDrawingMarkers(OfficeXmlNode drawing, bool allDrawingBranches = false) =>
            ReadSelectedStructuralMarkup(drawing, allDrawingBranches).Where(element => element.Is(OfficeXmlNamespaces.SpreadsheetDrawing, "from")
                || element.Is(OfficeXmlNamespaces.SpreadsheetDrawing, "to"));

        private static IEnumerable<OfficeXmlNode> ReadSelectedStructuralMarkup(OfficeXmlNode root, bool allDrawingBranches = false, bool skipSheetData = false) {
            var pending = new Stack<OfficeXmlNode>();
            pending.Push(root.FirstChild);
            while (pending.Count != 0) {
                OfficeXmlNode element = pending.Pop();
                if (element.IsNone) continue;
                if (element.NextSibling.Exists) pending.Push(element.NextSibling);
                if (element.Is(OfficeXmlNamespaces.MarkupCompatibility, "AlternateContent")) {
                    if (allDrawingBranches) {
                        // A row shift keeps drawing coordinates aligned in every representation of the anchor.
                        foreach (OfficeXmlNode branch in element.Children().ToList().AsEnumerable().Reverse()) {
                            if (branch.Is(OfficeXmlNamespaces.MarkupCompatibility, "Choice")
                                || branch.Is(OfficeXmlNamespaces.MarkupCompatibility, "Fallback")) pending.Push(branch.FirstChild);
                        }
                    } else {
                        pending.Push(GetWorksheetCompatibilityBranch(element, OfficeOpenXmlFileFormatVersion.Office2016).FirstChild);
                    }
                    continue;
                }
                if (element.LocalName == "extLst" || (skipSheetData && element.Is(WorksheetMarkup, "sheetData"))) continue;
                yield return element;
                if (element.FirstChild.Exists) pending.Push(element.FirstChild);
            }
        }

        private static bool DrawingMarkerMovesWithPlacement(OfficeXmlNode marker, Func<OfficeXmlNode, bool> directMarkerMoves) {
            const int drawingNamespace = OfficeXmlNamespaces.SpreadsheetDrawing;
            OfficeXmlNode anchor = marker.AncestorOrSelf(drawingNamespace, "twoCellAnchor");
            if (anchor.IsNone) return directMarkerMoves(marker);
            string? placement = anchor.Attribute("editAs");
            if (placement == "absolute") return false;
            if (placement != "oneCell" || marker != anchor.Child(drawingNamespace, "to")) return directMarkerMoves(marker);
            OfficeXmlNode from = anchor.Child(drawingNamespace, "from");
            return from.Exists && directMarkerMoves(from);
        }

        private static void ValidateStructuralColumnArguments(int firstColumn, int count) {
            if (firstColumn < 1 || firstColumn > ExcelA1.MaxColumns) throw new ArgumentOutOfRangeException(nameof(firstColumn));
            if (count < 1 || (long)firstColumn + count - 1L > ExcelA1.MaxColumns) throw new ArgumentOutOfRangeException(nameof(count));
        }
    }
}
