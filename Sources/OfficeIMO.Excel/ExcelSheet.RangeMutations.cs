using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>Plans insertion of a rectangular cell block.</summary>
        public ExcelStructuralMutationPlan PlanInsertCells(
            string range,
            ExcelCellShiftDirection direction,
            ExcelMutationPlanOptions? options = null) {
            if (direction != ExcelCellShiftDirection.Right && direction != ExcelCellShiftDirection.Down) {
                throw new ArgumentOutOfRangeException(nameof(direction), "Cell insertion shifts right or down.");
            }
            return PlanCellShift(range, direction, inserting: true, options);
        }

        /// <summary>Plans deletion of a rectangular cell block.</summary>
        public ExcelStructuralMutationPlan PlanDeleteCells(
            string range,
            ExcelCellShiftDirection direction,
            ExcelMutationPlanOptions? options = null) {
            if (direction != ExcelCellShiftDirection.Left && direction != ExcelCellShiftDirection.Up) {
                throw new ArgumentOutOfRangeException(nameof(direction), "Cell deletion shifts left or up.");
            }
            return PlanCellShift(range, direction, inserting: false, options);
        }

        /// <summary>Transactionally inserts cells.</summary>
        public ExcelMutationResult InsertCells(string range, ExcelCellShiftDirection direction, ExcelMutationPlanOptions? options = null, CancellationToken cancellationToken = default) =>
            PlanInsertCells(range, direction, options).Apply(cancellationToken);

        /// <summary>Transactionally deletes cells.</summary>
        public ExcelMutationResult DeleteCells(string range, ExcelCellShiftDirection direction, ExcelMutationPlanOptions? options = null, CancellationToken cancellationToken = default) =>
            PlanDeleteCells(range, direction, options).Apply(cancellationToken);

        /// <summary>Plans a formula-aware cell-range copy.</summary>
        public ExcelStructuralMutationPlan PlanCopyRange(string sourceRange, string destinationTopLeft, ExcelMutationPlanOptions? options = null) =>
            PlanRangeTransfer(sourceRange, destinationTopLeft, move: false, transpose: false, options);

        /// <summary>Plans a formula-aware cell-range move.</summary>
        public ExcelStructuralMutationPlan PlanMoveRange(string sourceRange, string destinationTopLeft, ExcelMutationPlanOptions? options = null) =>
            PlanRangeTransfer(sourceRange, destinationTopLeft, move: true, transpose: false, options);

        /// <summary>Plans a formula-aware transposed copy.</summary>
        public ExcelStructuralMutationPlan PlanTransposeRange(string sourceRange, string destinationTopLeft, ExcelMutationPlanOptions? options = null) =>
            PlanRangeTransfer(sourceRange, destinationTopLeft, move: false, transpose: true, options);

        /// <summary>Copies cells, styles, formulas, and cell-anchored images.</summary>
        internal ExcelMutationResult CopyRange(string sourceRange, string destinationTopLeft, ExcelMutationPlanOptions? options = null, CancellationToken cancellationToken = default) =>
            PlanCopyRange(sourceRange, destinationTopLeft, options).Apply(cancellationToken);

        /// <summary>Moves cells, styles, formulas, and cell-anchored images.</summary>
        internal ExcelMutationResult MoveRange(string sourceRange, string destinationTopLeft, ExcelMutationPlanOptions? options = null, CancellationToken cancellationToken = default) =>
            PlanMoveRange(sourceRange, destinationTopLeft, options).Apply(cancellationToken);

        /// <summary>Copies a range with rows and columns transposed.</summary>
        internal ExcelMutationResult TransposeRange(string sourceRange, string destinationTopLeft, ExcelMutationPlanOptions? options = null, CancellationToken cancellationToken = default) =>
            PlanTransposeRange(sourceRange, destinationTopLeft, options).Apply(cancellationToken);

        private ExcelStructuralMutationPlan PlanCellShift(
            string range,
            ExcelCellShiftDirection direction,
            bool inserting,
            ExcelMutationPlanOptions? options) {
            ExcelReference affected = ParseLocalCellRange(range);
            ExcelMutationPlanOptions effective = (options ?? new ExcelMutationPlanOptions()).CloneAndValidate();
            affected.GetBounds(out int r1, out int c1, out int r2, out int c2);
            ExcelReference shiftedBand = GetCellShiftBand(affected, direction);
            return Locking.ExecuteRead(_excelDocument.EnsureLock(), () => {
                EnsureMutationPlanCanInspectWithoutMaterializing();
                MutationPlanScanBudget budget = CreateMutationPlanScanBudget(effective);
                ValidatePackageMutationReferenceSafety(
                    "Cell shifts",
                    budget.Consume,
                    shiftedBand,
                    direction,
                    reference => ExcelDocument.TransformCellShiftReference(
                        reference,
                        affected,
                        direction,
                        inserting),
                    firstRuleCell: (_, references) => FirstRuleCells(references, inserting ? null : affected));
                PreflightCellShift(affected, direction, inserting, budget);
                int count = InspectMutationPlanElements(EnumerateCellsWithEffectiveCoordinates(), budget).Count(item => {
                    int row = item.Row;
                    int column = item.Column;
                    return direction == ExcelCellShiftDirection.Right || direction == ExcelCellShiftDirection.Left
                        ? row >= r1 && row <= r2 && column >= c1
                        : column >= c1 && column <= c2 && row >= r1;
                });
                if (count > effective.MaxAffectedCells) throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxAffectedCells", effective.MaxAffectedCells, message: $"Cell shift affects {count} cells, exceeding MaxAffectedCells ({effective.MaxAffectedCells}).");
                var impacts = new[] { new ExcelMutationImpact("cells", count, "Cells in the selected row or column band will be shifted.") };
                ExcelStructuralMutationKind kind = inserting
                    ? direction == ExcelCellShiftDirection.Right ? ExcelStructuralMutationKind.InsertCellsRight : ExcelStructuralMutationKind.InsertCellsDown
                    : direction == ExcelCellShiftDirection.Left ? ExcelStructuralMutationKind.DeleteCellsLeft : ExcelStructuralMutationKind.DeleteCellsUp;
                return new ExcelStructuralMutationPlan(this, kind, affected.ToString(), null, count, impacts, effective,
                    cancellationToken => {
                        cancellationToken.ThrowIfCancellationRequested();
                        ExcelStructuralMutationPlan current = PlanCellShift(affected.ToString(), direction, inserting, effective);
                        ApplyCellShift(affected, direction, inserting, cancellationToken);
                        return current.AffectedCells;
                    });
            });
        }

        private ExcelStructuralMutationPlan PlanRangeTransfer(
            string sourceRange,
            string destinationTopLeft,
            bool move,
            bool transpose,
            ExcelMutationPlanOptions? options) {
            ExcelReference source = ParseLocalCellRange(sourceRange);
            ExcelReference destination = ExcelReference.Parse(destinationTopLeft);
            if (destination.Kind != ExcelReferenceKind.Cell || destination.IsQualified) throw new ArgumentException("Destination must be one local A1 cell.", nameof(destinationTopLeft));
            source.GetBounds(out int r1, out int c1, out int r2, out int c2);
            int rows = r2 - r1 + 1;
            int columns = c2 - c1 + 1;
            int destinationRows = transpose ? columns : rows;
            int destinationColumns = transpose ? rows : columns;
            if ((long)destination.Start.Row + destinationRows - 1L > ExcelA1.MaxRows
                || (long)destination.Start.Column + destinationColumns - 1L > ExcelA1.MaxColumns) {
                throw new ArgumentOutOfRangeException(nameof(destinationTopLeft), "Destination range exceeds worksheet limits.");
            }
            long area = (long)rows * columns;
            ExcelMutationPlanOptions effective = (options ?? new ExcelMutationPlanOptions()).CloneAndValidate();
            if (area > effective.MaxAffectedCells) throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxAffectedCells", effective.MaxAffectedCells, message: $"Range transfer affects {area} cells, exceeding MaxAffectedCells ({effective.MaxAffectedCells}).");
            return Locking.ExecuteRead(_excelDocument.EnsureLock(), () => {
                EnsureMutationPlanCanInspectWithoutMaterializing();
                MutationPlanScanBudget budget = CreateMutationPlanScanBudget(effective);
                if (move) {
                    List<string> overwritten = ReadOverwrittenRanges(source, destination.Start.Row, destination.Start.Column,
                        destination.Start.Row + destinationRows - 1, destination.Start.Column + destinationColumns - 1);
                    ValidatePackageMutationReferenceSafety(
                        "Range moves",
                        budget.Consume,
                        source,
                        firstRuleCell: (owner, references) => FirstRuleCellsOfMove(owner, references, overwritten, source));
                } else {
                    ValidateA1MutationReferenceMode("Range transfers");
                }
                PreflightRangeTransfer(source, destination.Start.Row, destination.Start.Column, destinationRows, destinationColumns, move, transpose, budget);
                int existing = InspectMutationPlanElements(EnumerateCellsWithEffectiveCoordinates(), budget)
                    .Count(item => source.Contains(item.Row, item.Column));
                int images = InspectMutationPlanElements(Images, budget)
                    .Count(image => !image.HasAbsoluteAnchor && source.Contains(image.RowIndex, image.ColumnIndex));
                var impacts = new List<ExcelMutationImpact> {
                    new ExcelMutationImpact("cells", existing, "Existing cells, formulas, and styles will be transferred.")
                };
                if (images > 0) impacts.Add(new ExcelMutationImpact("images", images, "Cell-anchored images will follow the transfer."));
                ExcelStructuralMutationKind kind = transpose ? ExcelStructuralMutationKind.Transpose : move ? ExcelStructuralMutationKind.Move : ExcelStructuralMutationKind.Copy;
                return new ExcelStructuralMutationPlan(this, kind, source.ToString(), destination.ToString(), (int)area, impacts, effective,
                    cancellationToken => {
                        cancellationToken.ThrowIfCancellationRequested();
                        ExcelStructuralMutationPlan current = PlanRangeTransfer(source.ToString(), destination.ToString(), move, transpose, effective);
                        ApplyRangeTransfer(
                            source,
                            destination.Start.Row,
                            destination.Start.Column,
                            move,
                            transpose,
                            effective.MaxSnapshotCharacters,
                            cancellationToken);
                        return current.AffectedCells;
                    });
            });
        }

        private void PreflightCellShift(
            ExcelReference affected,
            ExcelCellShiftDirection direction,
            bool inserting,
            MutationPlanScanBudget? budget = null) {
            ValidateWorkbookSharedFormulasForStructuralEdit();
            ValidateStructuralVmlControlSafety(budget);
            affected.GetBounds(out int r1, out int c1, out int r2, out int c2);
            EnsureNoIntersectingOwnedStructures(
                GetCellShiftBand(affected, direction),
                "Cell shifts cannot split tables, merged cells, array formulas, data tables, or PivotTable output ranges in the shifted band.",
                budget);
            ValidateCellShiftConnectionParameters(affected, direction, inserting, budget);
            if (!inserting) return;
            if (direction == ExcelCellShiftDirection.Right) {
                int maxCell = InspectMutationPlanElements(EnumerateCellsWithEffectiveCoordinates(), budget)
                    .Where(item => item.Row >= r1 && item.Row <= r2)
                    .Select(item => item.Column).DefaultIfEmpty().Max();
                int maxDrawing = InspectMutationPlanElements(
                        ReadStructuralDrawingMarkers(ExcelPartRef.WorksheetForMetadata(this).Drawings.Root),
                        budget)
                    .Where(marker => DrawingMarkerMovesWithPlacement(marker, candidate =>
                        TryGetDrawingMarkerCoordinates(candidate, out int row, out int column)
                        && row >= r1 && row <= r2 && column >= c1))
                    .Select(marker => TryGetDrawingMarkerCoordinates(marker, out _, out int column) ? column : 0)
                    .DefaultIfEmpty().Max();
                int max = Math.Max(maxCell, maxDrawing);
                if ((long)max + c2 - c1 + 1L > ExcelA1.MaxColumns) throw new InvalidOperationException("Cell insertion would exceed the worksheet column limit.");
            } else {
                int maxCell = InspectMutationPlanElements(EnumerateCellsWithEffectiveCoordinates(), budget)
                    .Where(item => item.Column >= c1 && item.Column <= c2)
                    .Select(item => item.Row).DefaultIfEmpty().Max();
                int maxDrawing = InspectMutationPlanElements(
                        ReadStructuralDrawingMarkers(ExcelPartRef.WorksheetForMetadata(this).Drawings.Root),
                        budget)
                    .Where(marker => DrawingMarkerMovesWithPlacement(marker, candidate =>
                        TryGetDrawingMarkerCoordinates(candidate, out int row, out int column)
                        && column >= c1 && column <= c2 && row >= r1))
                    .Select(marker => TryGetDrawingMarkerCoordinates(marker, out int row, out _) ? row : 0)
                    .DefaultIfEmpty().Max();
                int max = Math.Max(maxCell, maxDrawing);
                if ((long)max + r2 - r1 + 1L > ExcelA1.MaxRows) throw new InvalidOperationException("Cell insertion would exceed the worksheet row limit.");
            }
        }

        private void PreflightRangeTransfer(
            ExcelReference source,
            int destinationRow,
            int destinationColumn,
            int rows,
            int columns,
            bool move,
            bool transpose,
            MutationPlanScanBudget? budget = null) {
            ValidateWorkbookSharedFormulasForStructuralEdit();
            ExcelReference destination = ExcelReference.Parse(ExcelA1.CellReference(destinationRow, destinationColumn) + ":" + ExcelA1.CellReference(destinationRow + rows - 1, destinationColumn + columns - 1));
            if (move || transpose) {
                EnsureNoIntersectingOwnedStructures(source, "Move and transpose cannot split owned table, merge, array, data-table, or PivotTable structures.", budget);
            }
            EnsureNoIntersectingOwnedStructures(destination, "Range-transfer destination cannot overwrite owned table, merge, array, data-table, or PivotTable structures.", budget);
            if (move) {
                ValidateRangeMoveHyperlinks(source, destination, budget);
                ValidateRangeMoveCommentVmlAnchors(source, destination, budget);
            }
            foreach (ExcelGridCell cell in InspectMutationPlanElements(EnumerateCellsWithEffectiveCoordinates(), budget)
                .Where(item => source.Contains(item.Row, item.Column))
                .Select(item => item.Cell)) {
                ExcelFormulaKind? type = cell.CellFormula?.FormulaType;
                if (type == ExcelFormulaKind.Array || type == ExcelFormulaKind.DataTable) {
                    throw new InvalidOperationException("Range transfer cannot split array or data-table formulas.");
                }
            }
        }

        private void EnsureNoIntersectingOwnedStructures(
            ExcelReference range,
            string message,
            MutationPlanScanBudget? budget = null,
            string? excludedTablePartName = null) {
            foreach ((_, ExcelPartRef part) in InspectMutationPlanElements(GetTableDefinitionParts(), budget)) {
                if (!string.Equals(part.Name, excludedTablePartName, StringComparison.Ordinal)
                    && ExcelReference.TryParse(part.Root.Attribute("ref"), out ExcelReference? table) && table!.Intersects(range)) {
                    throw new InvalidOperationException(message);
                }
            }

            bool conflict = InspectMutationPlanElements(
                    SelectedWorksheetMetadataChildren(WorksheetMetadataRoot, "mergeCells")
                        .SelectMany(group => SelectedWorksheetMetadataChildren(group, "mergeCell")), budget)
                .Any(merge => ExcelReference.TryParse(merge.Attribute("ref"), out ExcelReference? merged) && merged!.Intersects(range))
                || InspectMutationPlanElements(FormulaModel.TypedFormulaCandidates(), budget).Any(formula =>
                    formula.FormulaKind is ExcelFormulaKind.Array or ExcelFormulaKind.DataTable
                    && ExcelReference.TryParse(formula.FormulaReference, out ExcelReference? formulaRange) && formulaRange!.Intersects(range))
                || InspectMutationPlanElements(ExcelPartRef.WorksheetForMetadata(this).PartsOfKind(ExcelPartKind.Pivot), budget)
                    .Any(part => ExcelReference.TryParse(part.ReadPivotXml<PivotXml.PivotTableDefinition>()?.Location?.Reference, out ExcelReference? pivot) && pivot!.Intersects(range));
            if (conflict) throw new InvalidOperationException(message);
        }

        internal static ExcelReference GetCellShiftBand(
            ExcelReference affected,
            ExcelCellShiftDirection direction) {
            affected.GetBounds(out int r1, out int c1, out int r2, out int c2);
            string reference = direction == ExcelCellShiftDirection.Right || direction == ExcelCellShiftDirection.Left
                ? ExcelA1.CellReference(r1, c1) + ":" + ExcelA1.CellReference(r2, ExcelA1.MaxColumns)
                : ExcelA1.CellReference(r1, c1) + ":" + ExcelA1.CellReference(ExcelA1.MaxRows, c2);
            return ExcelReference.Parse(reference);
        }

        private void ApplyCellShift(ExcelReference affected, ExcelCellShiftDirection direction, bool inserting, CancellationToken cancellationToken) {
            affected.GetBounds(out int r1, out int c1, out int r2, out int c2);
            int rows = r2 - r1 + 1;
            int columns = c2 - c1 + 1;
            MaterializeWorkbookSharedFormulasForStructuralEdit();
            NormalizeImplicitCellReferences();
            List<(ExcelGridCell Cell, int Row, int Column)> cells = ExcelWorksheetScan.Cells(GetOrCreateSheetData())
                .Select(cell => TryGetCellCoordinates(cell, out int row, out int column) ? (cell, row, column) : (cell, 0, 0))
                .Where(item => item.Item2 > 0).ToList();
            IEnumerable<(ExcelGridCell Cell, int Row, int Column)> ordered = direction is ExcelCellShiftDirection.Right or ExcelCellShiftDirection.Down
                ? cells.OrderByDescending(item => direction == ExcelCellShiftDirection.Right ? item.Column : item.Row)
                : cells.OrderBy(item => direction == ExcelCellShiftDirection.Left ? item.Column : item.Row);
            var changedRows = new HashSet<ExcelGridRow>();
            foreach ((ExcelGridCell cell, int row, int column) in ordered) {
                cancellationToken.ThrowIfCancellationRequested();
                ExcelGridRow? originalRow = cell.Row;
                bool changed = false;
                bool inRowBand = row >= r1 && row <= r2;
                bool inColumnBand = column >= c1 && column <= c2;
                if (direction == ExcelCellShiftDirection.Right && inRowBand && column >= c1) {
                    cell.Reference = ExcelA1.CellReference(row, column + columns);
                    changed = true;
                } else if (direction == ExcelCellShiftDirection.Down && inColumnBand && row >= r1) {
                    MoveCellTo(cell, row + rows, column);
                    changed = true;
                }
                else if (direction == ExcelCellShiftDirection.Left && inRowBand) {
                    if (column >= c1 && column <= c2) {
                        RemoveCellWithValueMetadataCleanup(cell);
                        changed = true;
                    } else if (column > c2) {
                        cell.Reference = ExcelA1.CellReference(row, column - columns);
                        changed = true;
                    }
                } else if (direction == ExcelCellShiftDirection.Up && inColumnBand) {
                    if (row >= r1 && row <= r2) {
                        RemoveCellWithValueMetadataCleanup(cell);
                        changed = true;
                    } else if (row > r2) {
                        MoveCellTo(cell, row - rows, column);
                        changed = true;
                    }
                }
                if (!changed) continue;
                if (originalRow != null) changedRows.Add(originalRow);
                ExcelGridRow? destinationRow = cell.Row;
                if (destinationRow != null) changedRows.Add(destinationRow);
            }
            foreach (ExcelGridRow row in changedRows) row.Spans = null;
            foreach (ExcelGridRow row in GetOrCreateSheetData().Rows.Where(row => !RowHasCells(row)).ToList()) row.Remove();
            _excelDocument.RewriteCellShiftReferences(this, affected, direction, inserting);
            RewriteDrawingCellShift(affected, direction, inserting);
            _excelDocument.CleanupCalculationArtifacts(save: false, ExcelCalculationCleanupPolicy.RequestFullCalculationOnOpen);
            ResetMutationCaches();
        }

        private void MoveCellTo(ExcelGridCell cell, int row, int column) {
            cell.Remove();
            cell.Reference = ExcelA1.CellReference(row, column);
            ExcelGridCell target = GetCell(row, column);
            target.Row!.InsertBefore(cell, target);
            target.Remove();
        }

        private void ApplyRangeTransfer(
            ExcelReference source,
            int destinationRow,
            int destinationColumn,
            bool move,
            bool transpose,
            long maximumImageSnapshotBytes,
            CancellationToken cancellationToken) {
            source.GetBounds(out int sr1, out int sc1, out int sr2, out int sc2);
            int sourceRows = sr2 - sr1 + 1;
            int sourceColumns = sc2 - sc1 + 1;
            int destinationRows = transpose ? sourceColumns : sourceRows;
            int destinationColumns = transpose ? sourceRows : sourceColumns;
            MaterializeWorkbookSharedFormulasForStructuralEdit(movesCells: move);
            NormalizeImplicitCellReferences();
            PrepareRangeTransferDestinationMetadata(
                source,
                destinationRow,
                destinationColumn,
                destinationRow + destinationRows - 1,
                destinationColumn + destinationColumns - 1,
                move);
            var snapshots = ExcelWorksheetScan.Cells(GetOrCreateSheetData())
                .Where(cell => TryGetCellCoordinates(cell, out int row, out int column) && source.Contains(row, column))
                .Select(cell => {
                    TryGetCellCoordinates(cell, out int row, out int column);
                    return (Row: row, Column: column, Cell: (ExcelGridCell)cell.Clone());
                }).ToList();
            List<RangeTransferImageSnapshot> imageSnapshots = CaptureRangeTransferImageSnapshots(
                Images.Where(image => !image.HasAbsoluteAnchor && source.Contains(image.RowIndex, image.ColumnIndex)),
                move,
                maximumImageSnapshotBytes);

            if (move) {
                RemoveRangeMoveDestinationComments(
                    source,
                    destinationRow,
                    destinationColumn,
                    destinationRow + destinationRows - 1,
                    destinationColumn + destinationColumns - 1);
                RemoveRangeMoveDestinationHyperlinks(
                    source,
                    destinationRow,
                    destinationColumn,
                    destinationRow + destinationRows - 1,
                    destinationColumn + destinationColumns - 1);
                _excelDocument.RewriteMovedRangeReferences(this, source, destinationRow, destinationColumn, transpose, divideRules: true);
            }
            RemoveCellsInRange(
                destinationRow,
                destinationColumn,
                destinationRow + destinationRows - 1,
                destinationColumn + destinationColumns - 1,
                source);
            if (move) RemoveCellsInRange(sr1, sc1, sr2, sc2, source);
            foreach (var snapshot in snapshots) {
                cancellationToken.ThrowIfCancellationRequested();
                int rowOffset = snapshot.Row - sr1;
                int columnOffset = snapshot.Column - sc1;
                int targetRow = destinationRow + (transpose ? columnOffset : rowOffset);
                int targetColumn = destinationColumn + (transpose ? rowOffset : columnOffset);
                ExcelGridCell clone = snapshot.Cell;
                clone.Reference = ExcelA1.CellReference(targetRow, targetColumn);
                if (clone.CellFormula != null) {
                    clone.CellFormula.Text = move
                        ? TranslateMovedFormula(clone.CellFormula.Text, source, destinationRow, destinationColumn, transpose)
                        : TranslateCopiedFormula(clone.CellFormula.Text, snapshot.Row, snapshot.Column, targetRow, targetColumn, transpose);
                    clone.CellFormula.CalculateCell = true;
                    clone.ValueText = null;
                }
                PutClonedCell(targetRow, targetColumn, clone);
            }
            foreach (var image in imageSnapshots) {
                cancellationToken.ThrowIfCancellationRequested();
                int rowOffset = image.RowIndex - sr1;
                int columnOffset = image.ColumnIndex - sc1;
                int targetRow = destinationRow + (transpose ? columnOffset : rowOffset);
                int targetColumn = destinationColumn + (transpose ? rowOffset : columnOffset);
                if (move) {
                    image.Image.MoveTo(targetRow, targetColumn, image.OffsetX, image.OffsetY);
                    continue;
                }

                ExcelImage copy;
                string copyName = AllocateCopiedDrawingName(image.Name);
                if (image.HasTwoCellAnchor && image.ToRowIndex.HasValue && image.ToColumnIndex.HasValue) {
                    int toRow = transpose
                        ? targetRow + image.ToColumnIndex.Value - image.ColumnIndex
                        : targetRow + image.ToRowIndex.Value - image.RowIndex;
                    int toColumn = transpose
                        ? targetColumn + image.ToRowIndex.Value - image.RowIndex
                        : targetColumn + image.ToColumnIndex.Value - image.ColumnIndex;
                    if (toRow > ExcelA1.MaxRows || toColumn > ExcelA1.MaxColumns) {
                        throw new InvalidOperationException("Copied image anchor exceeds worksheet limits.");
                    }
                    copy = AddRangeImageCore(
                        ExcelA1.CellReference(targetRow, targetColumn) + ":" + ExcelA1.CellReference(targetRow, targetColumn),
                        image.Bytes!,
                        image.ContentType,
                        transpose ? image.OffsetY : image.OffsetX,
                        transpose ? image.OffsetX : image.OffsetY,
                        name: copyName,
                        altText: image.Description,
                        title: image.Title,
                        lockAspectRatio: image.IsAspectRatioLocked,
                        placement: image.Placement,
                        rotationDegrees: image.RotationDegrees);
                    copy.SetNativeTwoCellEndingMarker(
                        toRow,
                        toColumn,
                        transpose ? image.ToOffsetY : image.ToOffsetX,
                        transpose ? image.ToOffsetX : image.ToOffsetY);
                    copy.SetSize(
                        transpose ? image.Height : image.Width,
                        transpose ? image.Width : image.Height);
                } else {
                    copy = AddCellImageCore(
                        targetRow,
                        targetColumn,
                        image.Bytes!,
                        image.ContentType,
                        transpose ? image.Height : image.Width,
                        transpose ? image.Width : image.Height,
                        transpose ? image.OffsetY : image.OffsetX,
                        transpose ? image.OffsetX : image.OffsetY,
                        copyName,
                        image.Description,
                        image.IsAspectRatioLocked);
                    copy.AltTextTitle = image.Title;
                    copy.SetRotation(image.RotationDegrees);
                }
                copy.SetCropRatio(image.CropLeftRatio, image.CropTopRatio, image.CropRightRatio, image.CropBottomRatio);
                copy.SetFlip(image.FlipHorizontal, image.FlipVertical);
                copy.Hyperlink = image.HyperlinkUri;
            }
            _excelDocument.CleanupCalculationArtifacts(save: false, ExcelCalculationCleanupPolicy.RequestFullCalculationOnOpen);
            ResetMutationCaches();
        }

        private string AllocateCopiedDrawingName(string sourceName) {
            var used = new HashSet<string>(
                ReadSelectedStructuralMarkup(ExcelPartRef.WorksheetForMetadata(this).Drawings.Root)
                    .Where(node => node.Is(OfficeXmlNamespaces.SpreadsheetDrawing, "cNvPr"))
                    .Select(node => node.Attribute("name"))
                    .Where(name => !string.IsNullOrWhiteSpace(name))
                    .Select(name => name!),
                StringComparer.OrdinalIgnoreCase);
            string root = string.IsNullOrWhiteSpace(sourceName) ? "Picture" : sourceName.Trim();
            string candidate = root + " Copy";
            for (int suffix = 2; used.Contains(candidate); suffix++) candidate = root + " Copy " + suffix;
            return candidate;
        }

        private string TranslateCopiedFormula(string formula, int sourceRow, int sourceColumn, int targetRow, int targetColumn, bool transpose) {
            return ExcelFormulaSyntaxTree.Parse(formula).Rewrite(reference => {
                int MapRow(ExcelReferencePoint point) => transpose
                    ? point.ColumnAbsolute ? point.Column : targetRow + point.Column - sourceColumn
                    : point.RowAbsolute ? point.Row : targetRow + point.Row - sourceRow;
                int MapColumn(ExcelReferencePoint point) => transpose
                    ? point.RowAbsolute ? point.Row : targetColumn + point.Row - sourceRow
                    : point.ColumnAbsolute ? point.Column : targetColumn + point.Column - sourceColumn;
                ExcelReferenceKind kind = transpose
                    ? reference.Kind == ExcelReferenceKind.WholeRow ? ExcelReferenceKind.WholeColumn
                        : reference.Kind == ExcelReferenceKind.WholeColumn ? ExcelReferenceKind.WholeRow
                        : reference.Kind
                    : reference.Kind;
                int startRow = kind == ExcelReferenceKind.WholeColumn ? 0 : MapRow(reference.Start);
                int startColumn = kind == ExcelReferenceKind.WholeRow ? 0 : MapColumn(reference.Start);
                int endRow = kind == ExcelReferenceKind.WholeColumn ? 0 : MapRow(reference.End);
                int endColumn = kind == ExcelReferenceKind.WholeRow ? 0 : MapColumn(reference.End);
                if (!CoordinatesFitWorksheet(kind, startRow, startColumn, endRow, endColumn)) return null;
                return reference.WithCoordinates(
                    kind,
                    startRow,
                    startColumn,
                    endRow,
                    endColumn,
                    transpose ? reference.Start.ColumnAbsolute : null,
                    transpose ? reference.Start.RowAbsolute : null,
                    transpose ? reference.End.ColumnAbsolute : null,
                    transpose ? reference.End.RowAbsolute : null);
            });
        }

        private static bool CoordinatesFitWorksheet(
            ExcelReferenceKind kind,
            int startRow,
            int startColumn,
            int endRow,
            int endColumn) {
            bool rowsFit = kind == ExcelReferenceKind.WholeColumn
                || (startRow >= 1 && startRow <= ExcelA1.MaxRows && endRow >= 1 && endRow <= ExcelA1.MaxRows);
            bool columnsFit = kind == ExcelReferenceKind.WholeRow
                || (startColumn >= 1 && startColumn <= ExcelA1.MaxColumns && endColumn >= 1 && endColumn <= ExcelA1.MaxColumns);
            return rowsFit && columnsFit;
        }

        private static List<RangeTransferImageSnapshot> CaptureRangeTransferImageSnapshots(
            IEnumerable<ExcelImage> images,
            bool move,
            long maximumBytes) {
            var snapshots = new List<RangeTransferImageSnapshot>();
            long remainingBytes = maximumBytes;
            foreach (ExcelImage image in images) {
                byte[]? bytes = null;
                if (!move) {
                    if (!image.TryReadBytes(remainingBytes, out byte[] capturedBytes)) {
                        throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxSnapshotCharacters", null, message: $"Range-transfer image snapshots exceed MaxSnapshotCharacters ({maximumBytes}).");
                    }
                    bytes = capturedBytes;
                    remainingBytes = checked(remainingBytes - capturedBytes.LongLength);
                }
                snapshots.Add(new RangeTransferImageSnapshot(image, bytes));
            }
            return snapshots;
        }

        private sealed class RangeTransferImageSnapshot {
            internal RangeTransferImageSnapshot(ExcelImage image, byte[]? bytes) {
                Image = image;
                Bytes = bytes;
                ContentType = image.ContentType;
                Name = image.Name;
                Title = image.AltTextTitle;
                Description = image.AltText;
                HyperlinkUri = image.Hyperlink;
                IsAspectRatioLocked = image.LockAspectRatio;
                RowIndex = image.RowIndex;
                ColumnIndex = image.ColumnIndex;
                Width = image.Width;
                Height = image.Height;
                OffsetX = image.OffsetX;
                OffsetY = image.OffsetY;
                HasTwoCellAnchor = image.HasTwoCellAnchor;
                ToRowIndex = image.ToRowIndex;
                ToColumnIndex = image.ToColumnIndex;
                ToOffsetX = image.ToOffsetX;
                ToOffsetY = image.ToOffsetY;
                Placement = image.Placement;
                CropLeftRatio = image.Crop.Left;
                CropTopRatio = image.Crop.Top;
                CropRightRatio = image.Crop.Right;
                CropBottomRatio = image.Crop.Bottom;
                RotationDegrees = image.Rotation;
                FlipHorizontal = image.HorizontalFlip;
                FlipVertical = image.VerticalFlip;
            }

            internal ExcelImage Image { get; }
            internal byte[]? Bytes { get; }
            internal string ContentType { get; }
            internal string Name { get; }
            internal string Title { get; }
            internal string Description { get; }
            internal Uri? HyperlinkUri { get; }
            internal bool IsAspectRatioLocked { get; }
            internal int RowIndex { get; }
            internal int ColumnIndex { get; }
            internal OfficeLength Width { get; }
            internal OfficeLength Height { get; }
            internal OfficeLength OffsetX { get; }
            internal OfficeLength OffsetY { get; }
            internal bool HasTwoCellAnchor { get; }
            internal int? ToRowIndex { get; }
            internal int? ToColumnIndex { get; }
            internal OfficeLength ToOffsetX { get; }
            internal OfficeLength ToOffsetY { get; }
            internal ExcelDrawingPlacement Placement { get; }
            internal double CropLeftRatio { get; }
            internal double CropTopRatio { get; }
            internal double CropRightRatio { get; }
            internal double CropBottomRatio { get; }
            internal double RotationDegrees { get; }
            internal bool FlipHorizontal { get; }
            internal bool FlipVertical { get; }
        }

        private string TranslateMovedFormula(string formula, ExcelReference source, int destinationRow, int destinationColumn, bool transpose) {
            return ExcelFormulaSyntaxTree.Parse(formula).Rewrite(reference => {
                if (!string.IsNullOrWhiteSpace(reference.Qualifier)
                    && !IsCurrentSheetQualifier(reference.Qualifier!, Name)) return reference;
                return ExcelDocument.TransformMovedRangeReference(reference, source, destinationRow, destinationColumn, transpose);
            });
        }

        internal void RemapMovedConnectionParameters(
            ExcelReference source,
            int destinationRow,
            int destinationColumn,
            bool transpose) {
            HashSet<uint> connectionIds = GetWorksheetQueryConnectionIds(ExcelPartRef.WorksheetForMetadata(this));
            foreach (WorkbookConnectionRoot root in LoadWorkbookConnectionRoots()) {
                bool changed = false;
                foreach (OfficeXmlNode connection in root.Connections) {
                    foreach (OfficeXmlNode parameter in EnumerateConnectionParameters(connection)) {
                        if (parameter.Attribute("cell") is not string value
                            || !ExcelReference.TryParse(value, out ExcelReference? reference)
                            || !ConnectionParameterTargetsCurrentSheet(connection, reference!, connectionIds)) continue;
                        ExcelReference mapped = ExcelDocument.TransformMovedRangeReference(
                            reference!, source, destinationRow, destinationColumn, transpose);
                        string rewritten = mapped.ToString();
                        if (string.Equals(value, rewritten, StringComparison.OrdinalIgnoreCase)) continue;
                        parameter.SetAttribute("cell", rewritten);
                        changed = true;
                    }
                }
                if (changed) root.Save();
            }
        }

        private void ValidateCellShiftConnectionParameters(
            ExcelReference affected,
            ExcelCellShiftDirection direction,
            bool inserting,
            MutationPlanScanBudget? budget) {
            HashSet<uint> connectionIds = GetWorksheetQueryConnectionIds(ExcelPartRef.WorksheetForMetadata(this), budget);
            foreach (WorkbookConnectionRoot root in LoadWorkbookConnectionRoots(budget)) {
                foreach (OfficeXmlNode connection in InspectMutationPlanElements(root.Connections, budget)) {
                    foreach (OfficeXmlNode parameter in InspectMutationPlanElements(EnumerateConnectionParameters(connection), budget)) {
                        if (parameter.Attribute("cell") is not string value
                            || !ExcelReference.TryParse(value, out ExcelReference? reference)
                            || !ConnectionParameterTargetsCurrentSheet(connection, reference!, connectionIds)) continue;
                        ExcelReference? mapped;
                        try {
                            mapped = ExcelDocument.TransformCellShiftReference(reference!, affected, direction, inserting);
                        } catch (Exception exception) when (exception is OverflowException || exception is ArgumentOutOfRangeException) {
                            throw new InvalidOperationException(
                                $"Cell insertion would move cell-backed connection parameter '{value}' beyond worksheet limits.",
                                exception);
                        }
                        if (mapped == null) {
                            throw new InvalidOperationException(
                                $"Cannot delete cell-backed connection parameter reference '{value}'. Update or remove the parameter first.");
                        }
                    }
                }
            }
        }

        internal void RemapCellShiftConnectionParameters(
            ExcelReference affected,
            ExcelCellShiftDirection direction,
            bool inserting) {
            HashSet<uint> connectionIds = GetWorksheetQueryConnectionIds(ExcelPartRef.WorksheetForMetadata(this));
            foreach (WorkbookConnectionRoot root in LoadWorkbookConnectionRoots()) {
                bool changed = false;
                foreach (OfficeXmlNode connection in root.Connections) {
                    foreach (OfficeXmlNode parameter in EnumerateConnectionParameters(connection)) {
                        if (parameter.Attribute("cell") is not string value
                            || !ExcelReference.TryParse(value, out ExcelReference? reference)
                            || !ConnectionParameterTargetsCurrentSheet(connection, reference!, connectionIds)) continue;
                        ExcelReference? mapped = ExcelDocument.TransformCellShiftReference(
                            reference!, affected, direction, inserting);
                        if (mapped == null) {
                            throw new InvalidOperationException(
                                $"Cannot delete cell-backed connection parameter reference '{value}'. Update or remove the parameter first.");
                        }
                        string rewritten = mapped.ToString();
                        if (string.Equals(value, rewritten, StringComparison.OrdinalIgnoreCase)) continue;
                        parameter.SetAttribute("cell", rewritten);
                        changed = true;
                    }
                }
                if (changed) root.Save();
            }
        }

        private void PutClonedCell(int row, int column, ExcelGridCell clone) {
            ExcelGridCell target = GetCell(row, column);
            target.Row!.InsertBefore(clone, target);
            target.Remove();
        }

        private void RemoveCellsInRange(
            int r1,
            int c1,
            int r2,
            int c2,
            ExcelReference? preservedMetadataRange = null) {
            foreach ((ExcelGridCell cell, int row, int column) in ExcelWorksheetScan.Cells(GetOrCreateSheetData())
                .Select(cell => TryGetCellCoordinates(cell, out int row, out int column)
                    ? (Cell: cell, Row: row, Column: column)
                    : (Cell: cell, Row: 0, Column: 0))
                .Where(item => item.Row >= r1 && item.Row <= r2 && item.Column >= c1 && item.Column <= c2)
                .ToList()) {
                if (preservedMetadataRange?.Contains(row, column) != true) {
                    ClearCellValueMetadata(cell);
                }
                cell.Remove();
            }
            foreach (ExcelGridRow row in GetOrCreateSheetData().Rows.Where(row => !RowHasCells(row)).ToList()) row.Remove();
        }

        private void PrepareRangeTransferDestinationMetadata(
            ExcelReference source,
            int r1,
            int c1,
            int r2,
            int c2,
            bool move) {
            if (move) {
                RemoveRangeTransferDestinationMetadata(source, r1, c1, r2, c2);
            }
            foreach ((ExcelGridCell cell, int row, int column) in ExcelWorksheetScan.Cells(GetOrCreateSheetData())
                .Select(cell => TryGetCellCoordinates(cell, out int row, out int column)
                    ? (Cell: cell, Row: row, Column: column)
                    : (Cell: cell, Row: 0, Column: 0))
                .Where(item => item.Row >= r1 && item.Row <= r2
                    && item.Column >= c1 && item.Column <= c2
                    && !source.Contains(item.Row, item.Column))
                .ToList()) {
                ClearCellValueMetadata(cell);
            }
        }

        private static bool TryGetCellCoordinates(ExcelGridCell cell, out int row, out int column) {
            row = column = 0;
            if (cell.Reference is not string reference) return false;
            (row, column) = ExcelA1.ParseCellRef(reference);
            return row > 0 && column > 0;
        }

        private static bool TryGetDrawingMarkerCoordinates(OfficeXmlNode marker, out int row, out int column) =>
            ExcelDocument.TryGetDrawingMarkerPoint(marker, out row, out column) && row > 0 && column > 0;

        private void RewriteDrawingCellShift(ExcelReference affected, ExcelCellShiftDirection direction, bool inserting) {
            affected.GetBounds(out int r1, out int c1, out int r2, out int c2);
            int rows = r2 - r1 + 1;
            int columns = c2 - c1 + 1;
            ExcelDocument.RewriteDrawingAnchors(
                ExcelPartRef.WorksheetForMetadata(this).Drawings,
                (row, column) => {
                    if (direction == ExcelCellShiftDirection.Right && row >= r1 && row <= r2 && column >= c1) column += columns;
                    else if (direction == ExcelCellShiftDirection.Down && column >= c1 && column <= c2 && row >= r1) row += rows;
                    else if (direction == ExcelCellShiftDirection.Left && row >= r1 && row <= r2) {
                        if (column > c2) column -= columns;
                        else if (!inserting && column >= c1) column = c1;
                    } else if (direction == ExcelCellShiftDirection.Up && column >= c1 && column <= c2) {
                        if (row > r2) row -= rows;
                        else if (!inserting && row >= r1) row = r1;
                    }
                    return (row, column);
                });
        }

        private static ExcelReference ParseLocalCellRange(string range) {
            ExcelReference parsed = ExcelReference.Parse(range);
            if (parsed.IsQualified || parsed.Kind is ExcelReferenceKind.WholeColumn or ExcelReferenceKind.WholeRow) {
                throw new ArgumentException("A local cell or rectangular range is required.", nameof(range));
            }
            return parsed;
        }
    }
}
