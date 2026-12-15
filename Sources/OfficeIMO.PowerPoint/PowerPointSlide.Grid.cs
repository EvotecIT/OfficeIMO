namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSlide {
        /// <summary>Arranges shapes into a fixed grid within a region.</summary>
        /// <param name="shapes">Shapes to arrange; null entries are ignored.</param>
        /// <param name="columns">Number of grid columns, greater than zero.</param>
        /// <param name="rows">Number of grid rows, greater than zero.</param>
        /// <param name="bounds">Region to arrange within. Null uses the bounds of the shapes themselves; use <see cref="GetContentBox"/> for the slide.</param>
        /// <param name="options">Gutters, resizing and fill order, or null for the defaults. The automatic column settings are ignored.</param>
        /// <remarks>Geometry uses whole native EMUs. OfficeLength factories specify the input unit.</remarks>
        public void ArrangeShapesInGrid(IEnumerable<PowerPointShape> shapes, int columns, int rows,
            OfficeRect? bounds = null, PowerPointShapeGridOptions? options = null) {
            ArgumentNullException.ThrowIfNull(shapes);
            PowerPointShapeGridOptions resolvedOptions = options ?? new PowerPointShapeGridOptions();
            ArrangeShapesInGridCore(shapes, bounds ?? GetSelectionBounds(shapes), columns, rows, resolvedOptions.GutterX,
                resolvedOptions.GutterY, resolvedOptions.ResizeToCell, resolvedOptions.Flow);
        }

        private static void ArrangeShapesInGridCore(IEnumerable<PowerPointShape> shapes, OfficeRect bounds, int columns,
            int rows, OfficeLength gutterX, OfficeLength gutterY, bool resizeToCell, PowerPointShapeGridFlow flow) {
            ArgumentNullException.ThrowIfNull(shapes);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(columns);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(rows);
            ArgumentOutOfRangeException.ThrowIfLessThan(gutterX, OfficeLength.Zero);
            ArgumentOutOfRangeException.ThrowIfLessThan(gutterY, OfficeLength.Zero);

            List<PowerPointShape> list = NormalizeShapes(shapes);
            if (list.Count == 0) {
                return;
            }

            ValidateLayoutBounds(bounds);
            ValidateGridFlow(flow);
            OfficeRect[,] grid = BuildGrid(bounds, columns, rows, gutterX.ToEmus(), gutterY.ToEmus());
            int max = Math.Min(list.Count, columns * rows);

            for (int i = 0; i < max; i++) {
                (int row, int col) = flow == PowerPointShapeGridFlow.RowMajor
                    ? (i / columns, i % columns)
                    : (i % rows, i / rows);

                OfficeRect cell = grid[row, col];
                PowerPointShape shape = list[i];
                if (resizeToCell) {
                    shape.Bounds = cell;
                } else {
                    shape.Left = OfficeLength.Emus(cell.Left.ToEmus());
                    shape.Top = OfficeLength.Emus(cell.Top.ToEmus());
                }
            }
        }

        /// <summary>Arranges shapes into a grid whose column count is chosen from the shape count and region.</summary>
        /// <param name="shapes">Shapes to arrange; null entries are ignored.</param>
        /// <param name="bounds">Region to arrange within. Null uses the bounds of the shapes themselves; use <see cref="GetContentBox"/> for the slide.</param>
        /// <param name="options">Column limits, target cell aspect, gutters, resizing and fill order, or null for the defaults.</param>
        public void ArrangeShapesInGridAuto(IEnumerable<PowerPointShape> shapes, OfficeRect? bounds = null,
            PowerPointShapeGridOptions? options = null) {
            ArgumentNullException.ThrowIfNull(shapes);

            List<PowerPointShape> list = NormalizeShapes(shapes);
            if (list.Count == 0) {
                return;
            }

            OfficeRect region = bounds ?? GetSelectionBounds(list);
            PowerPointShapeGridOptions resolvedOptions = options ?? new PowerPointShapeGridOptions();
            ValidateLayoutBounds(region);
            if (resolvedOptions.GutterX < OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(options), "Horizontal gutter cannot be negative.");
            if (resolvedOptions.GutterY < OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(options), "Vertical gutter cannot be negative.");
            ValidateGridFlow(resolvedOptions.Flow);
            int columns = GetAutoGridColumns(list.Count, region, resolvedOptions.GutterX.ToEmus(), resolvedOptions.GutterY.ToEmus(),
                resolvedOptions.MinColumns, resolvedOptions.MaxColumns, resolvedOptions.TargetCellAspect);
            int rows = (int)Math.Ceiling(list.Count / (double)columns);

            ArrangeShapesInGridCore(list, region, columns, rows, resolvedOptions.GutterX, resolvedOptions.GutterY,
                resolvedOptions.ResizeToCell, resolvedOptions.Flow);
        }

        private static void ValidateGridFlow(PowerPointShapeGridFlow flow) {
            if (flow != PowerPointShapeGridFlow.RowMajor && flow != PowerPointShapeGridFlow.ColumnMajor) {
                throw new ArgumentOutOfRangeException(nameof(flow));
            }
        }

        private static OfficeRect[,] BuildGrid(OfficeRect bounds, int columns, int rows,
            long gutterX, long gutterY) {
            return bounds.SplitGrid(rows,columns,OfficeIMO.OfficeLength.Emus(gutterY),OfficeIMO.OfficeLength.Emus(gutterX));
        }

        private static int GetAutoGridColumns(int count, OfficeRect bounds, long gutterX, long gutterY,
            int? minColumns, int? maxColumns, double? targetCellAspect) {
            if (count <= 1) {
                return 1;
            }

            int min = Math.Max(1, minColumns ?? 1);
            int max = Math.Min(count, maxColumns ?? count);

            if (min > max) {
                throw new ArgumentOutOfRangeException(nameof(minColumns), "MinColumns cannot be greater than MaxColumns.");
            }

            double targetGridRatio = bounds.Height.ToEmus() == 0 ? count : bounds.Width.ToEmus() / (double)bounds.Height.ToEmus();
            int bestColumns = min;
            double bestScore = double.MaxValue;
            int bestEmpty = int.MaxValue;
            double bestCellDelta = double.MaxValue;

            for (int columns = min; columns <= max; columns++) {
                int rows = (int)Math.Ceiling(count / (double)columns);
                double availableWidth = bounds.Width.ToEmus() - (double)gutterX * (columns - 1);
                double availableHeight = bounds.Height.ToEmus() - (double)gutterY * (rows - 1);
                if (availableWidth <= 0 || availableHeight <= 0) {
                    continue;
                }

                double cellWidth = availableWidth / columns;
                double cellHeight = availableHeight / rows;
                if (cellWidth <= 0 || cellHeight <= 0) {
                    continue;
                }

                double score;
                if (targetCellAspect.HasValue) {
                    score = Math.Abs((cellWidth / cellHeight) - targetCellAspect.Value);
                } else {
                    score = Math.Abs((columns / (double)rows) - targetGridRatio);
                }

                int empty = (columns * rows) - count;
                double cellDelta = Math.Abs((cellWidth / cellHeight) - 1d);

                if (score < bestScore ||
                    (Math.Abs(score - bestScore) < 0.0001 && (empty < bestEmpty ||
                                                             (empty == bestEmpty && cellDelta < bestCellDelta)))) {
                    bestScore = score;
                    bestEmpty = empty;
                    bestCellDelta = cellDelta;
                    bestColumns = columns;
                }
            }

            return bestColumns;
        }
    }
}
