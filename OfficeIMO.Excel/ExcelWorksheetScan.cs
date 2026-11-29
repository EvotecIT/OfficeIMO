namespace OfficeIMO.Excel {
    /// <summary>Scans live worksheet cells without loading unrelated worksheet parts.</summary>
    internal static class ExcelWorksheetScan {
        [ThreadStatic]
        private static FormulaScope? _formulaScope;

        internal static ExcelGridFormula? FindFormula(ExcelGridCell cell) => cell.CellFormula;

        internal static void SetValueText(ExcelGridCell cell, string text) => cell.ValueText = text;

        internal static void RemoveInlineString(ExcelGridCell cell) => cell.InlineString = default;

        internal static IEnumerable<ExcelGridCell> Cells(ExcelWorksheetGrid grid) {
            foreach (ExcelGridRow row in grid.Rows) {
                foreach (ExcelGridCell cell in row.Cells()) yield return cell;
            }
        }

        internal static IEnumerable<ExcelGridFormula> CellFormulas(ExcelWorksheetGrid grid) =>
            _formulaScope?.Formulas(grid) ?? ScanCellFormulas(grid);

        private static IEnumerable<ExcelGridFormula> ScanCellFormulas(ExcelWorksheetGrid grid) {
            foreach (ExcelGridRow row in grid.Rows) {
                foreach (ExcelGridCell cell in row.MarkupCells) {
                    if (cell.CellFormula is { } formula) yield return formula;
                }
            }
        }

        internal static IEnumerable<ExcelGridCell> FormulaCells(ExcelWorksheetGrid grid) {
            foreach (ExcelGridFormula formula in ScanCellFormulas(grid)) yield return formula.Cell!;
        }

        internal static List<ExcelGridCell> DomCells(ExcelGridRow row) => new List<ExcelGridCell>(row.MarkupCells);

        /// <summary>Keeps the formula list for the checks and rewrites within one structural edit.</summary>
        internal static FormulaScope BeginFormulaScope() => new FormulaScope();

        internal sealed class FormulaScope : IDisposable {
            private readonly FormulaScope? _parent = _formulaScope;
            private readonly Dictionary<ExcelWorksheetGrid, List<ExcelGridFormula>> _formulas =
                new Dictionary<ExcelWorksheetGrid, List<ExcelGridFormula>>();

            internal FormulaScope() => _formulaScope = this;

            internal IEnumerable<ExcelGridFormula> Formulas(ExcelWorksheetGrid grid) {
                if (!_formulas.TryGetValue(grid, out List<ExcelGridFormula>? formulas)) {
                    formulas = new List<ExcelGridFormula>(ScanCellFormulas(grid));
                    _formulas.Add(grid, formulas);
                }
                return formulas;
            }

            internal void Refresh(ExcelWorksheetGrid grid) => _formulas.Remove(grid);

            public void Dispose() => _formulaScope = _parent;
        }
    }
}
