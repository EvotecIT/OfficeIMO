using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    /// <summary>Scans live worksheet cells without loading unrelated worksheet parts.</summary>
    internal static class ExcelWorksheetScan {
        [ThreadStatic]
        private static FormulaScope? _formulaScope;

        internal static ExcelGridFormula? FindFormula(ExcelGridCell cell) => cell.CellFormula;

        /// <summary>Sets the cell's value text and removes the inline text it replaces.</summary>
        internal static void SetValueText(ExcelGridCell cell, string text) {
            cell.ValueText = text;
            RemoveInlineString(cell);
        }

        internal static void RemoveInlineString(ExcelGridCell cell) => cell.InlineString = default;

        /// <summary>Removes inline text and its cell type, for a cell that gets a formula or belongs to a spill.</summary>
        internal static void ClearInlineText(ExcelGridCell cell) {
            if (cell.ValueType == ExcelCellValueType.InlineString) cell.ValueType = null;
            RemoveInlineString(cell);
        }

        internal static IEnumerable<ExcelGridCell> Cells(ExcelWorksheetGrid grid) {
            foreach (ExcelGridRow row in grid.Rows) {
                foreach (ExcelGridCell cell in row.Cells()) yield return cell;
            }
        }

        /// <summary>Enumerates values in worksheet order without promoting compact cells to editable markup.</summary>
        internal static IEnumerable<CellValueView> ReadCells(ExcelWorksheetGrid grid) {
            int rowIndex = 0;
            foreach (ExcelGridRow row in grid.Rows) {
                string? index = row.IsVirtual ? null : row.Markup.Attribute("r");
                if (index == null || (uint.TryParse(index, NumberStyles.Integer, CultureInfo.InvariantCulture, out uint explicitIndex)
                    && explicitIndex <= ExcelA1.MaxRows)) {
                    row.ResolveRowIndex(ref rowIndex);
                }
                // A malformed row index is irrelevant to the addresses on its markup cells.
                foreach (CellValueView cell in ReadCells(row, rowIndex)) yield return cell;
            }
        }

        internal static IEnumerable<CellValueView> ReadCells(ExcelGridRow row, int rowIndex) {
            int compact = 0;
            CellValueView previous = default;
            // Stored formulas stay compact: reads share the read lock, so they must not turn them into markup.
            foreach (ExcelGridCell cell in row.MarkupCellsBesideStoredFormulas) {
                int preceding = row.CompactsBefore(cell);
                while (compact < preceding) yield return previous = new CellValueView(row, rowIndex, null, row.CompactCellAt(compact++));
                // A cell without a readable reference follows the one before it, up to the last column a sheet has.
                int implied = ExcelA1.ParseColumnIndexFromCellReferenceFast(cell.Reference) > 0 ? 0 : (previous.Row == null ? 0 : previous.Column) + 1;
                if (implied > ExcelA1.MaxColumns) continue;
                yield return previous = new CellValueView(row, rowIndex, cell, default, implied);
            }
            while (compact < row.CompactCount) yield return new CellValueView(row, rowIndex, null, row.CompactCellAt(compact++));
        }

        internal readonly record struct CellValueView(ExcelGridRow Row, int RowIndex, ExcelGridCell? Cell, ExcelStoredCell Compact, int ImpliedColumn = 0) {
            internal string? Reference => Cell != null ? Cell.Reference : ExcelA1.CellReference(RowIndex, Compact.Column);
            internal int Column => ImpliedColumn > 0 ? ImpliedColumn : Cell != null ? ExcelA1.ParseColumnIndexFromCellReferenceFast(Cell.Reference) : Compact.Column;
            internal ExcelCellValueType? ValueType => Cell != null ? Cell.ValueType : Compact.ValueType;
            internal uint? StyleIndex => Cell != null ? Cell.StyleIndex : Compact.HasStyle ? Compact.Style : null;
            internal string? ValueText => Cell != null ? Cell.ValueText : HasCompactInlineText ? null : Compact.Value;
            /// <summary>The inline string's markup, which a compact cell has none of; <see cref="HasInlineString"/> covers both.</summary>
            internal OfficeXmlNode InlineString => Cell?.InlineString ?? default;
            internal bool HasInlineString => HasCompactInlineText || InlineString.Exists;
            private bool HasCompactInlineText => Cell == null && Compact.Type == ExcelStoredCellType.InlineString;
            internal string? FormulaText => Cell != null ? Cell.CellFormula?.Text : Compact.FormulaText;

            /// <summary>A detached markup copy of the cell; a compact cell stays compact in its row.</summary>
            internal ExcelGridCell CopyMarkup() => Cell != null ? Cell.Clone() : ExcelGridRow.CopyToMarkup(Compact, RowIndex);
        }

        internal static IEnumerable<ExcelGridCell> CellMarkup(ExcelWorksheetGrid grid) {
            foreach (ExcelGridRow row in grid.Rows) {
                foreach (ExcelGridCell cell in row.MarkupCells) yield return cell;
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
            // A cell is a formula cell when it has an f element; no formula wrapper is needed to say so.
            foreach (ExcelGridRow row in grid.Rows) {
                foreach (ExcelGridCell cell in row.MarkupCells) {
                    if (cell.Markup.Child(OfficeXmlNamespaces.SpreadsheetML, "f").Exists) yield return cell;
                }
            }
        }

        /// <summary>The markup cells with a formula element, leaving the rows' stored formulas in their compact cells.</summary>
        internal static IEnumerable<ExcelGridCell> FormulaCellsBesideStoredFormulas(ExcelWorksheetGrid grid) {
            foreach (ExcelGridRow row in grid.Rows) {
                foreach (ExcelGridCell cell in row.MarkupCellsBesideStoredFormulas) {
                    if (cell.Markup.Child(OfficeXmlNamespaces.SpreadsheetML, "f").Exists) yield return cell;
                }
            }
        }

        internal static List<ExcelGridCell> DomCells(ExcelGridRow row) => row.MarkupCells.ToList();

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
