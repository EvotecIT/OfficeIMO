using System.Globalization;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        internal sealed class SharedFormulaDefinition {
            private readonly (int FirstRow, int FirstColumn, int LastRow, int LastColumn)? _area;
            private IReadOnlyList<ExcelFormulaReferenceCandidate>? _references;

            internal SharedFormulaDefinition(int row, int column, string formula, string? reference) {
                Row = row;
                Column = column;
                Formula = formula;
                if (string.IsNullOrWhiteSpace(reference)) {
                    _area = (1, 1, int.MaxValue, int.MaxValue);
                } else if (ExcelA1.TryParseRange(reference!.Replace("$", string.Empty),
                    out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)) {
                    _area = (firstRow, firstColumn, lastRow, lastColumn);
                }
            }

            internal int Row { get; }
            internal int Column { get; }
            internal string Formula { get; }

            /// <summary>The references of the formula, which every cell of the group moves; they are read once for all of them.</summary>
            internal IReadOnlyList<ExcelFormulaReferenceCandidate> References =>
                _references ??= ExcelFormulaReferenceRewriter.FindReferences(Formula);

            internal bool Contains(int row, int column) =>
                _area is { } area && row >= area.FirstRow && row <= area.LastRow && column >= area.FirstColumn && column <= area.LastColumn;
        }

        private IReadOnlyDictionary<uint, SharedFormulaDefinition> BuildSharedFormulaDefinitions(
            IReadOnlyDictionary<ExcelFormulaCell, (int Row, int Column)>? effectiveCoordinates = null,
            IEnumerable<ExcelFormulaCell>? cells = null) {
            var definitions = new Dictionary<uint, SharedFormulaDefinition>();
            if (cells == null && !HasSharedFormulas()) return definitions;
            effectiveCoordinates ??= BuildEffectiveCellCoordinates();
            cells ??= EnumerateFormulaCells();
            foreach (ExcelFormulaCell cell in cells) {
                if (cell.FormulaKind != ExcelFormulaKind.Shared
                    || !cell.HasFormula
                    || cell.SharedIndex is not uint sharedIndex
                    || cell.FormulaText is not string text
                    || string.IsNullOrWhiteSpace(text)
                    || text.Length > MaxSupportedFormulaLength
                    || !effectiveCoordinates.TryGetValue(cell, out var coordinate)) {
                    continue;
                }

                if (!definitions.ContainsKey(sharedIndex)) {
                    definitions.Add(
                        sharedIndex,
                        new SharedFormulaDefinition(
                            coordinate.Row,
                            coordinate.Column,
                            text,
                            cell.FormulaReference));
                }
            }

            return definitions;
        }

        private static bool HasSharedFormulas(List<ExcelFormulaCell> formulaCells) {
            foreach (ExcelFormulaCell cell in formulaCells) {
                if (cell.FormulaKind == ExcelFormulaKind.Shared) return true;
            }
            return false;
        }

        private bool HasSharedFormulas() {
            foreach (ExcelFormulaCell cell in EnumerateFormulaCells()) {
                if (cell.FormulaKind == ExcelFormulaKind.Shared) return true;
            }
            return false;
        }

        private string ResolveCellFormulaText(
            ExcelFormulaCell cell,
            IReadOnlyDictionary<uint, SharedFormulaDefinition>? sharedFormulaDefinitions = null,
            IReadOnlyDictionary<ExcelFormulaCell, (int Row, int Column)>? effectiveCoordinates = null) {
            if (!cell.HasFormula) {
                return string.Empty;
            }

            string formula = cell.FormulaText ?? string.Empty;
            if (cell.FormulaKind != ExcelFormulaKind.Shared || formula.Length > 0) {
                return formula;
            }

            if (cell.SharedIndex is not uint sharedIndex) {
                return string.Empty;
            }

            int row;
            int column;
            if (!ExcelA1.TryParseCellReferenceFast(cell.Reference, out row, out column)) {
                effectiveCoordinates ??= BuildEffectiveCellCoordinates();
                if (!effectiveCoordinates.TryGetValue(cell, out var coordinate)) {
                    return string.Empty;
                }

                row = coordinate.Row;
                column = coordinate.Column;
            }

            sharedFormulaDefinitions ??= BuildSharedFormulaDefinitions(effectiveCoordinates);
            if (!sharedFormulaDefinitions.TryGetValue(sharedIndex, out SharedFormulaDefinition? definition)
                || !definition.Contains(row, column)) {
                return string.Empty;
            }

            return TranslateSharedFormula(
                definition.Formula,
                row - definition.Row,
                column - definition.Column,
                references: definition.References);
        }

        private IReadOnlyDictionary<uint, SharedFormulaDefinition> GetFormulaEvaluationSharedDefinitions(
            ExcelSheet sheet) {
            Dictionary<string, IReadOnlyDictionary<uint, SharedFormulaDefinition>>? definitionsBySheet =
                _formulaEvaluationSharedDefinitionsBySheet;
            if (definitionsBySheet == null) {
                return sheet.BuildSharedFormulaDefinitions();
            }

            if (!definitionsBySheet.TryGetValue(sheet.Name, out IReadOnlyDictionary<uint, SharedFormulaDefinition>? definitions)) {
                definitions = sheet.BuildSharedFormulaDefinitions();
                definitionsBySheet.Add(sheet.Name, definitions);
            }

            return definitions;
        }

        internal IReadOnlyDictionary<string, string> BuildResolvedFormulaTextMap() {
            var formulas = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            List<ExcelFormulaCell> formulaCells = EnumerateFormulaCells().ToList();
            // The coordinate map covers every cell of the sheet, so a sheet without formulas skips building it.
            if (formulaCells.Count == 0) {
                return formulas;
            }

            IReadOnlyDictionary<ExcelFormulaCell, (int Row, int Column)> effectiveCoordinates = ReadFormulaCellCoordinates(formulaCells);
            IReadOnlyDictionary<uint, SharedFormulaDefinition> sharedFormulaDefinitions =
                BuildSharedFormulaDefinitions(effectiveCoordinates);
            foreach (ExcelFormulaCell cell in formulaCells) {
                if (effectiveCoordinates.TryGetValue(cell, out var coordinate)) {
                    formulas[BuildCellReference(coordinate.Row, coordinate.Column)] =
                        ResolveCellFormulaText(cell, sharedFormulaDefinitions, effectiveCoordinates);
                }
            }

            return formulas;
        }

        /// <summary>
        /// The effective coordinates of the sheet's formula cells. A stored reference is a cell's coordinate; only a cell
        /// without one takes it from the cells before it, which needs the map of the whole sheet.
        /// </summary>
        private IReadOnlyDictionary<ExcelFormulaCell, (int Row, int Column)> ReadFormulaCellCoordinates(List<ExcelFormulaCell> formulaCells) {
            var coordinates = new Dictionary<ExcelFormulaCell, (int Row, int Column)>(formulaCells.Count);
            foreach (ExcelFormulaCell cell in formulaCells) {
                if (!ExcelA1.TryParseCellReferenceFast(cell.Reference, out int row, out int column)) return BuildEffectiveCellCoordinates();
                coordinates[cell] = (row, column);
            }
            return coordinates;
        }

        /// <summary>Relocates a shared formula for evaluation and native serialization through the same reference rules.</summary>
        /// <param name="formula">The formula to relocate.</param>
        /// <param name="rowOffset">Rows to move relative references down.</param>
        /// <param name="columnOffset">Columns to move relative references to the right.</param>
        /// <param name="wrap">
        /// Continues at the other side of the sheet. The result can be longer than a formula may be, and has to go back to what it was.
        /// </param>
        /// <param name="references">The references of the formula, when they are known already.</param>
        internal string TranslateSharedFormula(string formula, int rowOffset, int columnOffset, bool wrap = false,
            IReadOnlyList<ExcelFormulaReferenceCandidate>? references = null) {
            if (formula.Length == 0 || !wrap && formula.Length > MaxSupportedFormulaLength
                || (rowOffset == 0 && columnOffset == 0)) {
                return formula;
            }

            return ExcelFormulaReferenceRewriter.RewriteReferences(formula, references ?? ExcelFormulaReferenceRewriter.FindReferences(formula), reference =>
                IsSharedFormulaFunctionToken(formula, reference)
                    ? reference.Text
                    : TranslateSharedFormulaReference(reference, rowOffset, columnOffset, wrap));
        }

        private bool IsSharedFormulaFunctionToken(string formula, ExcelFormulaReferenceCandidate match) {
            if (match.Reference.IsQualified
                || match.Reference.Kind != ExcelReferenceKind.Cell
                || match.HasSpill
                || match.Reference.Start.ColumnAbsolute
                || match.Reference.Start.RowAbsolute) {
                return false;
            }

            int cursor = match.Index + match.Length;
            int whitespaceStart = cursor;
            while (cursor < formula.Length && char.IsWhiteSpace(formula[cursor])) {
                cursor++;
            }

            if (cursor == whitespaceStart || cursor >= formula.Length || formula[cursor] != '(') {
                return false;
            }

            string token = match.Text;
            if (ExcelFormulaCapabilities.IsBuiltInFunction(token)
                || _excelDocument.Calculation.TryGetCustomFunction(token, out _)) {
                return true;
            }

            // An unregistered cell-like token followed by a parenthesized reference
            // is Excel's whitespace intersection form. Named functions remain
            // protected above, while both single-cell and range operands translate.
            return !IsParenthesizedReferenceOperand(formula, cursor);
        }

        private static bool IsParenthesizedReferenceOperand(string formula, int openingParenthesis) {
            int cursor = openingParenthesis + 1;
            int depth = 1;
            bool sawReference = false;
            while (cursor < formula.Length) {
                if (char.IsWhiteSpace(formula[cursor]) || formula[cursor] == ',') {
                    cursor++;
                    continue;
                }

                if (formula[cursor] == '(') {
                    depth++;
                    cursor++;
                    continue;
                }

                if (formula[cursor] == ')') {
                    depth--;
                    cursor++;
                    if (depth == 0) {
                        return sawReference;
                    }
                    continue;
                }

                if (!ExcelFormulaReferenceRewriter.TryReadReferenceAt(formula, cursor, out ExcelFormulaReferenceCandidate? reference)
                    || reference == null) {
                    return false;
                }

                sawReference = true;
                cursor += reference.Length;
            }

            return false;
        }

        private static string TranslateSharedFormulaReference(
            ExcelFormulaReferenceCandidate match,
            int rowOffset,
            int columnOffset,
            bool wrap) {
            ExcelReference reference = match.Reference;
            string qualifier = reference.IsQualified ? reference.Qualifier + "!" : string.Empty;
            string start;
            string end;
            switch (reference.Kind) {
                case ExcelReferenceKind.Cell:
                case ExcelReferenceKind.Range:
                    start = TranslateSharedFormulaCell(reference.Start, rowOffset, columnOffset, wrap);
                    end = reference.End.Equals(reference.Start)
                        ? start
                        : TranslateSharedFormulaCell(reference.End, rowOffset, columnOffset, wrap);
                    break;
                case ExcelReferenceKind.WholeColumn:
                    start = TranslateSharedFormulaColumn(reference.Start, columnOffset, wrap);
                    end = TranslateSharedFormulaColumn(reference.End, columnOffset, wrap);
                    break;
                case ExcelReferenceKind.WholeRow:
                    start = TranslateSharedFormulaRow(reference.Start, rowOffset, wrap);
                    end = TranslateSharedFormulaRow(reference.End, rowOffset, wrap);
                    break;
                default:
                    return match.Text;
            }
            string translated = qualifier + start;
            if (reference.Kind != ExcelReferenceKind.Cell || !reference.Start.Equals(reference.End)) translated += ":" + end;
            if (match.HasSpill) translated += "#";
            return translated;
        }

        /// <summary>References in defined names and in rules continue at the other side of the grid; shared formulas leave it.</summary>
        private static int WrapSharedFormulaIndex(int index, int count, bool wrap) =>
            !wrap ? index : index > count ? index - count : index < 1 ? index + count : index;

        private static string TranslateSharedFormulaCell(ExcelReferencePoint point, int rowOffset, int columnOffset, bool wrap) {
            int targetRow = point.RowAbsolute ? point.Row : WrapSharedFormulaIndex(point.Row + rowOffset, ExcelA1.MaxRows, wrap);
            int targetColumn = point.ColumnAbsolute ? point.Column : WrapSharedFormulaIndex(point.Column + columnOffset, ExcelA1.MaxColumns, wrap);
            if (targetRow <= 0 || targetRow > ExcelA1.MaxRows || targetColumn <= 0 || targetColumn > ExcelA1.MaxColumns) {
                return "#REF!";
            }

            return (point.ColumnAbsolute ? "$" : string.Empty)
                + ExcelA1.ColumnIndexToLetters(targetColumn)
                + (point.RowAbsolute ? "$" : string.Empty)
                + targetRow.ToString(CultureInfo.InvariantCulture);
        }

        private static string TranslateSharedFormulaColumn(ExcelReferencePoint point, int columnOffset, bool wrap) {
            int targetColumn = point.ColumnAbsolute ? point.Column : WrapSharedFormulaIndex(point.Column + columnOffset, ExcelA1.MaxColumns, wrap);
            return targetColumn <= 0 || targetColumn > ExcelA1.MaxColumns
                ? "#REF!"
                : (point.ColumnAbsolute ? "$" : string.Empty) + ExcelA1.ColumnIndexToLetters(targetColumn);
        }

        private static string TranslateSharedFormulaRow(ExcelReferencePoint point, int rowOffset, bool wrap) {
            int targetRow = point.RowAbsolute ? point.Row : WrapSharedFormulaIndex(point.Row + rowOffset, ExcelA1.MaxRows, wrap);
            return targetRow <= 0 || targetRow > ExcelA1.MaxRows
                ? "#REF!"
                : (point.RowAbsolute ? "$" : string.Empty) + targetRow.ToString(CultureInfo.InvariantCulture);
        }

        private static string MaskFormulaNonLocalReferenceSegments(string formula) {
            char[] masked = formula.ToCharArray();
            foreach (ExcelFormulaReferenceCandidate match in ExcelFormulaReferenceRewriter.FindReferences(formula)) {
                string qualifier = match.Reference.Qualifier ?? string.Empty;
                if (qualifier.IndexOf('[') < 0 && qualifier.IndexOf(']') < 0
                    && (qualifier.IndexOf(':') < 0 || !match.HasSpill
                        && ExcelReference.TryGetThreeDimensionalSheetRange(qualifier, out _, out _))) {
                    continue;
                }

                for (int index = match.Index; index < match.Index + match.Length; index++) {
                    masked[index] = ' ';
                }
            }

            return new string(masked);
        }
    }
}
