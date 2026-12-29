using OfficeIMO.Excel;
using OfficeIMO.OpenDocument;
using OfficeIMO.Spreadsheet;
using System.Globalization;

namespace OfficeIMO.Excel.OpenDocument;

public static partial class ExcelOdsConverterExtensions {
    /// <summary>Translates a formula of a rule, or returns null when ODF has no form of it.</summary>
    private static string? TranslateExcelValidationFormula(string? formula, Func<string, string> finishFormula) {
        if (string.IsNullOrWhiteSpace(formula)) return null;
        var translation = SpreadsheetAddressConverter.ExcelFormulaToOpenFormula(finishFormula(formula!.Trim().TrimStart('=')));
        if (!translation.IsSuccessful) return null;
        string expression = translation.Formula.Substring(translation.Formula.IndexOf('=') + 1);
        return !HasShortYear(expression) && OdsFormulaGrammar.IsExpression(expression) ? expression : null;
    }

    /// <summary>Whether a formula has a date with a constant year before 1900, to which Excel adds 1900 and OpenDocument does not.</summary>
    private static bool HasShortYear(string expression) {
        return expression.IndexOf("DATE", StringComparison.OrdinalIgnoreCase) >= 0
            && IsShort(SpreadsheetFormulaSyntaxTree.Parse("of:=" + expression, SpreadsheetFormulaDialect.OpenFormula).Root);

        static bool IsShort(SpreadsheetFormulaSyntaxNode node) =>
            string.Equals(node.Name, "DATE", StringComparison.OrdinalIgnoreCase)
                && decimal.TryParse(node.Text.Substring(node.Text.IndexOf('(') + 1).Split(';')[0], NumberStyles.Float, CultureInfo.InvariantCulture, out decimal year) && year < 1900M
            || node.Children.Any(IsShort);
    }

    private static bool HasRelativeReference(string expression) {
        return IsRelative(SpreadsheetFormulaSyntaxTree.Parse("of:=" + expression, SpreadsheetFormulaDialect.OpenFormula).Root);

        static bool IsRelative(SpreadsheetFormulaSyntaxNode node) =>
            node.Reference is { } reference && (Moves(reference.Start) || reference.End is { } end && Moves(end)) || node.Children.Any(IsRelative);
        static bool Moves(SpreadsheetCellReference cell) => cell.Row.HasValue && !cell.IsRowAbsolute || cell.Column.HasValue && !cell.IsColumnAbsolute;
    }

    private static bool TryFormatExcelValidationBaseCell(string references, string sheetName, out string? baseCellAddress) {
        baseCellAddress = null;
        if (!ExcelSheet.TryGetRuleOrigin(references, out var origin)) return false;
        baseCellAddress = "$'" + sheetName.Replace("'", "''") + "'.$" + ExcelA1.ColumnIndexToLetters(origin.Column) + "$"
            + origin.Row.ToString(CultureInfo.InvariantCulture);
        return true;
    }

    /// <summary>Adds a rule whose operands are formulas. Returns null when they are constants, which have their own form in Excel.</summary>
    private static bool? TryApplyOdsFormulaValidation(ExcelSheet sheet, string sourceSheetName,
        string references, OdsValidation validation, OdsValidationConditionSyntax condition, Func<string, string> finishFormula) {
        string? first = condition.FirstOperand, second = condition.SecondOperand;
        if (first == null) return null;
        if (condition.ValueKind is not (OdsValidationValueKind.CustomFormula or OdsValidationValueKind.List)) {
            bool firstIsConstant = IsConstantOperand(first), secondIsConstant = second != null && IsConstantOperand(second);
            if (firstIsConstant && (second == null || secondIsConstant)) return null;
            // A constant beside a formula has to be one that both formats read alike as well.
            if (firstIsConstant && !HoldsConstant(condition.ValueKind, first) || secondIsConstant && !HoldsConstant(condition.ValueKind, second!)) return false;
        }
        // Excel counts from the origin of the rule, ODF from a cell that the rule states.
        (int Row, int Column) origin = default, stated = default;
        if (HasRelativeReference(first) || second != null && HasRelativeReference(second)) {
            if (!SpreadsheetRangeReference.TryParse(validation.BaseCellAddress, SpreadsheetAddressDialect.OpenDocument, out SpreadsheetRangeReference? baseCell)
                || baseCell!.End != null || !baseCell.Start.IsCell || baseCell.Start.Row > ExcelA1.MaxRows || baseCell.Start.Column > ExcelA1.MaxColumns
                || !string.Equals(baseCell.Start.SheetName, sourceSheetName, StringComparison.Ordinal)
                || !ExcelSheet.TryGetRuleOrigin(references, out origin)) return false;
            stated = ((int)baseCell.Start.Row!.Value, baseCell.Start.Column!.Value);
        }
        ExcelDataValidationOperator? comparison = null;
        if (condition.Comparison != null) {
            if (!TryMapValidationComparison(condition.Comparison, out ExcelDataValidationOperator mapped)) return false;
            comparison = mapped;
        }
        string? formula1 = Translate(first), formula2 = second == null ? null : Translate(second);
        if (formula1 == null || second != null && formula2 == null) return false;
        sheet.AddFormulaDataValidation(MergeRectangle(references), condition.ValueKind switch {
            OdsValidationValueKind.List => ExcelDataValidationType.List,
            OdsValidationValueKind.WholeNumber => ExcelDataValidationType.Whole,
            OdsValidationValueKind.DecimalNumber => ExcelDataValidationType.Decimal,
            OdsValidationValueKind.Date => ExcelDataValidationType.Date,
            OdsValidationValueKind.Time => ExcelDataValidationType.Time,
            OdsValidationValueKind.TextLength => ExcelDataValidationType.TextLength,
            _ => ExcelDataValidationType.Custom
        }, comparison, formula1, formula2, validation.AllowEmptyCell);
        return true;

        string? Translate(string expression) => !HasShortYear(expression) && TranslateConditionalFormula(expression, finishFormula) is { } formula
            && sheet.RebaseRuleFormula(formula, stated, origin) is { Length: <= ExcelSheet.MaxDataValidationFormulaLength } result ? result : null;
    }

    // A constant that the kind cannot hold is no formula either.
    private static bool IsConstantOperand(string operand) =>
        IsInvariantValidationNumber(operand, OdsValidationValueKind.DecimalNumber) || IsTemporalConstant(operand, ';');

    private static bool HoldsConstant(OdsValidationValueKind kind, string operand) => kind switch {
        OdsValidationValueKind.Date => TryParseDateOperand(operand, out _),
        OdsValidationValueKind.Time => TryParseTimeOperand(operand, out _),
        _ => IsInvariantValidationNumber(operand, kind)
    };

    /// <summary>Gives one range when the areas fill a rectangle, or the areas as they are.</summary>
    private static string MergeRectangle(string references) {
        long cells = 0;
        int firstRow = int.MaxValue, firstColumn = int.MaxValue, lastRow = 0, lastColumn = 0;
        // The areas come from different cells, so they never overlap.
        foreach (string address in references.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries)) {
            if (!ExcelA1.TryParseRange(address, out int row, out int column, out int endRow, out int endColumn)) {
                if (!ExcelA1.TryParseCellReferenceFast(address, out row, out column)) return references;
                (endRow, endColumn) = (row, column);
            }
            cells += (endRow - row + 1L) * (endColumn - column + 1L);
            (firstRow, firstColumn) = (Math.Min(firstRow, row), Math.Min(firstColumn, column));
            (lastRow, lastColumn) = (Math.Max(lastRow, endRow), Math.Max(lastColumn, endColumn));
        }
        return cells > 0 && cells == (lastRow - firstRow + 1L) * (lastColumn - firstColumn + 1L) ? FormatArea(firstRow, firstColumn, lastRow, lastColumn) : references;
    }
}
