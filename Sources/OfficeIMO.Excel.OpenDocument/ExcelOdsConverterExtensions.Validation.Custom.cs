using OfficeIMO.Excel;
using OfficeIMO.OpenDocument;
using OfficeIMO.Spreadsheet;
using System.Globalization;

namespace OfficeIMO.Excel.OpenDocument;

public static partial class ExcelOdsConverterExtensions {
    /// <summary>Translates a formula of a rule, or returns null when ODF has no form of it or its relative references have no single origin.</summary>
    private static string? TranslateExcelValidationFormula(ExcelDataValidation validation, string? formula, Func<string, string> finishFormula) {
        if (string.IsNullOrWhiteSpace(formula)) return null;
        var translation = SpreadsheetAddressConverter.ExcelFormulaToOpenFormula(finishFormula(formula!.Trim().TrimStart('=')));
        if (!translation.IsSuccessful) return null;
        string expression = translation.Formula.Substring(translation.Formula.IndexOf('=') + 1);
        return (validation.Ranges.Count == 1 || expression.IndexOf('[') < 0 || !HasRelativeReference(expression))
            && !HasShortYear(expression) && OdsFormulaGrammar.IsExpression(expression) ? expression : null;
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

    private static bool TryFormatExcelValidationBaseCell(string rangeText, string sheetName,
        out string? baseCellAddress) {
        baseCellAddress = null;
        if (!SpreadsheetRangeReference.TryParse(rangeText, SpreadsheetAddressDialect.ExcelA1,
                out SpreadsheetRangeReference? range)
            || !range!.Start.IsCell || range.Start.SheetName != null
            || range.End != null && (!range.End.IsCell || range.End.SheetName != null
                || range.End.Row < range.Start.Row || range.End.Column < range.Start.Column)) return false;

        string a1 = SpreadsheetAddressConverter.ToA1(checked((int)range.Start.Row!.Value),
            range.Start.Column!.Value);
        int rowOffset = 0;
        while (rowOffset < a1.Length && !char.IsDigit(a1[rowOffset])) rowOffset++;
        string escapedSheet = sheetName.Replace("'", "''");
        baseCellAddress = "$'" + escapedSheet + "'.$" + a1.Substring(0, rowOffset) + "$"
            + a1.Substring(rowOffset);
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
        string range = references;
        if (HasRelativeReference(first) || second != null && HasRelativeReference(second)) {
            // Excel counts from the first cell of the range, so the rule needs one range that starts at the cell ODF counts from.
            if (!SpreadsheetRangeReference.TryParse(validation.BaseCellAddress, SpreadsheetAddressDialect.OpenDocument, out SpreadsheetRangeReference? baseCell)
                || baseCell!.End != null || !baseCell.Start.IsCell
                || !string.Equals(baseCell.Start.SheetName, sourceSheetName, StringComparison.Ordinal)
                || !TryGetRectangularValidationRange(references, baseCell.Start, out string? rectangle)) return false;
            range = rectangle!;
        }
        ExcelDataValidationOperator? comparison = null;
        if (condition.Comparison != null) {
            if (!TryMapValidationComparison(condition.Comparison, out ExcelDataValidationOperator mapped)) return false;
            comparison = mapped;
        }
        string? formula1 = Translate(first), formula2 = second == null ? null : Translate(second);
        if (formula1 == null || second != null && formula2 == null) return false;
        sheet.AddFormulaDataValidation(range, condition.ValueKind switch {
            OdsValidationValueKind.List => ExcelDataValidationType.List,
            OdsValidationValueKind.WholeNumber => ExcelDataValidationType.Whole,
            OdsValidationValueKind.DecimalNumber => ExcelDataValidationType.Decimal,
            OdsValidationValueKind.Date => ExcelDataValidationType.Date,
            OdsValidationValueKind.Time => ExcelDataValidationType.Time,
            OdsValidationValueKind.TextLength => ExcelDataValidationType.TextLength,
            _ => ExcelDataValidationType.Custom
        }, comparison, formula1, formula2, validation.AllowEmptyCell);
        return true;

        string? Translate(string expression) => !HasShortYear(expression) && TranslateConditionalFormula(expression, finishFormula) is { Length: <= ExcelSheet.MaxDataValidationFormulaLength } formula ? formula : null;
    }

    // A constant that the kind cannot hold is no formula either.
    private static bool IsConstantOperand(string operand) =>
        IsInvariantValidationNumber(operand, OdsValidationValueKind.DecimalNumber) || IsTemporalConstant(operand, ';');

    private static bool HoldsConstant(OdsValidationValueKind kind, string operand) => kind switch {
        OdsValidationValueKind.Date => TryParseDateOperand(operand, out _),
        OdsValidationValueKind.Time => TryParseTimeOperand(operand, out _),
        _ => IsInvariantValidationNumber(operand, kind)
    };

    private static bool TryGetRectangularValidationRange(string references, SpreadsheetCellReference baseCell,
        out string? range) {
        range = null;
        string[] addresses = references.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
        if (addresses.Length == 0) return false;
        // The areas come from different cells, so they never overlap.
        long cells = 0;
        long minRow = long.MaxValue, maxRow = 0;
        int minColumn = int.MaxValue, maxColumn = 0;
        foreach (string address in addresses) {
            if (!SpreadsheetRangeReference.TryParse(address, SpreadsheetAddressDialect.ExcelA1,
                    out SpreadsheetRangeReference? parsed)
                || !parsed!.Start.IsCell || parsed.Start.SheetName != null || parsed.End is { IsCell: false }) return false;
            SpreadsheetCellReference end = parsed.End ?? parsed.Start;
            long row = parsed.Start.Row!.Value;
            int column = parsed.Start.Column!.Value;
            cells += (end.Row!.Value - row + 1L) * (end.Column!.Value - column + 1L);
            minRow = Math.Min(minRow, row);
            maxRow = Math.Max(maxRow, end.Row.Value);
            minColumn = Math.Min(minColumn, column);
            maxColumn = Math.Max(maxColumn, end.Column.Value);
        }
        if (baseCell.Row != minRow || baseCell.Column != minColumn
            || (maxRow - minRow + 1L) * (maxColumn - minColumn + 1L) != cells) return false;
        string first = SpreadsheetAddressConverter.ToA1(checked((int)minRow), minColumn);
        string last = SpreadsheetAddressConverter.ToA1(checked((int)maxRow), maxColumn);
        range = first == last ? first : first + ":" + last;
        return true;
    }

}
