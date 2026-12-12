using OfficeIMO.Excel;
using OfficeIMO.OpenDocument;
using System.Globalization;
using System.Text;

namespace OfficeIMO.Excel.OpenDocument;

public static partial class ExcelOpenDocumentConversionExtensions {
    private static bool TryCreateOdsValidationCondition(
        ExcelDataValidationInspectionInfo validation,
        ExcelDateSystem dateSystem,
        out OdsValidationConditionSyntax? condition) {
        condition = null;
        string type = validation.Type?.Trim() ?? string.Empty;
        if (string.Equals(type, "list", StringComparison.OrdinalIgnoreCase)) {
            if (!TryParseExcelValidationList(validation.Formula1, out IReadOnlyList<string>? values)) return false;
            condition = OdsValidationConditionSyntax.CreateList(values!);
            return true;
        }
        if (string.Equals(type, "custom", StringComparison.OrdinalIgnoreCase)) {
            return TryCreateOdsCustomValidationCondition(validation, out condition);
        }

        OdsValidationValueKind valueKind;
        if (string.Equals(type, "whole", StringComparison.OrdinalIgnoreCase)) valueKind = OdsValidationValueKind.WholeNumber;
        else if (string.Equals(type, "decimal", StringComparison.OrdinalIgnoreCase)) valueKind = OdsValidationValueKind.DecimalNumber;
        else if (string.Equals(type, "textLength", StringComparison.OrdinalIgnoreCase)) valueKind = OdsValidationValueKind.TextLength;
        else if (string.Equals(type, "date", StringComparison.OrdinalIgnoreCase)) valueKind = OdsValidationValueKind.Date;
        else if (string.Equals(type, "time", StringComparison.OrdinalIgnoreCase)) valueKind = OdsValidationValueKind.Time;
        else return false;

        if (!TryMapValidationOperator(validation.Operator, out OdsValidationComparison comparison)) return false;
        bool requiresSecond = comparison == OdsValidationComparison.Between
            || comparison == OdsValidationComparison.NotBetween;
        if (valueKind == OdsValidationValueKind.Date || valueKind == OdsValidationValueKind.Time) {
            string? second = null;
            if (!TryFormatTemporalOperand(validation.Formula1, valueKind, dateSystem, out string? first)
                || (requiresSecond && !TryFormatTemporalOperand(validation.Formula2, valueKind, dateSystem,
                    out second))) return false;
            condition = OdsValidationConditionSyntax.Create(valueKind, comparison, first!, second);
            return true;
        }

        if (!IsInvariantValidationNumber(validation.Formula1, valueKind)
            || (requiresSecond && !IsInvariantValidationNumber(validation.Formula2, valueKind))) return false;
        condition = OdsValidationConditionSyntax.Create(valueKind, comparison, validation.Formula1!,
            requiresSecond ? validation.Formula2 : null);
        return true;
    }

    private static bool TryMapValidationOperator(string? value, out OdsValidationComparison comparison) {
        switch (value?.Trim()) {
            case null:
            case "":
            case "between": comparison = OdsValidationComparison.Between; return true;
            case "notBetween": comparison = OdsValidationComparison.NotBetween; return true;
            case "equal": comparison = OdsValidationComparison.Equal; return true;
            case "notEqual": comparison = OdsValidationComparison.NotEqual; return true;
            case "lessThan": comparison = OdsValidationComparison.LessThan; return true;
            case "lessThanOrEqual": comparison = OdsValidationComparison.LessThanOrEqual; return true;
            case "greaterThan": comparison = OdsValidationComparison.GreaterThan; return true;
            case "greaterThanOrEqual": comparison = OdsValidationComparison.GreaterThanOrEqual; return true;
            default: comparison = default; return false;
        }
    }

    private static OdsValidationMessageType ParseOdsValidationMessageType(string? value) {
        if (string.Equals(value, "warning", StringComparison.OrdinalIgnoreCase)) return OdsValidationMessageType.Warning;
        if (string.Equals(value, "information", StringComparison.OrdinalIgnoreCase)) return OdsValidationMessageType.Information;
        return OdsValidationMessageType.Stop;
    }

    private static bool IsInvariantValidationNumber(string? value, OdsValidationValueKind valueKind) {
        if (string.IsNullOrWhiteSpace(value)) return false;
        if (valueKind == OdsValidationValueKind.WholeNumber || valueKind == OdsValidationValueKind.TextLength) {
            return int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out _);
        }
        return OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out double number)
            && !double.IsNaN(number) && !double.IsInfinity(number);
    }

    private static bool TryParseExcelValidationList(string? formula, out IReadOnlyList<string>? values) {
        values = null;
        string text = formula?.Trim() ?? string.Empty;
        if (text.StartsWith("=", StringComparison.Ordinal)) text = text.Substring(1).TrimStart();
        if (text.Length < 2 || text[0] != '"' || text[text.Length - 1] != '"') return false;
        string body = text.Substring(1, text.Length - 2);
        var result = new List<string>();
        var current = new StringBuilder();
        for (int index = 0; index < body.Length; index++) {
            if (body[index] == '"') {
                if (index + 1 >= body.Length || body[index + 1] != '"') return false;
                current.Append('"');
                index++;
            } else if (body[index] == ',') {
                result.Add(current.ToString());
                current.Clear();
            } else {
                current.Append(body[index]);
            }
        }
        result.Add(current.ToString());
        values = result;
        return true;
    }

    private static bool TryApplyOdsValidation(ExcelSheet sheet, string sourceSheetName,
        string references, OdsValidation validation, IReadOnlyDictionary<string, string> sheetNameMap) {
        // Excel cannot retain a validation formula longer than 255 characters.
        // Leave room for translation without parsing arbitrarily large authored conditions.
        if (validation.Condition.Length > 1024) return false;
        OdsValidationConditionSyntax? condition = validation.ParsedCondition;
        if (condition == null) return false;
        if (condition.ValueKind == OdsValidationValueKind.CustomFormula) {
            return TryApplyOdsCustomValidation(sheet, sourceSheetName, references, validation, condition, sheetNameMap);
        }
        if (condition.ValueKind == OdsValidationValueKind.List) {
            if (condition.ListValues.Any(static item => item.IndexOf(',') >= 0)) return false;
            // Excel counts the separators and doubled quotes, excluding the enclosing quotes.
            long formulaLength = Math.Max(0, condition.ListValues.Count - 1);
            foreach (string item in condition.ListValues) {
                formulaLength += item.Length + item.Count(static character => character == '"');
                if (formulaLength > ExcelSheet.MaximumDataValidationFormulaLength) return false;
            }
            sheet.CreateDataValidationList(references, condition.ListValues, validation.AllowEmptyCell);
            return true;
        }
        if (!TryMapValidationComparison(condition.Comparison, out ExcelDataValidationOperator comparison)) return false;

        switch (condition.ValueKind) {
            case OdsValidationValueKind.WholeNumber:
                if (!int.TryParse(condition.FirstOperand, NumberStyles.Integer, CultureInfo.InvariantCulture, out int wholeFirst)
                    || !TryParseOptionalInteger(condition.SecondOperand, out int? wholeSecond)) return false;
                sheet.CreateDataValidationWholeNumber(references, comparison, wholeFirst, wholeSecond, validation.AllowEmptyCell);
                return true;
            case OdsValidationValueKind.DecimalNumber:
                if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(condition.FirstOperand, NumberStyles.Float, CultureInfo.InvariantCulture, out double decimalFirst)
                    || !TryParseOptionalDouble(condition.SecondOperand, out double? decimalSecond)
                    || double.IsNaN(decimalFirst) || double.IsInfinity(decimalFirst)) return false;
                sheet.CreateDataValidationDecimal(references, comparison, decimalFirst, decimalSecond, validation.AllowEmptyCell);
                return true;
            case OdsValidationValueKind.TextLength:
                if (!int.TryParse(condition.FirstOperand, NumberStyles.Integer, CultureInfo.InvariantCulture, out int lengthFirst)
                    || !TryParseOptionalInteger(condition.SecondOperand, out int? lengthSecond)) return false;
                sheet.CreateDataValidationTextLength(references, comparison, lengthFirst, lengthSecond, validation.AllowEmptyCell);
                return true;
            case OdsValidationValueKind.Date:
                if (!TryParseDateOperand(condition.FirstOperand, out DateTime dateFirst)
                    || !TryParseOptionalDateOperand(condition.SecondOperand, out DateTime? dateSecond)) return false;
                sheet.CreateDataValidationDate(references, comparison, dateFirst, dateSecond, validation.AllowEmptyCell);
                return true;
            case OdsValidationValueKind.Time:
                if (!TryParseTimeOperand(condition.FirstOperand, out TimeSpan timeFirst)
                    || !TryParseOptionalTimeOperand(condition.SecondOperand, out TimeSpan? timeSecond)) return false;
                sheet.CreateDataValidationTime(references, comparison, timeFirst, timeSecond, validation.AllowEmptyCell);
                return true;
            default:
                return false;
        }
    }

    private static void ApplyOdsValidationMessages(ExcelSheet sheet, string address, OdsValidation validation) {
        if (!validation.HasHelpMessage && !validation.HasErrorMessage
            && validation.DisplayList == OdsValidationDisplayList.Unsorted) return;
        sheet.SetDataValidationMessages(address, new ExcelDataValidationMessageOptions {
            PromptTitle = validation.HelpTitle,
            Prompt = validation.HelpText,
            ShowInputMessage = validation.ShowHelpMessage,
            ErrorTitle = validation.ErrorTitle,
            Error = validation.ErrorText,
            ShowErrorMessage = validation.ShowErrorMessage,
            ErrorStyle = validation.ErrorMessageType switch {
                OdsValidationMessageType.Warning => ExcelDataValidationErrorStyle.Warning,
                OdsValidationMessageType.Information => ExcelDataValidationErrorStyle.Information,
                _ => ExcelDataValidationErrorStyle.Stop
            },
            SuppressDropDown = validation.DisplayList == OdsValidationDisplayList.None,
            PreserveShowMessageFlags = true
        });
    }

    private static bool TryMapValidationComparison(
        OdsValidationComparison? comparison,
        out ExcelDataValidationOperator value) {
        switch (comparison) {
            case OdsValidationComparison.Between: value = ExcelDataValidationOperator.Between; return true;
            case OdsValidationComparison.NotBetween: value = ExcelDataValidationOperator.NotBetween; return true;
            case OdsValidationComparison.Equal: value = ExcelDataValidationOperator.Equal; return true;
            case OdsValidationComparison.NotEqual: value = ExcelDataValidationOperator.NotEqual; return true;
            case OdsValidationComparison.LessThan: value = ExcelDataValidationOperator.LessThan; return true;
            case OdsValidationComparison.LessThanOrEqual: value = ExcelDataValidationOperator.LessThanOrEqual; return true;
            case OdsValidationComparison.GreaterThan: value = ExcelDataValidationOperator.GreaterThan; return true;
            case OdsValidationComparison.GreaterThanOrEqual: value = ExcelDataValidationOperator.GreaterThanOrEqual; return true;
            default: value = default; return false;
        }
    }

    private static bool TryParseOptionalInteger(string? text, out int? value) {
        value = null;
        if (text == null) return true;
        if (!int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsed)) return false;
        value = parsed;
        return true;
    }

    private static bool TryParseOptionalDouble(string? text, out double? value) {
        value = null;
        if (text == null) return true;
        if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double parsed)
            || double.IsNaN(parsed) || double.IsInfinity(parsed)) return false;
        value = parsed;
        return true;
    }
}
