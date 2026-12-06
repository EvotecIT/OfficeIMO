using System.Globalization;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private bool TryEvaluateCompoundGrowth(string function, string arguments, out double result, out FormulaArgumentValue error) {
            result = 0;
            error = default;
            var tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            int arity = function is "RRI" or "PDURATION" ? 3 : 2;
            if (tokens.Count != arity) return false;
            if (function == "FVSCHEDULE") return TryEvaluateFutureValueSchedule(tokens[0], tokens[1], out result, out error);

            bool allowsLogical = function is "RRI" or "PDURATION";
            Span<double> numbers = stackalloc double[3];
            FormulaArgumentValue inputError = default;
            for (int i = 0; i < tokens.Count; i++) {
                if (!TryResolveCompoundOperand(tokens[i], allowText: i > 0 || function == "RRI", allowsLogical,
                        out double operand, out var operandError)) return false;
                numbers[i] = operand;
                if (!inputError.IsError) {
                    inputError = !allowsLogical && string.IsNullOrWhiteSpace(tokens[i])
                        ? FormulaArgumentValue.Error("#N/A") : operandError;
                }
            }
            if (_formulaEvaluationDepthFrames is { Count: > 0 } && _formulaEvaluationDepthFrames.Peek().UsedUnevaluatedFormulaCache)
                return false;
            error = inputError;
            if (error.IsError) return false;

            if (function == "RRI") {
                double periods = numbers[0], present = numbers[1], future = numbers[2];
                if (periods <= 0 || present == 0 || (future != 0 && Math.Sign(present) != Math.Sign(future)))
                    return CompoundGrowthError("#NUM!", out error);
                result = Math.Pow(future / present, 1 / periods) - 1;
            } else if (function == "PDURATION") {
                double rate = numbers[0], present = numbers[1], future = numbers[2];
                if (rate <= 0 || present <= 0 || future <= 0) return CompoundGrowthError("#NUM!", out error);
                double denominator = Math.Log(1 + rate);
                if (denominator == 0) return CompoundGrowthError("#DIV/0!", out error);
                result = (Math.Log(future) - Math.Log(present)) / denominator;
            } else {
                double rate = numbers[0], periods = Math.Truncate(numbers[1]);
                if (rate <= 0 || periods < 1) return CompoundGrowthError("#NUM!", out error);
                result = function == "EFFECT"
                    ? Math.Pow(1 + rate / periods, periods) - 1
                    : (Math.Pow(1 + rate, 1 / periods) - 1) * periods;
            }
            return IsFinite(result) || CompoundGrowthError("#NUM!", out error);
        }

        private bool TryEvaluateFutureValueSchedule(string principal, string schedule, out double result, out FormulaArgumentValue error) {
            result = 0;
            error = default;
            if (!TryResolveCompoundOperand(principal, allowText: true, allowLogical: false, out double present, out var principalError))
                return false;
            if (string.IsNullOrWhiteSpace(schedule)) return CompoundGrowthError("#N/A", out error);
            if (!TryEvaluateArrayValue(schedule, 0, out FormulaArrayValue rates, preserveScalarValue: true)
                || (_formulaEvaluationDepthFrames is { Count: > 0 } && _formulaEvaluationDepthFrames.Peek().UsedUnevaluatedFormulaCache))
                return false;

            FormulaArgumentValue inputError = string.IsNullOrWhiteSpace(principal) ? FormulaArgumentValue.Error("#N/A") : principalError;
            double future = present;
            foreach (FormulaArgumentValue rate in rates.Values) {
                if (rate.IsUnresolvedFormula || rate.IsUnevaluatedFormulaCache) return false;
                if (rate.IsError || rate.IsBoolean || (rate.HasValue && !rate.IsNumericAggregateValue)) {
                    if (!inputError.IsError) inputError = rate.IsError ? rate : FormulaArgumentValue.Error("#VALUE!");
                } else if (rate.Number.HasValue) {
                    future *= 1 + rate.Number.Value;
                }
            }
            error = inputError;
            if (error.IsError) return false;

            // Excel's saved FVSCHEDULE result for an overflowing balance is zero.
            result = IsFinite(future) ? future : 0;
            return true;
        }

        private bool TryResolveCompoundOperand(string token, bool allowText, bool allowLogical,
            out double result, out FormulaArgumentValue error) {
            result = 0;
            error = default;
            if (string.IsNullOrWhiteSpace(token)) return true;
            if (!TryResolveFormulaArgument(token, out FormulaArgumentValue operand) || operand.IsUnresolvedFormula
                || operand.IsUnevaluatedFormulaCache
                || (_formulaEvaluationDepthFrames is { Count: > 0 } && _formulaEvaluationDepthFrames.Peek().UsedUnevaluatedFormulaCache))
                return false;
            if (operand.IsError) {
                error = operand;
            } else if (operand.Number.HasValue && operand.SourceCellKind != ExcelCellDataKind.Text) {
                if (operand.IsBoolean && !allowLogical) error = FormulaArgumentValue.Error("#VALUE!");
                else result = operand.Number.Value;
            } else if (operand.HasValue && (!allowText
                || !OfficeRoundTripText.TryParse(operand.Text, NumberStyles.Float, CultureInfo.CurrentCulture, out result)
                || !IsFinite(result))) {
                error = FormulaArgumentValue.Error("#VALUE!");
            }
            return true;
        }

        private static bool CompoundGrowthError(string code, out FormulaArgumentValue error) {
            error = FormulaArgumentValue.Error(code);
            return false;
        }
    }
}
