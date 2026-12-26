using System.Collections.ObjectModel;
using System.Globalization;

namespace OfficeIMO.Html.Css;

public static partial class HtmlCssMathParser {
    /// <summary>Whether CSS defines a math function of this name that the owned parser implements.</summary>
    internal static bool IsMathFunction(string? value) => value?.ToLowerInvariant() is "calc" or "min" or "max" or "clamp"
        or "round" or "mod" or "rem" or "sin" or "cos" or "tan" or "asin" or "acos" or "atan" or "atan2"
        or "pow" or "sqrt" or "hypot" or "log" or "exp" or "abs" or "sign";

    private static bool IsComparisonFunction(string name) => name is "min" or "max" or "clamp";

    private static bool TryAngleUnit(string? value, out double radiansPerUnit, out string? canonical) {
        canonical = value?.ToLowerInvariant();
        radiansPerUnit = canonical switch {
            "deg" => Math.PI / 180D,
            "grad" => Math.PI / 200D,
            "rad" => 1D,
            "turn" => Math.PI * 2D,
            _ => 0D
        };
        return radiansPerUnit != 0D;
    }

    private sealed partial class Parser {
        private bool TryConstant(out HtmlCssMathExpression? result) {
            string name = (Current.Value ?? string.Empty).ToLowerInvariant();
            double value = name switch {
                "pi" => Math.PI,
                "-pi" => -Math.PI,
                "e" => Math.E,
                "-e" => -Math.E,
                "infinity" => HtmlCssMathResolver.Infinite,
                "-infinity" => -HtmlCssMathResolver.Infinite,
                _ => double.NaN
            };
            if (double.IsNaN(value)) { result = null; return false; }
            _position++;
            result = new HtmlCssMathExpression(HtmlCssMathExpressionKind.Function, HtmlCssNumericType.Number, name, value, functionName: name);
            return true;
        }

        private string? TryRoundingStrategy() {
            if (AtEnd || Current.Kind != HtmlCssTokenKind.Identifier || _position + 1 >= _tokens.Count
                || _tokens[_position + 1].Kind != HtmlCssTokenKind.Comma) return null;
            string strategy = (Current.Value ?? string.Empty).ToLowerInvariant();
            if (strategy is not ("nearest" or "up" or "down" or "to-zero")) return null;
            _position += 2;
            return strategy;
        }

        private bool TryNumericFunction(string name, string? strategy, List<HtmlCssMathExpression> arguments,
            out HtmlCssMathExpression? result) {
            result = null;
            (int minimum, int maximum) = name switch {
                "round" => (1, 2),
                "log" => (1, 2),
                "mod" or "rem" or "atan2" or "pow" => (2, 2),
                "hypot" => (1, int.MaxValue),
                _ => (1, 1)
            };
            if (arguments.Count < minimum || arguments.Count > maximum) return false;
            HtmlCssNumericType type = arguments[0].Type;
            bool angle = arguments[0].IsAngle;
            for (int index = 1; index < arguments.Count; index++) {
                if (arguments[index].IsAngle != angle || !TryAddType(type, arguments[index].Type, out type)) return Incompatible();
            }
            bool number = type == HtmlCssNumericType.Number;
            switch (name) {
                case "round":
                    // Only a number has an implied step.
                    if (arguments.Count == 1 && (!number || angle)) return Incompatible();
                    break;
                case "mod":
                case "rem":
                case "abs":
                case "hypot":
                    break;
                case "sin":
                case "cos":
                case "tan":
                    if (!number) return Incompatible();
                    angle = false;
                    break;
                case "asin":
                case "acos":
                case "atan":
                    if (!number || angle) return Incompatible();
                    angle = true;
                    break;
                case "atan2":
                    type = HtmlCssNumericType.Number;
                    angle = true;
                    break;
                case "sign":
                    type = HtmlCssNumericType.Number;
                    angle = false;
                    break;
                default:
                    if (!number || angle) return Incompatible();
                    break;
            }
            string canonical = name + "(" + (strategy == null ? string.Empty : strategy + ", ")
                + string.Join(", ", arguments.Select(argument => argument.CanonicalText)) + ")";
            result = new HtmlCssMathExpression(HtmlCssMathExpressionKind.Function, type, canonical,
                children: new ReadOnlyCollection<HtmlCssMathExpression>(arguments), isAngle: angle,
                functionName: strategy == null ? name : name + " " + strategy);
            return true;
        }

        private bool Incompatible() {
            FailureStatus = HtmlCssMathParseStatus.IncompatibleTypes;
            return false;
        }
    }
}
