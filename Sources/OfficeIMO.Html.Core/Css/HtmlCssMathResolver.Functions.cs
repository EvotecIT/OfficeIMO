namespace OfficeIMO.Html.Css;

public static partial class HtmlCssMathResolver {
    // An infinite calculation takes the largest value of its range. A very large finite stand-in keeps the ordinary
    // arithmetic, and a length made from it becomes the largest supported length.
    internal const double Infinite = 1E200D;
    private const double InfiniteThreshold = 1E100D;
    private const double MaximumLength = 33554400D;

    /// <summary>Resolves a number, or an angle in radians, that needs no layout context.</summary>
    internal static bool TryResolveNumber(HtmlCssMathExpression expression, out double value) {
        value = 0D;
        if (expression.Type != HtmlCssNumericType.Number) return false;
        Evaluation evaluated = Evaluate(expression, new HtmlCssLengthResolutionContext(), default);
        value = evaluated.Value;
        return evaluated.IsResolved && IsFinite(value);
    }

    private static Evaluation EvaluateFunction(
        HtmlCssMathExpression expression,
        HtmlCssLengthResolutionContext context,
        CancellationToken cancellationToken) {
        if (expression.Value is double constant) return Evaluation.Success(constant);
        var values = new double[expression.Children.Count];
        for (int index = 0; index < values.Length; index++) {
            Evaluation value = Evaluate(expression.Children[index], context, cancellationToken);
            if (!value.IsResolved) return value;
            values[index] = value.Value;
        }
        double first = values[0];
        double second = values.Length > 1 ? values[1] : 1D;
        double resolved = expression.FunctionName switch {
            "round" or "round nearest" => Math.Floor(first / Math.Abs(second) + 0.5D) * Math.Abs(second),
            "round up" => Math.Ceiling(first / Math.Abs(second)) * Math.Abs(second),
            "round down" => Math.Floor(first / Math.Abs(second)) * Math.Abs(second),
            "round to-zero" => Math.Truncate(first / second) * second,
            "mod" => first - second * Math.Floor(first / second),
            "rem" => first % second,
            "sin" => Math.Sin(first),
            "cos" => Math.Cos(first),
            "tan" => Math.Tan(first),
            "asin" => Math.Asin(first),
            "acos" => Math.Acos(first),
            "atan" => Math.Atan(first),
            "atan2" => Math.Atan2(first, second),
            "pow" => Math.Pow(first, second),
            "sqrt" => Math.Sqrt(first),
            "hypot" => Hypotenuse(values),
            "log" => values.Length == 1 ? Math.Log(first) : Math.Log(first) / Math.Log(second),
            "exp" => Math.Exp(first),
            "abs" => Math.Abs(first),
            "sign" => first > 0D ? 1D : first < 0D ? -1D : 0D,
            _ => double.NaN
        };
        // Exact multiples of a step or a quarter turn should not carry binary noise such as 1.2E-16.
        if (Math.Abs(resolved) < 1E-14D && expression.FunctionName is "sin" or "cos" or "tan" or "mod" or "rem") resolved = 0D;
        return IsFinite(resolved) ? Evaluation.Success(resolved) : Evaluation.Fail(HtmlCssLengthResolutionStatus.NonFiniteValue);
    }

    private static double Hypotenuse(double[] values) {
        double largest = values.Max(Math.Abs);
        if (largest == 0D) return 0D;
        double sum = 0D;
        foreach (double value in values) sum += value / largest * (value / largest);
        return largest * Math.Sqrt(sum);
    }
}
