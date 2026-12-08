namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private static bool IsSampleStatisticFunction(string function) => function is "KURT" or "SKEW" or "SKEW.P"
            or "STDEVA" or "STDEVPA" or "VARA" or "VARPA" or "TRIMMEAN" or "PERMUT" or "PERMUTATIONA"
            or "BINOM.DIST.RANGE" or "BINOM.INV" or "CRITBINOM" or "HYPGEOM.DIST" or "HYPGEOMDIST"
            or "NEGBINOM.DIST" or "NEGBINOMDIST" or "CHISQ.TEST" or "CHITEST" or "F.TEST" or "FTEST"
            or "T.TEST" or "TTEST" or "Z.TEST" or "ZTEST";

        private bool TryEvaluateSampleStatistic(string function, string arguments, out FormulaArgumentValue result) {
            result = default;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            if (tokens.Count == 0) return false;
            switch (function) {
                case "KURT":
                case "SKEW":
                case "SKEW.P":
                case "STDEVA":
                case "STDEVPA":
                case "VARA":
                case "VARPA":
                    return TryEvaluateMomentStatistic(function, tokens, out result);
                case "TRIMMEAN":
                    return TryEvaluateTrimmedMean(tokens, out result);
                case "CHISQ.TEST":
                case "CHITEST":
                    return TryEvaluateChiSquareTest(tokens, out result);
                case "F.TEST":
                case "FTEST":
                case "T.TEST":
                case "TTEST":
                case "Z.TEST":
                case "ZTEST":
                    return TryEvaluateSampleTest(function, tokens, out result);
            }

            int count = function switch {
                "BINOM.DIST.RANGE" => tokens.Count is 3 or 4 ? tokens.Count : -1,
                "HYPGEOM.DIST" => 5,
                "HYPGEOMDIST" or "NEGBINOM.DIST" => 4,
                "NEGBINOMDIST" or "BINOM.INV" or "CRITBINOM" => 3,
                _ => 2
            };
            if (tokens.Count != count) return false;
            bool hasCumulative = function is "HYPGEOM.DIST" or "NEGBINOM.DIST";
            var numbers = new double[count];
            for (int index = 0; index < count - (hasCumulative ? 1 : 0); index++) {
                if (!TryFinancialScalar(tokens[index], out numbers[index], out result, allowBoolean: false)) return false;
                if (result.IsError) return true;
            }
            bool cumulative = false;
            if (hasCumulative && (!TryReadDistributionCumulative(tokens[count - 1], out cumulative, out result) || result.IsError))
                return result.IsError;
            double value = EvaluateDiscreteStatistic(function, numbers, cumulative);
            result = IsFinite(value) ? FormulaArgumentValue.FromNumber(value) : FormulaArgumentValue.Error("#NUM!");
            return true;
        }

        private static double EvaluateDiscreteStatistic(string function, double[] numbers, bool cumulative) {
            switch (function) {
                case "PERMUT": {
                    double n = Math.Truncate(numbers[0]), k = Math.Truncate(numbers[1]);
                    if (n < 0 || k < 0 || n < k) return double.NaN;
                    // Count the factors with an integer so a huge n, where n - 1 rounds to n, still ends the loop.
                    double product = 1;
                    for (long index = 0; index < k && IsFinite(product); index++) product *= n - index;
                    return product;
                }
                case "PERMUTATIONA": {
                    double n = Math.Truncate(numbers[0]), k = Math.Truncate(numbers[1]);
                    return n < 0 || k < 0 ? double.NaN : Math.Pow(n, k);
                }
                case "BINOM.DIST.RANGE": {
                    double trials = Math.Truncate(numbers[0]), probability = numbers[1], first = Math.Truncate(numbers[2]);
                    double last = numbers.Length == 4 ? Math.Truncate(numbers[3]) : first;
                    if (trials < 0 || probability < 0 || probability > 1 || first < 0 || first > trials || last < first || last > trials)
                        return double.NaN;
                    if (last - first > 1e7) return double.NaN;
                    // Past 2^53 consecutive success counts are no longer distinct doubles.
                    if (last != first && last > 9007199254740992d) return double.NaN;
                    double sum = 0;
                    long count = (long)(last - first);
                    for (long step = 0; step <= count; step++)
                        sum += ExcelFormulaDistributions.BinomialMass(first + step, trials, probability);
                    return Math.Min(1, sum);
                }
                case "BINOM.INV":
                case "CRITBINOM": {
                    double trials = Math.Truncate(numbers[0]), probability = numbers[1], alpha = numbers[2];
                    if (trials < 0 || probability <= 0 || probability >= 1 || alpha <= 0 || alpha >= 1 || trials > 1e7) return double.NaN;
                    double cumulativeMass = 0;
                    for (double successes = 0; successes <= trials; successes++) {
                        cumulativeMass += ExcelFormulaDistributions.BinomialMass(successes, trials, probability);
                        if (cumulativeMass >= alpha) return successes;
                    }
                    return trials;
                }
                case "HYPGEOM.DIST":
                case "HYPGEOMDIST": {
                    double successes = Math.Truncate(numbers[0]), sample = Math.Truncate(numbers[1]);
                    double populationSuccesses = Math.Truncate(numbers[2]), population = Math.Truncate(numbers[3]);
                    if (successes < 0 || sample <= 0 || populationSuccesses <= 0 || population <= 0
                        || sample > population || populationSuccesses > population) return double.NaN;
                    double lowest = Math.Max(0, sample - population + populationSuccesses);
                    if (successes < lowest) return double.NaN;
                    if (successes > Math.Min(sample, populationSuccesses)) return cumulative ? 1 : 0;
                    if (!cumulative) return HypergeometricMass(successes, sample, populationSuccesses, population);
                    double sum = 0;
                    for (double value = lowest; value <= successes; value++)
                        sum += HypergeometricMass(value, sample, populationSuccesses, population);
                    return Math.Min(1, sum);
                }
                default: {
                    double failures = Math.Truncate(numbers[0]), successes = Math.Truncate(numbers[1]), probability = numbers[2];
                    if (failures < 0 || successes < 1 || probability <= 0 || probability >= 1) return double.NaN;
                    if (cumulative) return ExcelFormulaDistributions.RegularizedBeta(probability, successes, failures + 1);
                    double logCoefficient = ExcelFormulaDistributions.LogGamma(failures + successes)
                        - ExcelFormulaDistributions.LogGamma(successes) - ExcelFormulaDistributions.LogGamma(failures + 1);
                    return Math.Exp(logCoefficient + successes * Math.Log(probability)
                        + failures * ExcelFormulaDistributions.LogOnePlus(-probability));
                }
            }
        }

        private static double HypergeometricMass(double successes, double sample, double populationSuccesses, double population) =>
            Math.Exp(LogCombination(populationSuccesses, successes) + LogCombination(population - populationSuccesses, sample - successes)
                - LogCombination(population, sample));

        private static double LogCombination(double n, double k) {
            if (k < 0 || k > n) return double.NegativeInfinity;
            if (k == 0 || k == n) return 0;
            return ExcelFormulaDistributions.LogGamma(n + 1) - ExcelFormulaDistributions.LogGamma(k + 1)
                - ExcelFormulaDistributions.LogGamma(n - k + 1);
        }

        private bool TryEvaluateMomentStatistic(string function, IReadOnlyList<string> tokens, out FormulaArgumentValue result) {
            result = default;
            bool allValues = function is "STDEVA" or "STDEVPA" or "VARA" or "VARPA";
            if (!TryCollectSampleNumbers(tokens, allValues, out List<double> numbers, out result)) return false;
            if (result.IsError) return true;
            int n = numbers.Count;
            int minimum = function switch { "KURT" => 4, "SKEW" => 3, "STDEVA" or "VARA" => 2, _ => 1 };
            if (n < minimum) { result = FormulaArgumentValue.Error("#DIV/0!"); return true; }
            double mean = 0;
            foreach (double number in numbers) mean += number;
            mean /= n;
            double squares = 0, cubes = 0, fourths = 0;
            foreach (double number in numbers) {
                double delta = number - mean, square = delta * delta;
                squares += square;
                cubes += square * delta;
                fourths += square * square;
            }
            double value;
            switch (function) {
                case "VARA":
                case "VARPA":
                case "STDEVA":
                case "STDEVPA":
                    value = squares / (function is "VARA" or "STDEVA" ? n - 1 : n);
                    if (function is "STDEVA" or "STDEVPA") value = Math.Sqrt(value);
                    break;
                case "SKEW.P": {
                    double variance = squares / n;
                    if (variance == 0) { result = FormulaArgumentValue.Error("#DIV/0!"); return true; }
                    value = cubes / n / (variance * Math.Sqrt(variance));
                    break;
                }
                default: {
                    double variance = squares / (n - 1);
                    if (variance == 0) { result = FormulaArgumentValue.Error("#DIV/0!"); return true; }
                    if (function == "SKEW") {
                        value = n * cubes / ((n - 1d) * (n - 2d) * variance * Math.Sqrt(variance));
                    } else {
                        double scaled = fourths / (variance * variance);
                        value = n * (n + 1d) * scaled / ((n - 1d) * (n - 2d) * (n - 3d)) - 3d * (n - 1d) * (n - 1d) / ((n - 2d) * (n - 3d));
                    }
                    break;
                }
            }
            result = IsFinite(value) ? FormulaArgumentValue.FromNumber(value) : FormulaArgumentValue.Error("#NUM!");
            return true;
        }

        private bool TryEvaluateTrimmedMean(IReadOnlyList<string> tokens, out FormulaArgumentValue result) {
            result = default;
            if (tokens.Count != 2) return false;
            if (!TryCollectSampleNumbers(new[] { tokens[0] }, false, out List<double> numbers, out result, referencesOnly: true)) return false;
            if (result.IsError) return true;
            if (!TryFinancialScalar(tokens[1], out double percent, out result, allowBoolean: false)) return false;
            if (result.IsError) return true;
            if (numbers.Count == 0 || percent < 0 || percent >= 1) { result = FormulaArgumentValue.Error("#NUM!"); return true; }
            // The excluded count is rounded down to an even number and split between both ends.
            int excluded = (int)Math.Floor(numbers.Count * percent / 2);
            numbers.Sort();
            double sum = 0;
            for (int index = excluded; index < numbers.Count - excluded; index++) sum += numbers[index];
            result = FormulaArgumentValue.FromNumber(sum / (numbers.Count - 2 * excluded));
            return true;
        }

        private bool TryEvaluateChiSquareTest(IReadOnlyList<string> tokens, out FormulaArgumentValue result) {
            result = default;
            if (tokens.Count != 2
                || !TryEvaluateArrayValue(tokens[0], 0, out FormulaArrayValue actual, preserveScalarValue: true)
                || !TryEvaluateArrayValue(tokens[1], 0, out FormulaArrayValue expected, preserveScalarValue: true)) return false;
            if (actual.Rows != expected.Rows || actual.Columns != expected.Columns || actual.Values.Length == 1) {
                result = FormulaArgumentValue.Error("#N/A");
                return true;
            }
            double statistic = 0;
            for (int index = 0; index < actual.Values.Length; index++) {
                FormulaArgumentValue observed = actual.Values[index], estimate = expected.Values[index];
                if (observed.IsUnresolvedFormula || estimate.IsUnresolvedFormula || observed.IsUnevaluatedFormulaCache
                    || estimate.IsUnevaluatedFormulaCache) return false;
                if (observed.IsError) { result = observed; return true; }
                if (estimate.IsError) { result = estimate; return true; }
                if (!IsStatisticalNumber(observed) || !IsStatisticalNumber(estimate)) continue;
                double e = estimate.Number!.Value;
                if (e == 0) { result = FormulaArgumentValue.Error("#DIV/0!"); return true; }
                double difference = observed.Number!.Value - e;
                statistic += difference * difference / e;
            }
            int degrees = actual.Rows > 1 && actual.Columns > 1 ? (actual.Rows - 1) * (actual.Columns - 1) : actual.Values.Length - 1;
            double value;
            try {
                value = ExcelFormulaDistributions.ChiSquaredUpper(statistic, degrees);
            } catch (ExcelFormulaDistributions.NonConvergenceException) {
                return false;
            }
            result = IsFinite(value) ? FormulaArgumentValue.FromNumber(value) : FormulaArgumentValue.Error("#NUM!");
            return true;
        }

        private bool TryEvaluateSampleTest(string function, IReadOnlyList<string> tokens, out FormulaArgumentValue result) {
            result = default;
            bool fTest = function is "F.TEST" or "FTEST", zTest = function is "Z.TEST" or "ZTEST";
            if (fTest ? tokens.Count != 2 : zTest ? tokens.Count is < 2 or > 3 : tokens.Count != 4) return false;
            if (!TryEvaluateArrayValue(tokens[0], 0, out FormulaArrayValue first, preserveScalarValue: true)) return false;
            FormulaArrayValue? second = null;
            if (!zTest && !TryEvaluateArrayValue(tokens[1], 0, out second, preserveScalarValue: true)) return false;
            foreach (FormulaArgumentValue value in second == null ? first.Values : first.Values.Concat(second.Values)) {
                if (value.IsUnresolvedFormula || value.IsUnevaluatedFormulaCache) return false;
                if (value.IsError) { result = value; return true; }
            }

            double value1;
            try {
                if (zTest) {
                    if (!TryFinancialScalar(tokens[1], out double x, out result, allowBoolean: false)) return false;
                    if (result.IsError) return true;
                    double sigma = 0;
                    bool hasSigma = tokens.Count == 3 && !string.IsNullOrWhiteSpace(tokens[2]);
                    if (hasSigma && (!TryFinancialScalar(tokens[2], out sigma, out result, allowBoolean: false) || result.IsError)) return result.IsError;
                    List<double> sample = NumericSample(first.Values);
                    if (sample.Count == 0) { result = FormulaArgumentValue.Error("#N/A"); return true; }
                    if (hasSigma && sigma <= 0) { result = FormulaArgumentValue.Error("#NUM!"); return true; }
                    if (!hasSigma) {
                        if (sample.Count < 2) { result = FormulaArgumentValue.Error("#DIV/0!"); return true; }
                        sigma = Math.Sqrt(CalculateVariance(sample, sample: true));
                        if (sigma == 0) { result = FormulaArgumentValue.Error("#DIV/0!"); return true; }
                    }
                    double mean = sample.Average();
                    value1 = 1 - ExcelFormulaDistributions.NormalCumulative((mean - x) / (sigma / Math.Sqrt(sample.Count)));
                } else if (fTest) {
                    List<double> left = NumericSample(first.Values), right = NumericSample(second!.Values);
                    if (left.Count < 2 || right.Count < 2) { result = FormulaArgumentValue.Error("#DIV/0!"); return true; }
                    double leftVariance = CalculateVariance(left, sample: true), rightVariance = CalculateVariance(right, sample: true);
                    if (leftVariance == 0 || rightVariance == 0) { result = FormulaArgumentValue.Error("#DIV/0!"); return true; }
                    double ratio = leftVariance / rightVariance;
                    double lower = ExcelFormulaDistributions.FDistribution(ratio, left.Count - 1, right.Count - 1, true, false);
                    value1 = 2 * Math.Min(lower, 1 - lower);
                } else {
                    if (!TryFinancialScalar(tokens[2], out double tails, out result, allowBoolean: false)) return false;
                    if (result.IsError) return true;
                    if (!TryFinancialScalar(tokens[3], out double kind, out result, allowBoolean: false)) return false;
                    if (result.IsError) return true;
                    tails = Math.Truncate(tails);
                    kind = Math.Truncate(kind);
                    if (tails is not (1 or 2) || kind is not (1 or 2 or 3)) { result = FormulaArgumentValue.Error("#NUM!"); return true; }
                    if (!TryCalculateStudentTest((int)kind, first, second!, out double t, out double degrees, out result)) return true;
                    value1 = tails * ExcelFormulaDistributions.StudentTail(Math.Abs(t), degrees);
                }
            } catch (ExcelFormulaDistributions.NonConvergenceException) {
                return false;
            }
            result = IsFinite(value1) ? FormulaArgumentValue.FromNumber(value1) : FormulaArgumentValue.Error("#NUM!");
            return true;
        }

        private static bool TryCalculateStudentTest(int kind, FormulaArrayValue first, FormulaArrayValue second,
            out double t, out double degrees, out FormulaArgumentValue error) {
            t = degrees = 0;
            error = default;
            if (kind == 1) {
                if (first.Values.Length != second.Values.Length) { error = FormulaArgumentValue.Error("#N/A"); return false; }
                var differences = new List<double>(first.Values.Length);
                for (int index = 0; index < first.Values.Length; index++) {
                    if (IsStatisticalNumber(first.Values[index]) && IsStatisticalNumber(second.Values[index]))
                        differences.Add(first.Values[index].Number!.Value - second.Values[index].Number!.Value);
                }
                if (differences.Count < 2) { error = FormulaArgumentValue.Error("#DIV/0!"); return false; }
                double variance = CalculateVariance(differences, sample: true);
                if (variance == 0) { error = FormulaArgumentValue.Error("#DIV/0!"); return false; }
                t = differences.Average() / Math.Sqrt(variance / differences.Count);
                degrees = differences.Count - 1;
                return true;
            }
            List<double> left = NumericSample(first.Values), right = NumericSample(second.Values);
            if (left.Count < 2 || right.Count < 2) { error = FormulaArgumentValue.Error("#DIV/0!"); return false; }
            double leftVariance = CalculateVariance(left, sample: true), rightVariance = CalculateVariance(right, sample: true);
            double n1 = left.Count, n2 = right.Count, difference = left.Average() - right.Average();
            if (kind == 2) {
                double pooled = ((n1 - 1) * leftVariance + (n2 - 1) * rightVariance) / (n1 + n2 - 2);
                double scale = Math.Sqrt(pooled * (1 / n1 + 1 / n2));
                if (scale == 0) { error = FormulaArgumentValue.Error("#DIV/0!"); return false; }
                t = difference / scale;
                degrees = n1 + n2 - 2;
                return true;
            }
            double a = leftVariance / n1, b = rightVariance / n2;
            if (a + b == 0) { error = FormulaArgumentValue.Error("#DIV/0!"); return false; }
            t = difference / Math.Sqrt(a + b);
            degrees = (a + b) * (a + b) / (a * a / (n1 - 1) + b * b / (n2 - 1));
            return true;
        }

        private static List<double> NumericSample(FormulaArgumentValue[] values) {
            var numbers = new List<double>(values.Length);
            foreach (FormulaArgumentValue value in values)
                if (IsStatisticalNumber(value)) numbers.Add(value.Number!.Value);
            return numbers;
        }

        /// <summary>
        /// Collects sample numbers: references and arrays contribute numbers (and, for the A functions, text as zero and logical values),
        /// while direct arguments may also be numeric text and logical values.
        /// </summary>
        private bool TryCollectSampleNumbers(IReadOnlyList<string> tokens, bool allValues, out List<double> numbers,
            out FormulaArgumentValue error, bool referencesOnly = false) {
            numbers = new List<double>();
            error = default;
            if (tokens.Count > 255) return false;
            int budget = MaxResolvedFormulaRangeCells;
            foreach (string token in tokens) {
                if (string.IsNullOrWhiteSpace(token)) {
                    if (referencesOnly) { error = FormulaArgumentValue.Error("#VALUE!"); return true; }
                    numbers.Add(0);
                    continue;
                }
                if (TryResolveFormulaRange(token, out IReadOnlyList<FormulaArgumentValue> values, ref budget, out bool isReference)) {
                    if (_formulaReferenceError.IsError) { error = _formulaReferenceError; return true; }
                    foreach (FormulaArgumentValue value in values) {
                        if (value.IsUnresolvedFormula || value.IsUnevaluatedFormulaCache) return false;
                        if (value.IsError) { if (!error.IsError) error = value; continue; }
                        if (!value.HasValue) continue;
                        if (value.IsBoolean) { if (allValues) numbers.Add(value.Number!.Value); continue; }
                        if (value.IsNumericAggregateValue) numbers.Add(value.Number!.Value);
                        else if (allValues) numbers.Add(0);
                    }
                    continue;
                }
                if (isReference) return false;
                if (!TryFinancialScalar(token, out double number, out FormulaArgumentValue scalarError)) return false;
                if (scalarError.IsError) { if (!error.IsError) error = scalarError; continue; }
                numbers.Add(number);
            }
            return true;
        }
    }
}
