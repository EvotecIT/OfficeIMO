namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private static bool IsMatrixArrayFunction(string function) => function is "LINEST" or "LOGEST" or "TREND" or "GROWTH"
            or "MINVERSE" or "MUNIT" or "MDETERM";

        private sealed class LinearFit {
            internal LinearFit(int variables) {
                Slopes = new double[variables];
                SlopeErrors = new double[variables];
            }

            internal double[] Slopes { get; }
            internal double[] SlopeErrors { get; }
            internal bool HasConstant { get; set; }
            internal double Intercept { get; set; }
            internal double InterceptError { get; set; }
            internal double RSquared { get; set; }
            internal double StandardError { get; set; }
            internal double F { get; set; }
            internal double DegreesOfFreedom { get; set; }
            internal double RegressionSumOfSquares { get; set; }
            internal double ResidualSumOfSquares { get; set; }
        }

        private bool TryEvaluateMatrixArrayFunction(string function, string arguments, int depth, out FormulaArrayValue array) {
            array = null!;
            IReadOnlyList<string> args = SplitFormulaArguments(arguments, preserveEmpty: true);
            if (args.Count == 0 || string.IsNullOrWhiteSpace(args[0])) return false;
            if (function == "MUNIT") return TryEvaluateIdentityMatrix(args, out array);
            if (function is "MINVERSE" or "MDETERM") {
                if (args.Count != 1 || !TryEvaluateArrayValue(args[0], depth + 1, out FormulaArrayValue input, preserveScalarValue: true)) return false;
                if (!TryReadNumericMatrix(input, out double[,] matrix, out string? error)) {
                    if (error == null) return false;
                    array = ArrayError(error);
                    return true;
                }
                array = function == "MDETERM" ? ScalarArray(Determinant(matrix)) : InvertMatrix(matrix);
                return true;
            }
            if (args.Count > 4) return false;
            bool logarithmic = function is "LOGEST" or "GROWTH";
            bool predicts = function is "TREND" or "GROWTH";
            if (!TryEvaluateRegressionInput(args[0], depth + 1, out FormulaArrayValue knownY)) return false;
            FormulaArrayValue? knownX = null;
            if (args.Count > 1 && !string.IsNullOrWhiteSpace(args[1])
                && !TryEvaluateRegressionInput(args[1], depth + 1, out knownX)) return false;
            FormulaArrayValue? newX = null;
            if (predicts && args.Count > 2 && !string.IsNullOrWhiteSpace(args[2])
                && !TryEvaluateRegressionInput(args[2], depth + 1, out newX)) return false;
            int optionIndex = predicts ? 3 : 2;
            bool hasConstant = true, statistics = false;
            if (!TryReadRegressionOption(args, optionIndex, true, out hasConstant, out FormulaArgumentValue optionError)) return false;
            if (optionError.IsError) { array = ArrayError(optionError.ErrorCode!); return true; }
            if (!predicts && !TryReadRegressionOption(args, 3, false, out statistics, out optionError)) return false;
            if (optionError.IsError) { array = ArrayError(optionError.ErrorCode!); return true; }

            if (!TryBuildRegressionInputs(knownY, knownX, logarithmic, out double[] y, out double[,] x, out bool rowOriented, out string? inputError)) {
                if (inputError == null) return false;
                array = ArrayError(inputError);
                return true;
            }
            LinearFit fit = FitLinearModel(y, x, hasConstant);
            if (!predicts) {
                array = BuildEstimateArray(fit, statistics, logarithmic);
                return true;
            }
            return TryPredictRegression(fit, x, newX, rowOriented, logarithmic, out array);
        }

        /// <summary>
        /// Evaluates known or new values. An array constant makes an ordinary formula calculate every element of the
        /// ranges beside it, so x^{1,2} fits a polynomial without an array formula.
        /// </summary>
        private bool TryEvaluateRegressionInput(string expression, int depth, out FormulaArrayValue input) {
            if (t_formulaArrayMode != FormulaArrayMode.Ordinary || !YieldsArray(expression))
                return TryEvaluateArrayValue(expression, depth, out input, preserveScalarValue: true);
            using var everyElement = new FormulaArrayModeScope(FormulaArrayMode.ArrayArgument);
            return TryEvaluateArrayValue(expression, depth, out input, preserveScalarValue: true);
        }

        private bool TryReadRegressionOption(IReadOnlyList<string> args, int index, bool fallback, out bool value, out FormulaArgumentValue error) {
            value = fallback;
            error = default;
            if (index >= args.Count || string.IsNullOrWhiteSpace(args[index])) return true;
            if (!TryResolveFormulaArgument(args[index], out FormulaArgumentValue option) || option.IsUnresolvedFormula) return false;
            if (option.IsError) error = option;
            else if (option.Number.HasValue) value = option.Number.Value != 0;
            else if (option.HasValue && !bool.TryParse(option.Text, out value)) error = FormulaArgumentValue.Error("#VALUE!");
            return true;
        }

        private static bool TryReadMatrixNumber(FormulaArgumentValue value, out double number, out string? error) {
            number = 0;
            error = null;
            if (value.IsUnresolvedFormula || value.IsUnevaluatedFormulaCache) return false;
            if (value.IsError) { error = value.ErrorCode; return false; }
            if (!value.HasValue || value.IsBoolean || !value.Number.HasValue || value.SourceCellKind == ExcelCellDataKind.Text) {
                error = "#VALUE!";
                return false;
            }
            number = value.Number.Value;
            return true;
        }

        private static bool TryBuildRegressionInputs(FormulaArrayValue knownY, FormulaArrayValue? knownX, bool logarithmic,
            out double[] y, out double[,] x, out bool rowOriented, out string? error) {
            y = Array.Empty<double>();
            x = new double[0, 0];
            rowOriented = false;
            error = null;
            int n = knownY.Length;
            y = new double[n];
            for (int index = 0; index < n; index++) {
                if (!TryReadMatrixNumber(knownY.Values[index], out y[index], out error)) return false;
                if (logarithmic) {
                    if (y[index] <= 0) { error = "#NUM!"; return false; }
                    y[index] = Math.Log(y[index]);
                }
            }
            rowOriented = knownY.Rows == 1 && knownY.Columns > 1;
            if (knownX == null) {
                x = new double[n, 1];
                for (int index = 0; index < n; index++) x[index, 0] = index + 1;
                return true;
            }
            int variables;
            bool columnVariables = knownY.Columns == 1 && knownX.Rows == n;
            bool rowVariables = !columnVariables && rowOriented && knownX.Columns == n;
            if (columnVariables) {
                variables = knownX.Columns;
            } else if (rowVariables) {
                variables = knownX.Rows;
            } else if (knownX.Rows == knownY.Rows && knownX.Columns == knownY.Columns) {
                variables = 1;
            } else {
                error = "#REF!";
                return false;
            }
            x = new double[n, variables];
            for (int index = 0; index < n; index++) {
                for (int variable = 0; variable < variables; variable++) {
                    int position = columnVariables ? index * knownX.Columns + variable
                        : rowVariables ? variable * knownX.Columns + index : index;
                    if (!TryReadMatrixNumber(knownX.Values[position], out x[index, variable], out error)) return false;
                }
            }
            return true;
        }

        /// <summary>Least squares through Gram-Schmidt with column pivoting; a column that adds no rank is reported as zero.</summary>
        private static LinearFit FitLinearModel(double[] y, double[,] x, bool hasConstant) {
            int n = y.Length, k = x.GetLength(1);
            var fit = new LinearFit(k) { HasConstant = hasConstant };
            double yMean = 0;
            var xMeans = new double[k];
            if (hasConstant) {
                foreach (double value in y) yMean += value;
                yMean /= n;
                for (int variable = 0; variable < k; variable++) {
                    double sum = 0;
                    for (int row = 0; row < n; row++) sum += x[row, variable];
                    xMeans[variable] = sum / n;
                }
            }
            var columns = new double[k][];
            var norms = new double[k];
            for (int variable = 0; variable < k; variable++) {
                columns[variable] = new double[n];
                double norm = 0;
                for (int row = 0; row < n; row++) {
                    double value = x[row, variable] - xMeans[variable];
                    columns[variable][row] = value;
                    norm += value * value;
                }
                norms[variable] = Math.Sqrt(norm);
            }
            var target = new double[n];
            for (int row = 0; row < n; row++) target[row] = y[row] - yMean;

            // Gram-Schmidt with pivoting on the largest remaining column.
            var order = new List<int>(k);
            var q = new List<double[]>(k);
            // The rank never exceeds the observations, however many variables a computed input adds.
            int maximumRank = Math.Min(k, n - (hasConstant ? 1 : 0));
            var r = new double[maximumRank, maximumRank];
            var remaining = new List<int>();
            for (int variable = 0; variable < k; variable++) remaining.Add(variable);
            while (remaining.Count > 0) {
                int best = -1;
                double bestNorm = 0;
                foreach (int variable in remaining) {
                    double norm = VectorNorm(columns[variable]);
                    if (norm > bestNorm) { bestNorm = norm; best = variable; }
                }
                if (best < 0 || bestNorm <= 1e-12 * Math.Max(norms[best], 1e-300) || order.Count >= maximumRank) break;
                remaining.Remove(best);
                double[] basis = new double[n];
                for (int row = 0; row < n; row++) basis[row] = columns[best][row] / bestNorm;
                int position = order.Count;
                order.Add(best);
                q.Add(basis);
                r[position, position] = bestNorm;
                foreach (int variable in remaining) {
                    double projection = Dot(basis, columns[variable]);
                    for (int row = 0; row < n; row++) columns[variable][row] -= projection * basis[row];
                }
            }
            int p = order.Count;
            // R entries above the diagonal come from the original centered columns.
            for (int i = 0; i < p; i++) {
                for (int j = i + 1; j < p; j++) {
                    int variable = order[j];
                    double projection = 0;
                    for (int row = 0; row < n; row++) projection += q[i][row] * (x[row, variable] - xMeans[variable]);
                    r[i, j] = projection;
                }
            }
            var qty = new double[p];
            for (int i = 0; i < p; i++) qty[i] = Dot(q[i], target);
            var coefficients = new double[p];
            for (int i = p - 1; i >= 0; i--) {
                double sum = qty[i];
                for (int j = i + 1; j < p; j++) sum -= r[i, j] * coefficients[j];
                coefficients[i] = sum / r[i, i];
            }
            for (int i = 0; i < p; i++) fit.Slopes[order[i]] = coefficients[i];
            double intercept = 0;
            if (hasConstant) {
                intercept = yMean;
                for (int variable = 0; variable < k; variable++) intercept -= fit.Slopes[variable] * xMeans[variable];
            }
            fit.Intercept = intercept;

            double residual = 0, total = 0;
            for (int row = 0; row < n; row++) {
                double estimate = intercept;
                for (int variable = 0; variable < k; variable++) estimate += fit.Slopes[variable] * x[row, variable];
                double difference = y[row] - estimate;
                residual += difference * difference;
                double centered = hasConstant ? y[row] - yMean : y[row];
                total += centered * centered;
            }
            double degrees = n - p - (hasConstant ? 1 : 0);
            fit.DegreesOfFreedom = degrees;
            fit.ResidualSumOfSquares = residual;
            fit.RegressionSumOfSquares = total - residual;
            fit.RSquared = total == 0 ? 1 : (total - residual) / total;
            fit.StandardError = degrees > 0 ? Math.Sqrt(residual / degrees) : double.NaN;
            fit.F = degrees > 0 && residual > 0 && p > 0 ? (total - residual) / p / (residual / degrees) : double.NaN;

            // Var(coefficients) is s^2 (R^T R)^-1; use the rows of R^-1.
            var inverse = new double[p, p];
            for (int column = 0; column < p; column++) {
                for (int i = column; i >= 0; i--) {
                    double sum = i == column ? 1 : 0;
                    for (int j = i + 1; j <= column; j++) sum -= r[i, j] * inverse[j, column];
                    inverse[i, column] = sum / r[i, i];
                }
            }
            for (int i = 0; i < p; i++) {
                double sum = 0;
                for (int j = i; j < p; j++) sum += inverse[i, j] * inverse[i, j];
                fit.SlopeErrors[order[i]] = fit.StandardError * Math.Sqrt(sum);
            }
            if (hasConstant) {
                // x_mean^T (R^T R)^-1 x_mean equals the squared norm of R^-T x_mean.
                double quadratic = 0;
                for (int j = 0; j < p; j++) {
                    double component = 0;
                    for (int i = 0; i <= j; i++) component += inverse[i, j] * xMeans[order[i]];
                    quadratic += component * component;
                }
                fit.InterceptError = fit.StandardError * Math.Sqrt(1d / n + quadratic);
            }
            return fit;
        }

        private static double Dot(double[] left, double[] right) {
            double sum = 0;
            for (int index = 0; index < left.Length; index++) sum += left[index] * right[index];
            return sum;
        }

        private static double VectorNorm(double[] values) => Math.Sqrt(Dot(values, values));

        private static FormulaArrayValue BuildEstimateArray(LinearFit fit, bool statistics, bool logarithmic) {
            int k = fit.Slopes.Length, columns = k + 1, rows = statistics ? 5 : 1;
            var values = new FormulaArgumentValue[rows * columns];
            FormulaArgumentValue missing = FormulaArgumentValue.Error("#N/A");
            for (int index = 0; index < values.Length; index++) values[index] = missing;
            for (int column = 0; column < k; column++) {
                double slope = fit.Slopes[k - 1 - column];
                values[column] = RegressionNumber(logarithmic ? Math.Exp(slope) : slope);
                if (statistics) values[columns + column] = RegressionNumber(fit.SlopeErrors[k - 1 - column]);
            }
            values[k] = RegressionNumber(logarithmic ? Math.Exp(fit.Intercept) : fit.Intercept);
            if (!statistics) return new FormulaArrayValue(rows, columns, values);
            if (fit.HasConstant) values[columns + k] = RegressionNumber(fit.InterceptError);
            values[2 * columns] = RegressionNumber(fit.RSquared);
            values[2 * columns + 1] = RegressionNumber(fit.StandardError);
            values[3 * columns] = RegressionNumber(fit.F);
            values[3 * columns + 1] = RegressionNumber(fit.DegreesOfFreedom);
            values[4 * columns] = RegressionNumber(fit.RegressionSumOfSquares);
            values[4 * columns + 1] = RegressionNumber(fit.ResidualSumOfSquares);
            return new FormulaArrayValue(rows, columns, values);
        }

        private static FormulaArgumentValue RegressionNumber(double value) =>
            IsFinite(value) ? FormulaArgumentValue.FromNumber(value) : FormulaArgumentValue.Error("#NUM!");

        private static bool TryPredictRegression(LinearFit fit, double[,] knownX, FormulaArrayValue? newX, bool rowOriented,
            bool logarithmic, out FormulaArrayValue array) {
            int k = fit.Slopes.Length;
            int rows, columns;
            double[,] points;
            if (newX == null) {
                int n = knownX.GetLength(0);
                points = knownX;
                rows = rowOriented ? 1 : n;
                columns = rowOriented ? n : 1;
            } else if (k == 1) {
                rows = newX.Rows;
                columns = newX.Columns;
                points = new double[newX.Length, 1];
                for (int index = 0; index < newX.Length; index++) {
                    if (!TryReadMatrixNumber(newX.Values[index], out points[index, 0], out string? error)) {
                        array = error == null ? null! : ArrayError(error);
                        return error != null;
                    }
                }
            } else {
                int count = rowOriented ? newX.Columns : newX.Rows;
                if ((rowOriented ? newX.Rows : newX.Columns) != k) {
                    array = ArrayError("#REF!");
                    return true;
                }
                rows = rowOriented ? 1 : count;
                columns = rowOriented ? count : 1;
                points = new double[count, k];
                for (int index = 0; index < count; index++) {
                    for (int variable = 0; variable < k; variable++) {
                        int position = rowOriented ? variable * newX.Columns + index : index * newX.Columns + variable;
                        if (!TryReadMatrixNumber(newX.Values[position], out points[index, variable], out string? error)) {
                            array = error == null ? null! : ArrayError(error);
                            return error != null;
                        }
                    }
                }
            }
            var values = new FormulaArgumentValue[rows * columns];
            for (int index = 0; index < values.Length; index++) {
                double estimate = fit.Intercept;
                for (int variable = 0; variable < k; variable++) estimate += fit.Slopes[variable] * points[index, variable];
                values[index] = RegressionNumber(logarithmic ? Math.Exp(estimate) : estimate);
            }
            array = new FormulaArrayValue(rows, columns, values);
            return true;
        }

        private static bool TryReadNumericMatrix(FormulaArrayValue input, out double[,] matrix, out string? error) {
            matrix = new double[0, 0];
            error = null;
            foreach (FormulaArgumentValue value in input.Values) {
                if (value.IsUnresolvedFormula || value.IsUnevaluatedFormulaCache) return false;
                if (value.IsError) { error = value.ErrorCode; return false; }
            }
            if (input.Rows != input.Columns) { error = "#VALUE!"; return false; }
            int size = input.Rows;
            matrix = new double[size, size];
            for (int row = 0; row < size; row++)
                for (int column = 0; column < size; column++)
                    if (!TryReadMatrixNumber(input.Values[row * size + column], out matrix[row, column], out error)) return false;
            return true;
        }

        private static double Determinant(double[,] source) {
            int size = source.GetLength(0);
            var matrix = (double[,])source.Clone();
            double determinant = 1;
            for (int column = 0; column < size; column++) {
                int pivot = column;
                for (int row = column + 1; row < size; row++)
                    if (Math.Abs(matrix[row, column]) > Math.Abs(matrix[pivot, column])) pivot = row;
                if (matrix[pivot, column] == 0) return 0;
                if (pivot != column) {
                    for (int index = 0; index < size; index++) (matrix[pivot, index], matrix[column, index]) = (matrix[column, index], matrix[pivot, index]);
                    determinant = -determinant;
                }
                determinant *= matrix[column, column];
                for (int row = column + 1; row < size; row++) {
                    double factor = matrix[row, column] / matrix[column, column];
                    for (int index = column; index < size; index++) matrix[row, index] -= factor * matrix[column, index];
                }
            }
            return determinant;
        }

        private static FormulaArrayValue InvertMatrix(double[,] source) {
            int size = source.GetLength(0);
            var matrix = (double[,])source.Clone();
            var inverse = new double[size, size];
            for (int index = 0; index < size; index++) inverse[index, index] = 1;
            // Scaled partial pivoting: each pivot is judged against the largest entry of its own original row, so rows
            // (or units) of very different magnitude neither pick a poor pivot nor read as singular.
            var rowScale = new double[size];
            for (int row = 0; row < size; row++)
                for (int column = 0; column < size; column++) rowScale[row] = Math.Max(rowScale[row], Math.Abs(source[row, column]));
            for (int column = 0; column < size; column++) {
                int pivot = -1;
                double best = 0;
                for (int row = column; row < size; row++) {
                    if (rowScale[row] == 0) continue;
                    double relative = Math.Abs(matrix[row, column]) / rowScale[row];
                    if (relative > best) { best = relative; pivot = row; }
                }
                if (pivot < 0 || best <= 1e-15) return ArrayError("#NUM!");
                if (pivot != column) {
                    (rowScale[pivot], rowScale[column]) = (rowScale[column], rowScale[pivot]);
                    for (int index = 0; index < size; index++) {
                        (matrix[pivot, index], matrix[column, index]) = (matrix[column, index], matrix[pivot, index]);
                        (inverse[pivot, index], inverse[column, index]) = (inverse[column, index], inverse[pivot, index]);
                    }
                }
                double divisor = matrix[column, column];
                for (int index = 0; index < size; index++) {
                    matrix[column, index] /= divisor;
                    inverse[column, index] /= divisor;
                }
                for (int row = 0; row < size; row++) {
                    if (row == column || matrix[row, column] == 0) continue;
                    double factor = matrix[row, column];
                    for (int index = 0; index < size; index++) {
                        matrix[row, index] -= factor * matrix[column, index];
                        inverse[row, index] -= factor * inverse[column, index];
                    }
                }
            }
            var values = new FormulaArgumentValue[size * size];
            for (int row = 0; row < size; row++)
                for (int column = 0; column < size; column++)
                    values[row * size + column] = RegressionNumber(inverse[row, column] == 0 ? 0 : inverse[row, column]);
            return new FormulaArrayValue(size, size, values);
        }

        private bool TryEvaluateIdentityMatrix(IReadOnlyList<string> args, out FormulaArrayValue array) {
            array = null!;
            if (args.Count != 1 || !TryFinancialScalar(args[0], out double size, out FormulaArgumentValue error, allowBoolean: false)) return false;
            if (error.IsError) { array = ArrayError(error.ErrorCode!); return true; }
            size = Math.Truncate(size);
            if (size < 1) { array = ArrayError("#VALUE!"); return true; }
            if (size * size > MaxFormulaArrayCells) return false;
            int dimension = (int)size;
            var values = new FormulaArgumentValue[dimension * dimension];
            for (int index = 0; index < values.Length; index++)
                values[index] = FormulaArgumentValue.FromNumber(index / dimension == index % dimension ? 1 : 0);
            array = new FormulaArrayValue(dimension, dimension, values);
            return true;
        }

        private static FormulaArrayValue ScalarArray(double value) =>
            new FormulaArrayValue(1, 1, new[] { RegressionNumber(value) });
    }
}
