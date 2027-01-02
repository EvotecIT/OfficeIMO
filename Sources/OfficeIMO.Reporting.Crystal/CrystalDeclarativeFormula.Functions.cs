using OfficeIMO.Reporting.Model;
using FieldType = OfficeIMO.Reporting.Crystal.CrystalSavedFieldType;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    private sealed partial class Parser {
        private const int MaximumArguments = 1000;

        private Operand ReadFunction(int depth) {
            string function = Read(TokenKind.Word).ToUpperInvariant();
            if (function == "PI" && _current.Text != "(") return Constant(FieldType.Number, Math.PI);
            Expect(TokenKind.Symbol, "(");
            Operand result;
            if (AllowReportStatistics && Statistic(function) is { } statistic && !StartsArray()) result = ReadStatistic(function, statistic);
            else if (CrystalFormulaTokens.IsArrayFunction(function)) result = ReadArrayFunction(function, depth);
            else if (CrystalFormulaTokens.IsRangeFunction(function)) result = ReadRangeFunction(function, depth);
            else if (CrystalFormulaTokens.IsFinancialFunction(function)) result = ReadFinancialFunction(function, depth);
            else {
                var arguments = ReadArguments(depth);
                result = function switch {
                    "CHOOSE" => Choose(arguments),
                    "TOWORDS" => ReadAmountInWords(arguments),
                    "RND" => RandomSample(arguments),
                    "SHIFTDATETIME" => ReadTimeShift(arguments),
                    "DATETO2000" or "DATETIMETO2000" or "DTSTO2000" or "DTSTODATE" or "DTSTOTIMESTRING"
                        or "DTSTODATETIME" or "DTSTOTIMEFIELD" or "DTSTOSECONDS" or "DATETIMETODATE"
                        or "DATETIMETOTIME" or "DATETIMETOSECONDS" => LegacyCalendar(function, arguments),
                    "CBOOL" or "CCUR" or "CDBL" or "TONUMBER" or "ISNUMERIC" or "NUMERICTEXT" or "VAL" =>
                        Conversion(function, arguments),
                    "URLENCODE" or "URLDECODE" => UrlFunction(function, arguments),
                    "DATE" or "CDATE" or "DATEVALUE" => DateConstructor(FieldType.Date, arguments),
                    "TIME" or "CTIME" or "TIMEVALUE" => DateConstructor(FieldType.Time, arguments),
                    "DATETIME" or "CDATETIME" or "DATETIMEVALUE" => DateConstructor(FieldType.DateTime, arguments),
                    "DATESERIAL" or "TIMESERIAL" => RelativeDate(function == "TIMESERIAL", arguments),
                    "ISDATE" or "ISTIME" or "ISDATETIME" => IsCalendarText(function, arguments),
                    "DATEDIFF" or "DATEPART" => DateInterval(function, arguments),
                    "YEAR" or "MONTH" or "DAY" or "HOUR" or "MINUTE" or "SECOND" or "DAYOFWEEK" or "WEEKDAY"
                        or "WEEKDAYNAME" or "MONTHNAME" or "DATEADD" => CalendarFunction(function, arguments),
                    _ when CrystalFormulaTokens.IsMathFunction(function) => MathFunction(function, arguments),
                    _ => TextFunction(function, arguments)
                };
            }
            Expect(TokenKind.Symbol, ")");
            return result;
        }

        private Operand[] ReadArguments(int depth) {
            Require(depth < MaximumSyntaxDepth, "The function exceeds the formula nesting limit.");
            var arguments = new List<Operand>();
            if (_current.Kind != TokenKind.Symbol || _current.Text != ")") {
                do {
                    Require(arguments.Count < MaximumArguments, "The function has too many arguments.");
                    arguments.Add(ReadArgumentValue(depth + 1));
                } while (Take(TokenKind.Symbol, ","));
            }
            return arguments.ToArray();
        }

        // Eager scalar functions share one left-to-right, null-propagating argument walk.
        // Control structures such as If and Select use their own short-circuit evaluation.
        private Operand Call(FieldType type, Operand[] inputs, Func<object[], ReportScope, CancellationToken, object?> apply,
            bool integer = false) {
            string location = _name;
            return new Operand(type, inputs.Any(input => input.RequiresDetailRows), Evaluate,
                inputs.Length == 0 ? 1 : 1 + inputs.Max(input => input.Depth),
                inputs.Aggregate(PrintFields.None, (usage, input) => usage | input.PrintUsage), IsInteger: integer);

            object? Evaluate(ReportScope scope, CancellationToken token) {
                token.ThrowIfCancellationRequested();
                scope.SpendWork(inputs.Length + 1L);
                var arguments = new object[inputs.Length];
                for (int i = 0; i < inputs.Length; ++i) {
                    token.ThrowIfCancellationRequested();
                    if (inputs[i].Value(scope, token) is not { } value) return null;
                    arguments[i] = value;
                }
                var result = CheckedScalar(apply(arguments, scope, token), location);
                if (result is string text) scope.SpendWork(text.Length);
                return result;
            }
        }

        private void Signature(Operand[] arguments, params FieldType[] types) =>
            Require(arguments.Length == types.Length && arguments.Select(input => input.Type).SequenceEqual(types),
                "The number or types of the function arguments are invalid.");

        private void IntegerArgument(Operand argument, int minimum, int maximum) {
            Require(argument.Type == FieldType.Number, "An integer argument is required.");
            if (argument.Definition is ReportExpressionDefinition.IntegerLiteral literal)
                Require(literal.Value >= minimum && literal.Value <= maximum, "The integer argument is out of range.");
        }

        private static int Integer(object argument, int minimum, int maximum, string name) =>
            argument is double number && number >= minimum && number <= maximum && number == Math.Truncate(number)
                ? (int)number : throw OutOfRange(name);

        private static ReportException OutOfRange(string name) =>
            new("CRYSTAL_FORMULA_RANGE", name, "A formula argument or result is outside its supported range.");

        private Operand Choose(Operand[] arguments) {
            Require(arguments.Length >= 2 && arguments[0].Type == FieldType.Number,
                "Choose needs a numeric index and at least one choice.");
            var type = arguments[1].Type;
            Require(arguments.Skip(1).All(value => value.Type == type), "The choices must have the same type.");
            Require(type is FieldType.Number or FieldType.Currency or FieldType.String or FieldType.Boolean,
                "The default value for this choice type is unavailable.");
            string name = _name;
            return Call(type, arguments, (values, _, _) => {
                double position = (double)values[0];
                if (position != Math.Truncate(position)) throw OutOfRange(name);
                return position >= 1 && position < values.Length ? values[(int)position] : DefaultValue(type, name);
            }, integer: arguments.Skip(1).All(value => value.IsInteger));
        }
    }
}
