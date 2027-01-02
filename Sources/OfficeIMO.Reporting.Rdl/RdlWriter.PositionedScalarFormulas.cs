using System.Globalization;
using System.Text;
using OfficeIMO.Internal;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Rdl;

internal sealed partial class RdlWriter {
    private string WritePositionedScalarFormula(ReportExpressionDefinition expression, PositionedBinding binding,
        PositionedScope scope, string location, string? visibilityFallback = null, bool datasetSummand = false,
        string? currentValue = null, string? colorFallbackExpression = null, bool recordFilter = false) {
        int remaining = MaxPositionedScalarNodes;
        int nextVariable = 0;
        bool readsPageRecord = false;
        Dictionary<int, string>? locals = null;
        var sharedText = FindSharedPositionedText(expression);
        var textVariables = new Dictionary<ReportExpressionDefinition, string>(OfficeReferenceEqualityComparer<ReportExpressionDefinition>.Instance);
        var textDeclarations = new List<(string Name, string Value)>();
        string formula = visibilityFallback is not null
            ? WithValue(WriteCondition(expression), "Boolean", predicate => $"CBool({predicate})", visibilityFallback)
            : datasetSummand || expression is ReportExpressionDefinition.ConditionalNumber or ReportExpressionDefinition.FormulaNumberField
                or ReportExpressionDefinition.NumberSwitch or ReportExpressionDefinition.NumberArithmetic or ReportExpressionDefinition.NumberProduct
                or ReportExpressionDefinition.NumberFunction or ReportExpressionDefinition.DateDayDifference
                or ReportExpressionDefinition.SelectCase { ResultKind: ReportComparisonKind.Number }
                ? WriteNumber(expression) : WriteText(expression);
        // Declarations are collected after their dependencies so each initializer can capture the earlier values.
        const string lazyText = "System.Lazy(Of String)";
        for (int i = textDeclarations.Count - 1; i >= 0; i--) {
            var (name, value) = textDeclarations[i];
            formula = CheckLength($"(Function({name} As {lazyText}) {formula})(New {lazyText}(Function() {value}))");
        }
        if (currentValue is not null) {
            formula = CheckLength($"(Function(currentFieldValue As Object) {formula})(CObj({currentValue}))");
        }
        return readsPageRecord ? CheckLength(BindPackedPageRecord(formula, binding, scope)) : formula;

        string WriteText(ReportExpressionDefinition value) {
            if (!sharedText.Contains(value)) return WriteTextValue(value);
            if (!textVariables.TryGetValue(value, out string? variable)) {
                string text = WriteTextValue(value);
                variable = "sharedText" + (textDeclarations.Count + 1).ToString(CultureInfo.InvariantCulture);
                textVariables.Add(value, variable);
                textDeclarations.Add((variable, text));
            }
            return variable + ".Value";
        }

        string ColorValue(int? rgb, string fallback) => rgb switch {
            null => fallback,
            < 0 => "Nothing",
            int fill => VbString(Color(fill))
        };

        string WriteTextValue(ReportExpressionDefinition value) {
            SpendNode();
            return CheckLength(value switch {
                ReportExpressionDefinition.Literal text => $"CStr({VbString(text.Text)})",
                ReportExpressionDefinition.FormulaField field => $"CStr({ReadField(field.Name, typeof(string))})",
                ReportExpressionDefinition.Field field => $"CStr({ReadField(field.Name, typeof(string))})",
                ReportExpressionDefinition.TextParameter parameter => ReadTextParameter(parameter.Name),
                ReportExpressionDefinition.CurrentText when currentValue is not null => ReadCurrentText(),
                ReportExpressionDefinition.TextConcatenation text => WriteConcat(text),
                ReportExpressionDefinition.ConditionalText { EvaluateBoth: true } conditional =>
                    WriteImmediateConditional(conditional.Test, conditional.WhenTrue, conditional.WhenFalse, WriteText, "String"),
                ReportExpressionDefinition.ConditionalText conditional => WithValue(WriteCondition(conditional.Test), "String",
                    predicate => $"If(CBool({predicate}), {WriteText(conditional.WhenTrue)}, {WriteText(conditional.WhenFalse)})"),
                ReportExpressionDefinition.NumberBindings block when colorFallbackExpression is { } fallback && locals is null =>
                    WriteBindings(block, fallback),
                ReportExpressionDefinition.ConditionalColor color when colorFallbackExpression is { } fallback =>
                    WithValue(WriteCondition(color.Condition), "String",
                        predicate => $"If(CBool({predicate}), {ColorValue(color.TrueRgb, fallback)}, {ColorValue(color.FalseRgb, fallback)})",
                        fallback),
                ReportExpressionDefinition.TextSwitch choice => WriteSwitch(choice.Cases, choice.Fallback, numeric: false),
                ReportExpressionDefinition.SelectCase { ResultKind: ReportComparisonKind.OrdinalText } choice => WriteSelectCase(choice, "String", WriteText),
                ReportExpressionDefinition.DefaultNumberText number => WriteNumberText(number),
                ReportExpressionDefinition.IntegerNumberText number => WriteIntegerText(number),
                ReportExpressionDefinition.MonthText date => WithValue(WriteOperand(date.Input, ReportComparisonKind.Date),
                    "String", PositionedFormatMonth),
                _ => throw Unsupported()
            });
        }

        string ReadTextParameter(string name) {
            _positionedHasTextLengthLimit = true;
            return $"CStr({ParameterValue(binding, name)})";
        }

        string ReadCurrentText() {
            _positionedHasTextLengthLimit = true;
            return "CStr(currentFieldValue)";
        }

        string ReadCurrentNumber() {
            _positionedCalculatesNumbers = true;
            return "currentFieldValue";
        }

        // All captured values are text. The object-array overload avoids a typed array copy in the renderer.
        string WriteConcat(ReportExpressionDefinition.TextConcatenation text) =>
            CaptureArguments(text.Terms.Select(WriteText), "System.String.Concat(captured.ToArray())");

        string WriteNumberText(ReportExpressionDefinition.DefaultNumberText number) {
            // An RDL display can disclose a rounding difference. In a predicate it
            // can change which records are selected, including inside a nested test.
            if (recordFilter) throw new ReportException("RDL_EXPORT_CRYSTAL_FILTER", location,
                "RDL numeric text conversion can change the selected records.");
            _positionedCalculatesNumbers = true;
            _positionedFormatsNumbers = true;
            string places = number.DecimalPlaces.ToString(CultureInfo.InvariantCulture);
            string format = VbString("N" + places);
            // Use a signed sample to retain the culture's negative pattern when Framework formats rounded zero without its sign.
            return WithValue(WriteNumber(number.Input), "String", value =>
                "(Function(number As Double, rounded As Double, culture As System.Globalization.CultureInfo) " +
                $"If(number < 0R AndAlso rounded = 0R, (-1R).ToString({format}, culture).Replace((1R).ToString({format}, culture), (0R).ToString({format}, culture)), " +
                $"rounded.ToString({format}, culture)))" +
                $"(CDbl({value}), If(System.Math.Truncate(CDbl({value})) = CDbl({value}), CDbl({value}), System.Math.Round(CDbl({value}), {places}, System.MidpointRounding.AwayFromZero)), System.Globalization.CultureInfo.CurrentCulture)");
        }

        string WriteIntegerText(ReportExpressionDefinition.IntegerNumberText number) {
            _positionedFormatsNumbers = true;
            return WithValue(WriteNumber(number.Input), "String", value =>
                $"CDbl({value}).ToString(\"0\", System.Globalization.CultureInfo.CurrentCulture)");
        }

        string WriteBindings(ReportExpressionDefinition.NumberBindings block, string fallback) {
            locals = new Dictionary<int, string>();
            try {
                return Bind(0);
            } finally {
                locals = null;
            }

            string Bind(int index) {
                if (index == block.Assignments.Count) return WriteText(block.Body);
                SpendNode();
                var (slot, value) = block.Assignments[index];
                // Resolve the initializer before changing the binding. Nested
                // lambdas then capture exactly the value visible at each read.
                return WithValue(WriteNumber(value), "String", variable => {
                    locals![slot] = variable;
                    return Bind(index + 1);
                }, fallback);
            }
        }

        string WriteNumber(ReportExpressionDefinition value) {
            SpendNode();
            return value switch {
                ReportExpressionDefinition.LocalNumber slot when locals is not null && locals.TryGetValue(slot.Slot, out string? name) => name,
                ReportExpressionDefinition.IntegerLiteral number => number.Value.ToString(CultureInfo.InvariantCulture) + "R",
                ReportExpressionDefinition.NumberLiteral number => RdlNumber(number.Value) + "R",
                ReportExpressionDefinition.NumberParameter parameter => ParameterValue(binding, parameter.Name),
                ReportExpressionDefinition.Field field => WithValue(ReadField(field.Name, typeof(short), typeof(int)), "Object",
                    number => $"CObj(CDbl({number}))"),
                ReportExpressionDefinition.FormulaNumberField field => ReadNumberField(field.Name),
                ReportExpressionDefinition.RequiredNumberField field => ReadRequiredNumberField(field),
                ReportExpressionDefinition.CurrentNumber when currentValue is not null => ReadCurrentNumber(),
                ReportExpressionDefinition.CalculatedSum sum when !datasetSummand => PositionedCalculatedSum(sum, binding, location),
                ReportExpressionDefinition.Sum sum when !datasetSummand && !IsPositionedPageScope(scope) => PositionedSum(sum, binding, scope),
                ReportExpressionDefinition.RecordAggregate summary when !datasetSummand => PositionedRecordAggregate(summary, binding, scope, location),
                ReportExpressionDefinition.ConditionalNumber { EvaluateBoth: true } conditional =>
                    WriteImmediateConditional(conditional.Test, conditional.WhenTrue, conditional.WhenFalse, WriteNumber, "Object"),
                ReportExpressionDefinition.ConditionalNumber conditional => WithValue(WriteCondition(conditional.Test), "Object",
                    predicate => $"If(CBool({predicate}), CObj({WriteNumber(conditional.WhenTrue)}), CObj({WriteNumber(conditional.WhenFalse)}))"),
                ReportExpressionDefinition.NumberSwitch choice => WriteSwitch(choice.Cases, choice.Fallback, numeric: true),
                ReportExpressionDefinition.SelectCase { ResultKind: ReportComparisonKind.Number } choice => WriteSelectCase(choice, "Object", WriteNumber),
                ReportExpressionDefinition.NumberArithmetic arithmetic => WriteArithmetic(arithmetic),
                ReportExpressionDefinition.NumberProduct product => WriteProduct(product),
                ReportExpressionDefinition.NumberFunction function => WriteNumberFunction(function),
                ReportExpressionDefinition.DateDayDifference difference => WriteDateDayDifference(difference),
                ReportExpressionDefinition.ScaledNumber operation when scope == PositionedScope.Detail => PositionedScale(operation, binding),
                ReportExpressionDefinition.CharacterCount operation when scope == PositionedScope.Detail => PositionedCharacterCount(operation, binding),
                ReportExpressionDefinition.PageCounter counter when IsPositionedPageScope(scope) => counter.Total
                    ? "CDbl(Globals!TotalPages)" : "CDbl(Globals!PageNumber)",
                _ => throw Unsupported()
            };
        }

        string WriteNumberFunction(ReportExpressionDefinition.NumberFunction function) {
            _positionedCalculatesNumbers = true;
            return WithValue(WriteNumber(function.Input), "Object", value => function.Function switch {
                ReportNumberFunction.Absolute => $"CObj(System.Math.Abs(CDbl({value})))",
                ReportNumberFunction.Negate => $"CObj(-CDbl({value}))",
                ReportNumberFunction.Truncate => $"CObj(System.Math.Truncate(CDbl({value})) + 0R)",
                _ => throw Unsupported()
            });
        }

        string WriteDateDayDifference(ReportExpressionDefinition.DateDayDifference difference) =>
            WithValue(WriteOperand(difference.Left, ReportComparisonKind.Date), "Object", left =>
                WithValue(WriteOperand(difference.Right, ReportComparisonKind.Date), "Object", right =>
                    $"CObj(CDbl(CDate({left}).Date.Subtract(CDate({right}).Date).Days))"));

        string WriteArithmetic(ReportExpressionDefinition.NumberArithmetic arithmetic) {
            _positionedCalculatesNumbers = true;
            string result = WriteNumber(arithmetic.Terms[0].Value);
            for (int i = 1; i < arithmetic.Terms.Count; i++) {
                var (value, subtract) = arithmetic.Terms[i];
                string operation = subtract ? "-" : "+";
                result = WithValue(result, "Object", left => WithValue(WriteNumber(value), "Object",
                    right => $"CObj(CDbl({left}) {operation} CDbl({right}))"));
            }
            return result;
        }

        string WriteProduct(ReportExpressionDefinition.NumberProduct product) {
            _positionedCalculatesNumbers = true;
            string result = WriteNumber(product.Factors[0].Value);
            for (int i = 1; i < product.Factors.Count; i++) {
                var (value, divide) = product.Factors[i];
                result = WithValue(result, "Object", left => WithValue(WriteNumber(value), "Object", right =>
                    divide
                        ? $"CObj(If(CDbl({right}) = 0R, CDbl(1D / CDec({right})), CDbl({left}) / CDbl({right})))"
                        : $"CObj(CDbl({left}) * CDbl({right}))"));
            }
            return result;
        }

        string WriteImmediateConditional(ReportExpressionDefinition test, ReportExpressionDefinition whenTrue,
            ReportExpressionDefinition whenFalse, Func<ReportExpressionDefinition, string> write, string resultType) =>
            CaptureArguments([WriteCondition(test), write(whenTrue), write(whenFalse)],
                $"CType(If(CBool(captured(0)), captured(1), captured(2)), {resultType})", resultType);

        string WriteSelectCase(ReportExpressionDefinition.SelectCase choice, string resultType, Func<ReportExpressionDefinition, string> writeValue) =>
            WithValue(WriteOperand(choice.Selector, choice.Kind), resultType, selector => {
                string result = WriteResult(choice.Fallback);
                for (int i = choice.Cases.Count - 1; i >= 0; i--) {
                    var arm = choice.Cases[i];
                    string test = "CObj(False)";
                    for (int j = arm.Matches.Count - 1; j >= 0; j--) {
                        SpendNode();
                        var match = arm.Matches[j];
                        string comparison = WriteComparison(selector, match.Value, match.Operator, choice.Kind);
                        if (match.UpperBound is { } upper) {
                            comparison = WithValue(comparison, "Object", matches =>
                                $"If(CBool({matches}), {WriteComparison(selector, upper, ReportComparisonOperator.LessThanOrEqual, choice.Kind)}, CObj(False))");
                        }
                        test = WithValue(comparison, "Object", matches => $"If(CBool({matches}), CObj(True), {test})");
                    }
                    result = WithValue(test, resultType, matches => $"If(CBool({matches}), {WriteResult(arm.Value)}, {result})");
                }
                return result;

                string WriteResult(ReportExpressionDefinition value) {
                    string expression = writeValue(value);
                    return resultType == "Object" ? $"CObj({expression})" : expression;
                }
            });

        string WriteSwitch(IReadOnlyList<(ReportExpressionDefinition Test, ReportExpressionDefinition Value)> cases,
            ReportExpressionDefinition fallback, bool numeric) {
            Func<ReportExpressionDefinition, string> write = numeric ? WriteNumber : WriteText;
            string resultType = numeric ? "Object" : "String";
            if (cases.Count == 0) return write(fallback);
            if (LiteralLookupSelector(cases, fallback, numeric) is { } lookup) return WriteLiteralLookup(lookup);
            if (cases[0].Test is ReportExpressionDefinition.Comparison first && cases.All(item =>
                item.Test is ReportExpressionDefinition.Comparison test && test.Kind == first.Kind && SameSelector(test.Left, first.Left))) {
                return WithValue(WriteOperand(first.Left, first.Kind), resultType, WriteCases);
            }
            return WriteCases(null);

            string WriteCases(string? selector) => CaptureArguments(Arguments(selector),
                numeric ? "captured(captured.IndexOf(CObj(True)) + 1)" : "CStr(captured(captured.IndexOf(CObj(True)) + 1))", resultType);

            IEnumerable<string> Arguments(string? selector) {
                foreach (var (test, value) in cases) {
                    yield return WriteCondition(test, selector);
                    yield return write(value);
                }
                yield return "True";
                yield return write(fallback);
            }

            string WriteLiteralLookup(ReportExpressionDefinition.Comparison lookup) {
                var keys = new StringBuilder();
                var values = new StringBuilder();
                string separator = "";
                foreach (var (test, value) in cases) {
                    SpendNode();
                    string key = ((ReportExpressionDefinition.Comparison)test).Right switch {
                        ReportExpressionDefinition.Literal text => $"CStr({VbString(text.Text)})",
                        ReportExpressionDefinition.IntegerLiteral integer => integer.Value.ToString(CultureInfo.InvariantCulture) + "R",
                        ReportExpressionDefinition.NumberLiteral number => RdlNumber(number.Value) + "R",
                        _ => throw Unsupported()
                    };
                    string result = numeric ? write(value) : $"CStr({VbString(((ReportExpressionDefinition.Literal)value).Text)})";
                    if (keys.Length + values.Length + key.Length + result.Length + 2 * separator.Length > MaxPositionedExpressionLength) {
                        throw Limit();
                    }
                    keys.Append(separator).Append(key);
                    values.Append(separator).Append(result);
                    separator = ", ";
                }
                bool ordinalText = lookup.Kind == ReportComparisonKind.OrdinalText;
                string type = ordinalText ? "String" : "Double";
                string convert = ordinalText ? "CStr" : "CDbl";
                string fallbackValue = write(fallback);
                string arrayType = numeric ? "Double" : "String";
                // Literal branches cannot contribute a null or fail during eager evaluation. The typed search keeps the first equal key.
                return WithValue(WriteOperand(lookup.Left, lookup.Kind), resultType, selector => {
                    string evaluate = $"(Function(index As Integer) If(index < 0, {fallbackValue}, (New {arrayType}() {{{values}}})(index)))" +
                        $"(System.Array.IndexOf(Of {type})(New {type}() {{{keys}}}, {convert}({selector})))";
                    return numeric ? $"CObj({evaluate})" : evaluate;
                });
            }
        }

        string CaptureArguments(IEnumerable<string> arguments, string result, string resultType = "String") {
            // Exists walks deferred operands in order and stops at the first null. Capture every earlier value once.
            const string thunk = "System.Func(Of Object)";
            const string defer = "Function() CObj(";
            var source = new StringBuilder($"New {thunk}() {{");
            string separator = "";
            foreach (string value in arguments) {
                if (source.Length + value.Length + separator.Length + defer.Length + 2 > MaxPositionedExpressionLength) throw Limit();
                source.Append(separator).Append(defer).Append(value).Append(')');
                separator = ", ";
            }
            source.Append('}');
            return CheckLength($"(Function(args As {thunk}(), captured As System.Collections.ArrayList) " +
                $"If(System.Array.Exists(Of {thunk})(args, Function(argument As {thunk}) IsNothing(captured(captured.Add(argument())))), " +
                $"CType(Nothing, {resultType}), {result}))({source}, New System.Collections.ArrayList())");
        }

        string WriteCondition(ReportExpressionDefinition predicate, string? selector = null) {
            SpendNode();
            switch (predicate) {
                case ReportExpressionDefinition.BooleanLiteral literal:
                    return literal.Value ? "CObj(True)" : "CObj(False)";
                case ReportExpressionDefinition.IsNull check:
                    return $"CObj(IsNothing({NullCheckField(check.Operand)}))";
                case ReportExpressionDefinition.LogicalNegation negation:
                    return WithValue(WriteCondition(negation.Operand), "Object", value => $"CObj(Not CBool({value}))");
                case ReportExpressionDefinition.ConditionalBoolean { EvaluateBoth: true } conditional:
                    return WriteImmediateConditional(conditional.Test, conditional.WhenTrue, conditional.WhenFalse,
                        value => WriteCondition(value), "Object");
                case ReportExpressionDefinition.ConditionalBoolean conditional:
                    return WithValue(WriteCondition(conditional.Test), "Object",
                        match => $"If(CBool({match}), {WriteCondition(conditional.WhenTrue)}, {WriteCondition(conditional.WhenFalse)})");
                case ReportExpressionDefinition.SelectCase { ResultKind: ReportComparisonKind.Boolean } choice:
                    return WriteSelectCase(choice, "Object", value => WriteCondition(value));
                case ReportExpressionDefinition.Comparison comparison:
                    return selector is null
                        ? WithValue(WriteOperand(comparison.Left, comparison.Kind), "Object",
                            left => WriteComparison(left, comparison.Right, comparison.Operator, comparison.Kind))
                        : WriteComparison(selector, comparison.Right, comparison.Operator, comparison.Kind);
                case ReportExpressionDefinition.LogicalCondition group:
                    string result = WriteCondition(group.Terms[group.Terms.Count - 1]);
                    string stop = group.StopOn ? "CObj(True)" : "CObj(False)";
                    for (int i = group.Terms.Count - 2; i >= 0; i--) {
                        result = WithValue(WriteCondition(group.Terms[i]), "Object",
                            term => $"If(System.Object.Equals({term}, {stop}), {stop}, {result})");
                    }
                    return result;
                default:
                    throw Unsupported();
            }
        }

        string WriteComparison(string left, ReportExpressionDefinition operand, ReportComparisonOperator operation, ReportComparisonKind kind) =>
            WithValue(WriteOperand(operand, kind), "Object", right => {
                bool boolean = kind == ReportComparisonKind.Boolean;
                string predicate = FormatPositionedComparison(operation, kind,
                    boolean ? $"CBool({left})" : left, boolean ? $"CBool({right})" : right) ?? throw Unsupported();
                return $"CObj({predicate})";
            });

        string WriteOperand(ReportExpressionDefinition operand, ReportComparisonKind kind) {
            if (kind == ReportComparisonKind.OrdinalText) return WriteText(operand);
            if (kind == ReportComparisonKind.Boolean) return WriteCondition(operand);
            if (kind == ReportComparisonKind.Number) return WriteNumber(operand);
            SpendNode();
            if (kind == ReportComparisonKind.Decimal) {
                return operand switch {
                    ReportExpressionDefinition.CurrentCurrency when currentValue is not null => "currentFieldValue",
                    ReportExpressionDefinition.CurrencyLiteral literal =>
                        literal.Value.ToString(CultureInfo.InvariantCulture) + "D",
                    _ => throw Unsupported()
                };
            }
            return kind == ReportComparisonKind.Date ? operand switch {
                ReportExpressionDefinition.FormulaField { CalendarDay: true } field =>
                    WithValue(ReadField(field.Name, typeof(DateTime)), "Object", value => $"CObj(CDate({value}).Date)"),
                ReportExpressionDefinition.FormulaField field => ReadField(field.Name, typeof(DateTime)),
                ReportExpressionDefinition.DateParameter parameter => PositionedDateParameter(binding, parameter.Name),
                ReportExpressionDefinition.CalendarDate date => PositionedCalendarDate(date.Value),
                ReportExpressionDefinition.CurrentDate => $"CDate({PositionedPrintDate(binding)}).Date",
                _ => throw Unsupported()
            } : throw Unsupported();
        }

        string NullCheckField(ReportExpressionDefinition operand) {
            SpendNode();
            string field = operand switch {
                ReportExpressionDefinition.Field input => input.Name,
                ReportExpressionDefinition.FormulaField input => input.Name,
                ReportExpressionDefinition.FormulaNumberField input => input.Name,
                _ => throw Unsupported()
            };
            return ReadScopedField(field);
        }

        string ReadNumberField(string field) {
            _positionedCalculatesNumbers = true;
            return ReadField(field, typeof(double));
        }

        string ReadRequiredNumberField(ReportExpressionDefinition.RequiredNumberField field) {
            string value = field.IntegerOnly ? ReadField(field.Name, typeof(int)) : ReadField(field.Name, typeof(int), typeof(double));
            string accepts = field.IntegerOnly ? "TypeOf input Is Integer" :
                "TypeOf input Is Integer OrElse (TypeOf input Is Double AndAlso Not System.Double.IsNaN(CDbl(input)) " +
                "AndAlso Not System.Double.IsInfinity(CDbl(input)))";
            string message = field.IntegerOnly ? "The Crystal linked expression requires a non-null integer." :
                "The Crystal linked expression requires a non-null finite number.";
            string failure = "System.Threading.Tasks.Task.FromException(Of Double)" +
                $"(New System.InvalidOperationException({VbString(message)})).GetAwaiter().GetResult()";
            return $"(Function(input As Object) If({accepts}, CDbl(input), {failure}))(CObj({value}))";
        }

        string ReadField(string field, params Type[] accepted) {
            if (binding.Dataset.FieldTypes?.TryGetValue(field, out Type? type) != true || !accepted.Contains(type)) throw Unsupported();
            _positionedHasTextLengthLimit |= type == typeof(string);
            return ReadScopedField(field);
        }

        string ReadScopedField(string field) {
            if (scope == PositionedScope.ReportLastRecord) return PositionedReportFooterField(binding, field);
            if (scope is PositionedScope.PageFirstRecord or PositionedScope.PageLastRecord) {
                readsPageRecord = true;
                return ReadPackedPageField(binding, field, location);
            }
            if (scope is not PositionedScope.Detail) throw Unsupported();
            return FieldValue(binding, field);
        }

        string WithValue(string argument, string resultType, Func<string, string> continuation, string? whenNull = null) {
            string variable = NextVariable();
            string fallback = whenNull ?? $"CType(Nothing, {resultType})";
            return CheckLength($"(Function({variable} As Object) If(IsNothing({variable}), {fallback}, " +
                $"{continuation(variable)}))(CObj({argument}))");
        }

        string NextVariable() => "operand" + (++nextVariable).ToString(CultureInfo.InvariantCulture);

        void SpendNode() {
            _token.ThrowIfCancellationRequested();
            if (remaining-- == 0) throw Limit();
        }

        string CheckLength(string code) => code.Length <= MaxPositionedExpressionLength ? code : throw Limit();
        ReportException Limit() => new("RDL_EXPORT_LIMIT", location, "The Crystal scalar formula exceeds the RDL expression limit.");
        ReportException Unsupported() => visibilityFallback is not null ? UnsupportedTextCondition(location)
            : new("RDL_EXPORT_CRYSTAL_EXPRESSION", location,
                "The Crystal scalar formula contains an operand without a qualified RDL translation in this band.");
    }

    private static bool SameSelector(ReportExpressionDefinition left, ReportExpressionDefinition right) =>
        ReferenceEquals(left, right) || (left, right) switch {
            (ReportExpressionDefinition.Field first, ReportExpressionDefinition.Field second) => first.Name == second.Name,
            (ReportExpressionDefinition.FormulaField first, ReportExpressionDefinition.FormulaField second) => first == second,
            (ReportExpressionDefinition.FormulaNumberField first, ReportExpressionDefinition.FormulaNumberField second) => first.Name == second.Name,
            (ReportExpressionDefinition.NumberParameter first, ReportExpressionDefinition.NumberParameter second) => first.Name == second.Name,
            (ReportExpressionDefinition.TextParameter first, ReportExpressionDefinition.TextParameter second) => first.Name == second.Name,
            _ => false
        };
}
