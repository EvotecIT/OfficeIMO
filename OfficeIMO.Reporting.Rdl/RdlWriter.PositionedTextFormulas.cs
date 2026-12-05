using System.Globalization;
using System.Text;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Rdl;

internal sealed partial class RdlWriter {
    private string WritePositionedTextFormula(ReportExpressionDefinition expression, PositionedBinding binding,
        PositionedScope scope, string location) {
        int remaining = 256;
        int nextVariable = 0;
        return WriteText(expression);

        string WriteText(ReportExpressionDefinition value) {
            SpendNode();
            return CheckLength(value switch {
                ReportExpressionDefinition.Literal text => VbString(text.Text),
                ReportExpressionDefinition.FormulaField field => $"CStr({ReadField(field.Name, typeof(string))})",
                ReportExpressionDefinition.Field field => $"CStr({ReadField(field.Name, typeof(string))})",
                ReportExpressionDefinition.TextConcatenation text => WriteConcat(text),
                ReportExpressionDefinition.TextSwitch choice => WriteSwitch(choice),
                _ => throw Unsupported()
            });
        }

        string WriteConcat(ReportExpressionDefinition.TextConcatenation text) =>
            CaptureArguments(text.Terms.Select(WriteText), "System.String.Concat(DirectCast(captured.ToArray(GetType(String)), String()))");

        string WriteSwitch(ReportExpressionDefinition.TextSwitch choice) {
            if (choice.Cases.Count == 0) return WriteText(choice.Fallback);
            if (choice.Cases[0].Test is ReportExpressionDefinition.Comparison first && choice.Cases.All(item =>
                item.Test is ReportExpressionDefinition.Comparison test && test.Kind == first.Kind && SameSelector(test.Left, first.Left))) {
                // Language and caption tables share a selector. Bind it once, including when it is itself a Switch.
                return WithValue(WriteOperand(first.Left, first.Kind), "String", WriteCases);
            }
            return WriteCases(null);

            string WriteCases(string? selector) =>
                CaptureArguments(Arguments(selector), "CStr(captured(captured.IndexOf(CObj(True)) + 1))");

            IEnumerable<string> Arguments(string? selector) {
                foreach (var (test, value) in choice.Cases) {
                    yield return WriteCondition(test, selector);
                    yield return WriteText(value);
                }
                yield return "True";
                yield return WriteText(choice.Fallback);
            }
        }

        string CaptureArguments(IEnumerable<string> arguments, string result) {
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
                $"CType(Nothing, String), {result}))({source}, New System.Collections.ArrayList())");
        }

        string WriteCondition(ReportExpressionDefinition predicate, string? selector = null) {
            SpendNode();
            switch (predicate) {
                case ReportExpressionDefinition.BooleanLiteral literal:
                    return literal.Value ? "CObj(True)" : "CObj(False)";
                case ReportExpressionDefinition.Comparison comparison:
                    return selector is null
                        ? WithValue(WriteOperand(comparison.Left, comparison.Kind), "Object", CompareRight)
                        : CompareRight(selector);

                    string CompareRight(string left) => WithValue(WriteOperand(comparison.Right, comparison.Kind), "Object",
                        right => $"CObj({FormatPositionedComparison(comparison, left, right) ?? throw Unsupported()})");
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

        string WriteOperand(ReportExpressionDefinition operand, ReportComparisonKind kind) {
            if (kind == ReportComparisonKind.OrdinalText) return WriteText(operand);
            if (kind == ReportComparisonKind.Boolean) return WriteCondition(operand);
            SpendNode();
            return kind == ReportComparisonKind.Number ? operand switch {
                ReportExpressionDefinition.IntegerLiteral number => number.Value.ToString(CultureInfo.InvariantCulture),
                ReportExpressionDefinition.NumberParameter parameter => ParameterValue(binding, parameter.Name),
                ReportExpressionDefinition.Field field => ReadField(field.Name, typeof(short), typeof(int)),
                _ => throw Unsupported()
            } : throw Unsupported();
        }

        string ReadField(string field, params Type[] accepted) {
            if (binding.Dataset.FieldTypes?.TryGetValue(field, out Type? type) != true || !accepted.Contains(type)) throw Unsupported();
            _positionedHasTextLengthLimit |= type == typeof(string);
            return scope == PositionedScope.ReportLastRecord ? PositionedReportFooterField(binding, field) : FieldValue(binding, field);
        }

        string WithValue(string argument, string resultType, Func<string, string> continuation) {
            string variable = NextVariable();
            return BindNonNull(variable, argument, resultType, continuation(variable));
        }

        string BindNonNull(string variable, string argument, string resultType, string continuation) =>
            CheckLength($"(Function({variable} As Object) If(IsNothing({variable}), CType(Nothing, {resultType}), " +
                $"{continuation}))(CObj({argument}))");

        string NextVariable() => "operand" + (++nextVariable).ToString(CultureInfo.InvariantCulture);

        void SpendNode() {
            _token.ThrowIfCancellationRequested();
            if (remaining-- == 0) throw Limit();
        }

        string CheckLength(string code) => code.Length <= MaxPositionedExpressionLength ? code : throw Limit();
        ReportException Limit() => new("RDL_EXPORT_LIMIT", location, "The Crystal text formula exceeds the RDL expression limit.");
        ReportException Unsupported() => new("RDL_EXPORT_CRYSTAL_EXPRESSION", location,
            "The Crystal text formula contains an operand without a qualified RDL translation in this band.");
    }

    private static bool SameSelector(ReportExpressionDefinition left, ReportExpressionDefinition right) =>
        ReferenceEquals(left, right) || (left, right) switch {
            (ReportExpressionDefinition.Field first, ReportExpressionDefinition.Field second) => first.Name == second.Name,
            (ReportExpressionDefinition.FormulaField first, ReportExpressionDefinition.FormulaField second) => first.Name == second.Name,
            (ReportExpressionDefinition.NumberParameter first, ReportExpressionDefinition.NumberParameter second) => first.Name == second.Name,
            _ => false
        };
}
