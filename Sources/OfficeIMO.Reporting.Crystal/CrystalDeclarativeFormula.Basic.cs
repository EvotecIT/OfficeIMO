using OfficeIMO.Reporting.Model;
using FieldType = OfficeIMO.Reporting.Crystal.CrystalSavedFieldType;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    private sealed partial class Parser {
        private void ExpectBasicSeparator() {
            Require(_current.Kind == TokenKind.Separator, "The Basic formula requires a statement boundary.");
            ReadBasicSeparators();
        }

        private void ReadBasicSeparators() {
            while (_current.Kind == TokenKind.Separator) Advance();
        }

        private Condition ReadTest(int depth) {
            var condition = ReadCondition(depth);
            _requiresRows |= condition.RequiresDetailRows;
            _programPrint |= condition.PrintUsage;
            TrackDepth(condition.Depth);
            return condition;
        }

        private Statement ReadBranch(int depth) {
            var condition = ReadTest(depth);
            Expect(TokenKind.Word, "Then");
            if (!_basicSyntax || _current is not { Kind: TokenKind.Separator, Text: "\n" }) {
                var positive = ReadStatement(depth);
                var negative = Take(TokenKind.Word, "Else") ? ReadStatement(depth) : null;
                return Branch(condition, positive, negative);
            }

            var branches = new List<(Condition Test, Statement Body)>();
            while (true) {
                Require(branches.Count < MaximumEvaluationDepth, "The formula has too many ElseIf branches.");
                ExpectBasicSeparator();
                branches.Add((condition, ReadBlock(depth)));
                if (!Take(TokenKind.Word, "ElseIf")) break;
                condition = ReadTest(depth);
                Expect(TokenKind.Word, "Then");
            }
            Statement? fallback = null;
            if (Take(TokenKind.Word, "Else")) {
                ExpectBasicSeparator();
                fallback = ReadBlock(depth);
            }
            Expect(TokenKind.Word, "End");
            Expect(TokenKind.Word, "If");
            if (fallback?.Projection is { } result && branches.All(arm => arm.Body.Projection?.Target == result.Target)) {
                var value = result.Source;
                for (int i = branches.Count - 1; i >= 0; --i)
                    value = Conditional(branches[i].Test, branches[i].Body.Projection!.Source, value);
                return Store(result.Target, Track(value));
            }

            // ElseIf arms are siblings. Never recurse through earlier failed
            // tests to reach a nested block or an invoked formula.
            return new Statement(frame => {
                foreach (var arm in branches) {
                    frame.Token.ThrowIfCancellationRequested();
                    frame.Scope.SpendWork(1);
                    if (arm.Test.Evaluate(frame.Scope, frame.Token) is not bool outcome) return Control.Null;
                    if (outcome) return frame.Execute(arm.Body);
                }
                return fallback is null ? Control.Continue : frame.Execute(fallback);
            });
        }

        private Statement Branch(Condition test, Statement positive, Statement? negative) {
            // A branch whose only effect is to assign one variable is also an editable expression.
            if (positive.Projection is { } yes && negative?.Projection is { } no && yes.Target == no.Target)
                return Store(yes.Target, Track(Conditional(test, yes.Source, no.Source)));
            var type = negative is null || positive.Type == negative.Type ? positive.Type : null;
            var result = _printProperty == CrystalPrintProperty.FontColor && type == FieldType.Number
                && test.Definition is { } predicate && positive.Result is { } whenTrue && negative?.Result is { } whenFalse
                ? new ReportExpressionDefinition.ConditionalNumber(predicate, whenTrue, whenFalse) : null;
            string name = _name;
            return new Statement(frame => {
                if (test.Evaluate(frame.Scope, frame.Token) is not bool outcome) return Control.Null;
                if (outcome) return frame.Execute(positive);
                if (negative is not null) return frame.Execute(negative);
                if (type.HasValue) frame.Result = IsDateType(type.Value) ? null : DefaultValue(type.Value, name);
                return Control.Continue;
            }, type, Result: result);
        }

        private Statement ReadSelection(int depth) {
            if (_basicSyntax) Expect(TokenKind.Word, "Case");
            var selector = Track(ReadValue(depth));
            if (selector.Type == FieldType.Currency) selector = CurrencyOperand(selector);
            if (_basicSyntax) ExpectBasicSeparator();
            var cases = new List<(IReadOnlyList<CaseMatch> Matches, Statement Body)>();
            Statement? fallback = null;
            while (Take(TokenKind.Word, "Case")) {
                if (_basicSyntax && Take(TokenKind.Word, "Else")) {
                    ExpectBasicSeparator();
                    fallback = ReadBlock(depth);
                    break;
                }
                var matches = ReadCaseMatches(selector.Type, depth);
                if (_basicSyntax) ExpectBasicSeparator();
                else Expect(TokenKind.Symbol, ":");
                cases.Add((matches, _basicSyntax ? ReadBlock(depth) : ReadStatement(depth)));
            }
            Require(cases.Count > 0, "Select needs a case to compare.");
            if (_basicSyntax) {
                Expect(TokenKind.Word, "End");
                Expect(TokenKind.Word, "Select");
            } else if (Take(TokenKind.Word, "Default")) {
                Expect(TokenKind.Symbol, ":");
                fallback = ReadStatement(depth);
            }
            if (fallback?.Projection is { } result && cases.All(arm => arm.Body.Projection?.Target == result.Target)) {
                var assignments = cases.Select(arm => new CaseArm(arm.Matches, arm.Body.Projection!.Source)).ToArray();
                return Store(result.Target, Track(SelectCase(selector, assignments, result.Source)));
            }

            // SelectCase evaluates the selector once, even with multiple comparisons per arm.
            var indices = cases.Select((arm, index) => new CaseArm(arm.Matches, IntegerConstant(index))).ToArray();
            var choose = Track(SelectCase(selector, indices, IntegerConstant(-1)));
            FieldType? type = cases[0].Body.Type;
            if (cases.Any(arm => arm.Body.Type != type) || fallback is not null && fallback.Type != type) type = null;
            string name = _name;
            return new Statement(frame => {
                if (choose.Value(frame.Scope, frame.Token) is not double index) return Control.Null;
                if (index >= 0) return frame.Execute(cases[(int)index].Body);
                if (fallback is not null) return frame.Execute(fallback);
                if (type.HasValue) frame.Result = IsDateType(type.Value) ? null : DefaultValue(type.Value, name);
                return Control.Continue;
            }, type);
        }
    }
}
