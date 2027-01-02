using OfficeIMO.Reporting.Model;
using FieldType = OfficeIMO.Reporting.Crystal.CrystalSavedFieldType;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    internal const int MaximumLoopChecks = 100_000;

    private sealed partial class Parser {
        private enum Control { Continue, Null, ExitFor, ExitWhile, ExitDo }
        private sealed record Assignment(Variable Target, Operand Source, bool Ordinal);
        private sealed record Statement(Func<Invocation, Control> Run, FieldType? Type = null, Assignment? Projection = null,
            bool Declaration = false, ReportExpressionDefinition? Result = null);

        // A compiled program may be shared by rows and by runs. Only this invocation
        // owns the mutable slots. Nested formulas get their own slots and the same work allowance.
        private sealed class Invocation {
            private int _remainingChecks;
            private readonly string _name;
            internal readonly ReportScope Scope;
            internal readonly CancellationToken Token;
            internal readonly object?[] Values;
            internal object? Result;

            internal Invocation(string name, ReportScope scope, CancellationToken token, int slots, int loopChecks) {
                _name = name;
                _remainingChecks = loopChecks;
                Token = token;
                Values = new object?[slots];
                Scope = scope.WithFormulaLocals(Values);
            }

            internal Control Execute(Statement step) {
                Token.ThrowIfCancellationRequested();
                Scope.SpendWork(1);
                return step.Run(this);
            }

            internal void CheckLoop() {
                Token.ThrowIfCancellationRequested();
                Scope.SpendWork(1);
                if (--_remainingChecks < 0)
                    throw new ReportException("CRYSTAL_FORMULA_LOOP_LIMIT", _name, "The formula exceeded its loop condition limit.");
            }
        }

        private readonly Dictionary<string, Variable> _variables = new(StringComparer.OrdinalIgnoreCase);
        private readonly Stack<Control> _loops = new();
        private readonly HashSet<int> _protected = [];
        private HashSet<int>? _readingBounds;
        private int _loopLimit = MaximumLoopChecks;
        private int _programDepth;
        private int _statementDepth;
        private string? _textBinding;
        private bool _requiresRows;
        private PrintFields _programPrint;
        private Variable? _formula;
        private bool _assignsFormula;

        private Operand Track(Operand input) {
            _requiresRows |= input.RequiresDetailRows;
            _programPrint |= input.PrintUsage;
            TrackDepth(input.Depth);
            return input;
        }

        private Operand ReadProgram(FieldType type) {
            if (_basicSyntax) {
                ReadBasicSeparators();
                _formula = Declare("Formula", type, Shape.Scalar);
            }
            if (OrderedGlobals is not null && !IsReadPass) {
                Expect(TokenKind.Word, "WhilePrintingRecords");
                EndStatement();
            }
            bool early = Take(TokenKind.Word, "BeforeReadingRecords");
            bool reading = early || Take(TokenKind.Word, "WhileReadingRecords");
            Require(!reading || _printProperty is null, "Display properties need the current printed value.");
            Require(!reading || OrderedGlobals is null || IsReadPass && !early, "A formula can have only one evaluation time.");
            bool printing = OrderedGlobals is null && !reading && Take(TokenKind.Word, "WhilePrintingRecords");
            if (printing) _programPrint |= PrintFields.ExplicitPrint;
            if (reading || printing) EndStatement();

            var predecessors = new List<Operand>();
            while (Take(TokenKind.Word, "EvaluateAfter")) {
                Expect(TokenKind.Symbol, "(");
                string dependency = Read(TokenKind.Field);
                Require(dependency.Length > 1 && dependency[0] == '@' && OrderedGlobals is null,
                    "EvaluateAfter needs a formula in the same report.");
                predecessors.Add(Track(ResolveReference(dependency)));
                Expect(TokenKind.Symbol, ")");
                EndStatement();
            }
            if (Take(TokenKind.Word, "Option")) {
                Expect(TokenKind.Word, "Loop");
                int requested = ReadInteger();
                Require(requested > 0, "The loop condition limit must be positive.");
                _loopLimit = Math.Min(MaximumLoopChecks, requested);
                EndStatement();
            }
            var body = ReadBlock(0);
            Require(!reading || _programPrint == PrintFields.None && (!early || !_requiresRows),
                "The formula depends on values unavailable at its evaluation time.");
            if (_basicSyntax) Require(_assignsFormula, "A Basic formula must assign its result.");
            else Require(body.Type == type, "The final expression differs from the native result type.");

            string name = _name;
            int slots = _nextSlot, limit = _loopLimit;
            var output = _formula;
            int? textCapacity = OrderedTextCapacity;
            var globals = _variables.Values.Where(variable => variable.Global).ToArray();
            bool ordinal = SharedRole is null && !IsReadPass && body.Projection is { Ordinal: true } increment && (output is null || increment.Target == output);
            if (OrderedGlobals is not null) {
                // Print programs can run with or without a column. The producer's
                // field flag and full dependency list are checked by the binder.
                bool validRows = IsReadPass ? _requiresRows : SharedRole is null || _requiresRows == (SharedRole == SharedNumberRole.Update);
                Require(globals.Length > 0 && _programPrint == PrintFields.None && validRows,
                    "The program reads values unavailable at its evaluation time.");
                if (SharedRole is { } role) {
                    Require(globals.Length == 1 && _writesGlobal == (role != SharedNumberRole.Total),
                        "The shared variable must be written by the header and detail only.");
                }
                Ordered = new OrderedProgram(globals.Length, Run);
            }
            var definition = predecessors.Count > 0 || printing || textCapacity is not null ? null : ordinal ? new ReportExpressionDefinition.DetailRecordNumber()
                : _printProperty == CrystalPrintProperty.FontColor && body.Result is { } color ? color
                : output is null && type == FieldType.Number && _textBinding is not null
                    ? CrystalCharacterCountExport.Match(_lookahead, _textBinding)
                    : body.Projection is { } result && result.Target == output ? result.Source.Definition : null;

            return new Operand(type, _requiresRows, (scope, token) => Run(scope, Array.Empty<object?>(), token),
                _programDepth + 1, _programPrint, Definition: definition);

            object? Run(ReportScope scope, object?[] state, CancellationToken token) {
                foreach (var predecessor in predecessors) {
                    token.ThrowIfCancellationRequested();
                    scope.SpendWork(1);
                    predecessor.Value(scope, token);
                }
                var frame = new Invocation(name, scope, token, slots, limit);
                if (output is not null) frame.Values[output.Slot] = InitialValue(output);
                for (int i = 0; i < globals.Length; i++) {
                    var global = globals[i];
                    frame.Values[global.Slot] = state[i] ?? InitialValue(global);
                }
                // A null operand ends the invocation without committing a partial update.
                if (frame.Execute(body) == Control.Null) return null;
                object? value = output is null ? frame.Result : frame.Values[output.Slot];
                if (textCapacity is int maximum && value is string resultText) {
                    if (resultText.Length > maximum)
                        throw new ReportException("CRYSTAL_FORMULA_RANGE", name, "The result exceeds the declared text capacity.");
                    scope.SpendWork(resultText.Length);
                }
                for (int i = 0; i < globals.Length; i++) {
                    object? next = frame.Values[globals[i].Slot];
                    if (next is string text) scope.SpendWork(text.Length);
                    state[i] = next;
                }
                if (ordinal && value is double position) return checked((int)position);
                return value;
            }
        }

        private void EndStatement() {
            if (_basicSyntax) ExpectBasicSeparator();
            else Expect(TokenKind.Symbol, ";");
        }

        // Include enclosing statement frames when the deepest operand is itself
        // a formula. The syntax limit applies separately to each source.
        private void TrackDepth(int operandDepth) =>
            _programDepth = Math.Max(_programDepth, _statementDepth + operandDepth);

        private Statement ReadBlock(int depth) => ReadNested(depth, block: true);
        private Statement ReadStatement(int depth) => ReadNested(depth, block: false);

        private Statement ReadNested(int depth, bool block) {
            _statementDepth++;
            TrackDepth(0);
            try {
                return block ? ReadBlockBody(depth) : ReadStatementBody(depth);
            } finally {
                _statementDepth--;
            }
        }

        private Statement ReadBlockBody(int depth) {
            Require(depth < MaximumSyntaxDepth, "The statement nesting limit was exceeded.");
            var statements = new List<Statement>();
            List<string>? temporary = null;
            while (_current.Kind != TokenKind.End && !IsBlockEnd()) {
                var step = TextVariables is not null && AtWord("StringVar")
                    ? ReadDeclaration(depth, initialized: temporary ??= []) : ReadStatement(depth);
                statements.Add(step);
                if (_current.Kind == TokenKind.End || !_basicSyntax && _current is { Kind: TokenKind.Symbol, Text: ")" }) break;
                EndStatement();
            }
            if (temporary is not null) foreach (string name in temporary) _variables.Remove(name);
            if (statements.Count == 1) return statements[0];
            if (statements.Count == 0) return new Statement(_ => Control.Continue);

            // Export through direct aliases only. Never collapse an executable block into an
            // assignment when it may be invoked as a nested branch with side effects.
            Assignment? projection = null;
            if (depth == 0) {
                foreach (var statement in statements) {
                    if (statement.Declaration) continue;
                    if (statement.Projection is not { } next || projection is not null && !ReferenceEquals(next.Source, projection.Target.Load)) {
                        projection = null;
                        break;
                    }
                    projection = projection is null ? next : projection with { Target = next.Target };
                }
            }

            return new Statement(frame => {
                foreach (var statement in statements) {
                    var control = frame.Execute(statement);
                    if (control != Control.Continue) return control;
                }
                return Control.Continue;
            }, statements[statements.Count - 1].Type, projection, Result: depth == 0 && _printProperty == CrystalPrintProperty.FontColor
                ? BindColorLocals(statements) : null);
        }

        // A straight-line local program is an ordered list of assignments
        // followed by a result. Keep even unused assignments: their value
        // may be null or their evaluation may fail. Never inline local reads,
        // which would repeat work and could duplicate a tree exponentially.
        private ReportExpressionDefinition? BindColorLocals(List<Statement> statements) {
            var last = statements[statements.Count - 1];
            var result = _basicSyntax
                ? last.Projection is { } assignment && assignment.Target == _formula ? assignment.Source.Definition : null
                : last.Result;
            int end = statements.Count - 1;
            if (result is null || end > MaximumVariables) return null;
            // A final local read may just name the immediately preceding
            // assignment. Consume only that chain, in reverse order. A write
            // to a different variable cannot be skipped, even if never read.
            while (result is ReportExpressionDefinition.LocalNumber local && end > 0) {
                if (statements[end - 1].Projection is not { } previous || previous.Target.Slot != local.Slot
                    || previous.Target.Global || previous.Source.Definition is not { } source) return null;
                end--;
                result = source;
            }
            if (end == 0) return result;
            if (result is not ReportExpressionDefinition.ConditionalNumber) return null;
            var bindings = new (int, ReportExpressionDefinition)[end];
            for (int i = 0; i < bindings.Length; i++) {
                if (statements[i].Projection is not { } store || store.Target.Load.Definition is not ReportExpressionDefinition.LocalNumber slot
                    || store.Source.Definition is not { } value) return null;
                bindings[i] = (slot.Slot, value);
            }
            return new ReportExpressionDefinition.NumberBindings(bindings, result);
        }

        private bool IsBlockEnd() => _basicSyntax
            ? AtWord("End") || AtWord("Else") || AtWord("ElseIf") || AtWord("Case") || AtWord("Loop")
                || AtWord("Next") || AtWord("Wend")
            : _current is { Kind: TokenKind.Symbol, Text: ")" };

        private Statement ReadStatementBody(int depth) {
            Require(depth < MaximumSyntaxDepth, "The statement nesting limit was exceeded.");
            if (_basicSyntax ? Take(TokenKind.Word, "Dim") : Take(TokenKind.Word, "Local")) return ReadDeclaration(depth);
            if (Take(TokenKind.Word, SharedRole is null ? "Global" : "Shared")) return ReadDeclaration(depth, global: true);
            if (Take(TokenKind.Word, "ReDim")) return ReadResize(depth);
            if (Take(TokenKind.Word, "For")) return ReadFor(depth + 1);
            if (Take(TokenKind.Word, "While")) return ReadWhile(depth + 1);
            if (Take(TokenKind.Word, "Do")) return ReadDo(depth + 1);
            if (Take(TokenKind.Word, "Exit")) return ReadExit();
            if (Take(TokenKind.Word, "If")) return ReadBranch(depth + 1);
            if (Take(TokenKind.Word, "Select")) return ReadSelection(depth + 1);
            if (_basicSyntax) {
                Take(TokenKind.Word, "Let");
                return ReadAssignment(depth);
            }
            if (_current is { Kind: TokenKind.Symbol, Text: "(" } && !StartsGroupedOperand()) {
                Advance();
                var block = ReadBlock(depth + 1);
                Expect(TokenKind.Symbol, ")");
                return block;
            }
            if (IsAssignment()) return ReadAssignment(depth);
            var expression = Track(ReadArgumentValue(depth));
            return new Statement(frame =>
                (frame.Result = expression.Value(frame.Scope, frame.Token)) is null ? Control.Null : Control.Continue, expression.Type, Result: expression.Definition);
        }
    }
}
