using System.Globalization;
using OfficeIMO.Reporting.Model;
using Token = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.Token;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>Compiles bounded Crystal numeric formulas with local variables, string operands and structured statements.</summary>
internal sealed class CrystalLocalNumberFormula : ReportExpression {
    internal const int MaximumLoopChecks = 100_000;

    private delegate double Number(Invocation state);
    private delegate string Text(Invocation state);
    private delegate void Statement(Invocation state);

    private readonly string _name;
    private readonly string _field;
    private readonly int _localCount;
    private readonly Statement[] _statements;
    private readonly Number _result;

    private CrystalLocalNumberFormula(string name, string source, string field, int localCount,
        Statement[] statements, Number result) : base(source) {
        _name = name;
        _field = field;
        _localCount = localCount;
        _statements = statements;
        _result = result;
        Definition = CrystalCharacterCountPattern.Match(name, source, field);
    }

    internal static CrystalLocalNumberFormula Compile(string name, string source, string field) =>
        new Parser(name, source, field).Compile();

    internal override ReportExpressionDefinition? Definition { get; }

    internal override object? Evaluate(ReportScope scope, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        string? value = (string?)ReportScope.Field(scope.Rows.SingleOrDefault(), _field);
        var state = new Invocation(_name, value, new double[_localCount], scope, cancellationToken);
        try {
            Execute(_statements, state);
            return _result(state);
        } catch (NullFieldValue) {
            // In the native exceptions-for-nulls mode, a null operand terminates the current formula.
            return null;
        }
    }

    private static void Execute(IReadOnlyList<Statement> statements, Invocation state) {
        foreach (var statement in statements) {
            state.SpendWork(1);
            statement(state);
        }
    }

    private sealed class Invocation(string name, string? fieldValue, double[] locals, ReportScope scope, CancellationToken token) {
        private int _loopChecks;

        internal double[] Locals => locals;
        internal string Field => fieldValue ?? throw new NullFieldValue();

        internal double ReadLocal(int slot) => double.IsNaN(locals[slot])
            ? throw new ReportException("CRYSTAL_PRINT_UNSUPPORTED", name, "The value of a completed loop counter is unqualified.")
            : locals[slot];

        internal void SpendWork(int work) {
            token.ThrowIfCancellationRequested();
            scope.SpendWork(work);
        }

        internal void CheckLoop() {
            SpendWork(1);
            if (++_loopChecks > MaximumLoopChecks) {
                throw new ReportException("CRYSTAL_FORMULA_LOOP_LIMIT", name, "The formula exceeded its loop condition limit.");
            }
        }

        internal int Integer(double value) => value >= int.MinValue && value <= int.MaxValue && value == Math.Truncate(value)
            ? (int)value
            : throw new ReportException("CRYSTAL_FORMULA_RANGE", name, "The formula requires a whole number in the supported range.");

        internal double Finite(double value) => !double.IsNaN(value) && !double.IsInfinity(value)
            ? value
            : throw new ReportException("CRYSTAL_FORMULA_RANGE", name, "The calculated report number must be finite.");

        internal string CharacterAt(string text, double position) {
            int index = Integer(position);
            if (index < 1 || index > text.Length) {
                throw new ReportException("CRYSTAL_FORMULA_RANGE", name, "The formula's string subscript is outside the value.");
            }
            return text.Substring(index - 1, 1);
        }
    }

    private sealed class NullFieldValue : Exception;

    private sealed class Parser {
        private const int MaxDepth = 32;
        private readonly string _name;
        private readonly string _source;
        private readonly string _field;
        private readonly CrystalFormulaTokens _tokens;
        private readonly Dictionary<string, int> _locals = new(StringComparer.OrdinalIgnoreCase);
        private readonly HashSet<int> _protectedLocals = new();
        private HashSet<int>? _referencedLocals;
        private Token _current;
        private Token _next;

        internal Parser(string name, string source, string field) {
            (_name, _source, _field) = (name, source, field);
            _tokens = new CrystalFormulaTokens(source, name);
            _current = _tokens.Read();
            _next = _tokens.Read();
        }

        internal CrystalLocalNumberFormula Compile() {
            var statements = new List<Statement>();
            while (Take("Local")) {
                Expect("NumberVar");
                string variable = Read(TokenKind.Word);
                if (variable.ToUpperInvariant() is "LOCAL" or "NUMBERVAR" or "FOR" or "TO" or "STEP"
                    or "DO" or "IF" or "THEN" or "ELSE" or "LENGTH") {
                    throw Error("A reserved word cannot be declared as a local variable.");
                }
                int slot = _locals.Count;
                Number initializer = Take(":=") ? ReadNumber(0) : _ => 0d;
                if (_locals.ContainsKey(variable)) throw Error("A local variable is declared more than once.");
                _locals.Add(variable, slot);
                Expect(";");
                statements.Add(state => state.Locals[slot] = initializer(state));
            }
            while (Is("For") || Is("If") || _next is { Kind: TokenKind.Symbol, Text: ":=" }) {
                statements.Add(ReadStatement(0));
                Expect(";");
            }
            var result = ReadNumber(0);
            if (_current.Kind != TokenKind.End) throw Error("Unexpected content after the formula result.");
            return new CrystalLocalNumberFormula(_name, _source, _field, _locals.Count, statements.ToArray(), result);
        }

        private Statement ReadStatement(int depth) {
            CheckDepth(depth);
            if (Take("For")) {
                int slot = ReadLocal();
                if (!_protectedLocals.Add(slot)) throw Error("An active loop control or bound variable cannot be reassigned.");
                Expect(":=");
                Number start = ReadNumber(depth + 1);
                Expect("To");
                var bounds = new HashSet<int>();
                _referencedLocals = bounds;
                Number end = ReadNumber(depth + 1);
                Number step = Take("Step") ? ReadNumber(depth + 1) : _ => 1d;
                _referencedLocals = null;
                if (bounds.Contains(slot)) throw Error("A loop bound cannot reference its own counter in this profile.");
                Expect("Do");
                // The qualified loop has invariant bounds. Keep captured variables immutable inside the body.
                var addedBounds = new List<int>();
                foreach (int bound in bounds) {
                    if (_protectedLocals.Add(bound)) addedBounds.Add(bound);
                }
                var body = ReadBlock(depth + 1);
                foreach (int bound in addedBounds) _protectedLocals.Remove(bound);
                _protectedLocals.Remove(slot);
                string formulaName = _name;
                return state => {
                    long current = state.Integer(start(state));
                    long last = state.Integer(end(state));
                    int increment = state.Integer(step(state));
                    if (increment == 0) throw new ReportException("CRYSTAL_FORMULA_RANGE", formulaName, "A loop step cannot be zero.");
                    while (true) {
                        state.CheckLoop();
                        if (increment > 0 ? current > last : current < last) {
                            // No native evidence qualifies a read of the counter after its loop has completed.
                            state.Locals[slot] = double.NaN;
                            break;
                        }
                        state.Locals[slot] = current;
                        Execute(body, state);
                        current += increment;
                    }
                };
            }
            if (Take("If")) {
                Expect("(");
                Text left = ReadText(depth + 1);
                Expect("=");
                Text right = ReadText(depth + 1);
                Expect(")");
                Expect("Then");
                var whenTrue = ReadBlock(depth + 1);
                var whenFalse = Take("Else") ? ReadBlock(depth + 1) : Array.Empty<Statement>();
                return state => {
                    string a = left(state);
                    string b = right(state);
                    state.SpendWork(Math.Min(a.Length, b.Length));
                    Execute(string.Equals(a, b, StringComparison.Ordinal) ? whenTrue : whenFalse, state);
                };
            }

            int target = ReadLocal();
            if (_protectedLocals.Contains(target)) throw Error("An active loop control or bound variable cannot be reassigned.");
            Expect(":=");
            var value = ReadNumber(depth + 1);
            return state => state.Locals[target] = value(state);
        }

        private Statement[] ReadBlock(int depth) {
            Expect("(");
            var statements = new List<Statement>();
            while (!Take(")")) {
                statements.Add(ReadStatement(depth));
                if (!Is(")")) Expect(";");
            }
            return statements.ToArray();
        }

        private Number ReadNumber(int depth) {
            CheckDepth(depth);
            Number first = ReadNumberTerm(depth);
            if (!Is("+") && !Is("-")) return first;
            var rest = new List<(bool Add, Number Value)>();
            while (Is("+") || Is("-")) {
                bool add = Take("+");
                if (!add) Expect("-");
                rest.Add((add, ReadNumberTerm(depth)));
            }
            var terms = rest.ToArray();
            return state => {
                double result = first(state);
                foreach (var term in terms) {
                    state.SpendWork(1);
                    double value = term.Value(state);
                    result = state.Finite(term.Add ? result + value : result - value);
                }
                return result;
            };
        }

        private Number ReadNumberTerm(int depth) {
            CheckDepth(depth);
            if (Take("-")) {
                Number operand = ReadNumberTerm(depth + 1);
                return state => -operand(state);
            }
            if (Take("(")) {
                Number group = ReadNumber(depth + 1);
                Expect(")");
                return group;
            }
            if (Take("Length")) {
                Expect("(");
                Text argument = ReadText(depth + 1);
                Expect(")");
                return state => argument(state).Length;
            }
            if (_current.Kind == TokenKind.Integer) {
                if (!int.TryParse(Read(TokenKind.Integer), NumberStyles.None, CultureInfo.InvariantCulture, out int number)) {
                    throw Error("The number is outside the supported integer range.");
                }
                return _ => number;
            }
            int slot = ReadLocal();
            return state => state.ReadLocal(slot);
        }

        private Text ReadText(int depth) {
            Text text;
            if (_current.Kind == TokenKind.String) {
                string constant = Read(TokenKind.String);
                text = _ => constant;
            } else {
                if (!string.Equals(Read(TokenKind.Field), _field, StringComparison.Ordinal)) {
                    throw Error("The formula references a field outside its native dependency list.");
                }
                text = state => state.Field;
            }
            if (!Take("[")) return text;
            var position = ReadNumber(depth + 1);
            Expect("]");
            return state => state.CharacterAt(text(state), position(state));
        }

        private int ReadLocal() {
            string variable = Read(TokenKind.Word);
            if (!_locals.TryGetValue(variable, out int slot)) throw Error("The formula uses an undeclared local variable.");
            _referencedLocals?.Add(slot);
            return slot;
        }

        private bool Is(string text) => _current.Kind is TokenKind.Word or TokenKind.Symbol
            && string.Equals(_current.Text, text, StringComparison.OrdinalIgnoreCase);

        private bool Take(string text) {
            if (!Is(text)) return false;
            Advance();
            return true;
        }

        private void Expect(string token) {
            if (!Take(token)) throw Error($"Expected '{token}'.");
        }

        private string Read(TokenKind kind) {
            if (_current.Kind != kind) throw Error($"Expected a {kind.ToString().ToLowerInvariant()} token.");
            string text = _current.Text;
            Advance();
            return text;
        }

        private void Advance() {
            _current = _next;
            _next = _tokens.Read();
        }

        private void CheckDepth(int depth) {
            if (depth > MaxDepth) throw Error("The formula exceeds the expression nesting limit.");
        }

        private ReportException Error(string message) => _tokens.Unsupported(_current.Offset, message);
    }
}
