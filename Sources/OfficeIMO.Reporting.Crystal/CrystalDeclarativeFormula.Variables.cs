using OfficeIMO.Reporting.Model;
using FieldType = OfficeIMO.Reporting.Crystal.CrystalSavedFieldType;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    private sealed partial class Parser {
        private const int MaximumVariables = 64;
        private static readonly object CompletedCounter = new();
        private static readonly HashSet<string> BasicReservedNames = new(StringComparer.OrdinalIgnoreCase) {
            "Formula", "Dim", "As", "String", "Double", "Number", "Integer", "Currency", "Boolean", "Time",
            "End", "ElseIf", "Is", "Let", "Rem", "Const", "Function", "Sub", "Return", "With", "Set", "Wend", "Loop"
        };

        private sealed class Variable(string name, int slot, FieldType type, Shape shape, bool global, bool projectNumber) {
            internal bool Global => global;
            internal int Slot => slot;
            internal FieldType Type => type;
            internal Shape Shape => shape;
            internal Operand Load { get; } = new(type, false, (scope, _) => {
                object? value = scope.FormulaLocals![slot];
                if (shape == Shape.Array && value is null) throw UninitializedArray(name);
                if (ReferenceEquals(value, CompletedCounter))
                    throw new ReportException("CRYSTAL_PRINT_UNSUPPORTED", name, "The value of a completed loop counter is unqualified.");
                return value;
            }, Definition: projectNumber ? new ReportExpressionDefinition.LocalNumber(slot) : null);
        }

        private static ReportException UninitializedArray(string name) =>
            new("CRYSTAL_PRINT_UNSUPPORTED", name, "The array declaration has not been evaluated.");

        private int _nextSlot;

        private Variable Declare(string name, FieldType type, Shape shape, bool global = false) {
            Require(_nextSlot < MaximumVariables && !_variables.ContainsKey(name),
                "A variable was declared twice or the formula has too many variables.");
            bool project = _printProperty == CrystalPrintProperty.FontColor && !global && type == FieldType.Number
                && shape == Shape.Scalar && (!_basicSyntax || _formula is not null);
            var variable = new Variable(_name, _nextSlot++, type, shape, global, project);
            _variables.Add(name, variable);
            return variable;
        }

        private static object? InitialValue(Variable variable) =>
            variable.Shape == Shape.Array ? Array.Empty<object>() : variable.Shape == Shape.Range || IsDateType(variable.Type)
                ? null : DefaultValue(variable.Type, string.Empty);

        private Statement ReadDeclaration(int depth, bool global = false, List<string>? initialized = null) {
            string name;
            FieldType type;
            Shape shape;
            Operand? length = null;
            if (_basicSyntax) {
                name = Read(TokenKind.Word);
                shape = Shape.Scalar;
                if (Take(TokenKind.Symbol, "(")) {
                    shape = Shape.Array;
                    if (!Take(TokenKind.Symbol, ")")) {
                        length = Track(ReadValue(depth + 1));
                        IntegerArgument(length, 0, MaximumArrayLength);
                        Expect(TokenKind.Symbol, ")");
                    }
                }
                Expect(TokenKind.Word, "As");
                type = ReadVariableType();
                if (shape == Shape.Scalar && Take(TokenKind.Word, "Range")) shape = Shape.Range;
            } else {
                type = ReadVariableType();
                shape = Take(TokenKind.Word, "Array") ? Shape.Array : Take(TokenKind.Word, "Range") ? Shape.Range : Shape.Scalar;
                name = Read(TokenKind.Word);
            }
            // Older reports already bind local numeric slots named after financial
            // functions (for example Duration). Once declared, references in this
            // scope bind to the slot. An attempt to call the slot still fails.
            bool localNumber = !global && shape == Shape.Scalar && type == FieldType.Number;
            Require(char.IsLetter(name[0]) && (!CrystalFormulaTokens.IsReservedVariableWord(name)
                || localNumber && CrystalFormulaTokens.IsFinancialFunction(name))
                && (!_basicSyntax || !BasicReservedNames.Contains(name)), "The local requires a distinct variable name.");
            if (global) {
                Require(OrderedGlobals is not null && depth == 0 && shape == Shape.Scalar &&
                    (type == FieldType.Number || SharedRole is null && type == FieldType.String),
                    "A global requires a top-level Number or String declaration.");
                if (OrderedGlobals!.TryGetValue(name, out var previous)) {
                    Require(previous == type, "Global declarations disagree on the variable type.");
                } else {
                    OrderedGlobals.Add(name, type);
                }
            }
            // A recurring assignment may read the previous value. A local initializer
            // cannot refer to a slot before it has been assigned.
            var variable = global ? Declare(name, type, shape, global: true) : null;
            var initializer = !_basicSyntax && Take(TokenKind.Symbol, ":=") ? ReadAssignedValue(type, shape, depth) : null;
            if (initialized is not null) {
                Require(type == FieldType.String && shape == Shape.Scalar && initializer is not null,
                    "The text variable must be initialized before it can be read.");
                initialized.Add(name);
                TextVariables!.Add(name);
            }
            variable ??= Declare(name, type, shape);
            if (length is not null) return Resize(variable, length, false);
            if (initializer is not null) return Store(variable, initializer);
            if (global) return new Statement(_ => Control.Continue, Declaration: true);
            if (shape == Shape.Scalar && !IsDateType(type))
                return Store(variable, Constant(type, DefaultValue(type, _name))) with { Declaration = true };
            return new Statement(frame => {
                frame.Values[variable.Slot] = InitialValue(variable);
                return Control.Continue;
            });
        }

        private FieldType ReadVariableType() {
            string word = Read(TokenKind.Word).ToUpperInvariant();
            return (word, _basicSyntax) switch {
                ("NUMBERVAR", false) or ("NUMBER" or "DOUBLE", true) => FieldType.Number,
                ("STRINGVAR", false) or ("STRING", true) => FieldType.String,
                ("BOOLEANVAR", false) or ("BOOLEAN", true) => FieldType.Boolean,
                ("CURRENCYVAR", false) or ("CURRENCY", true) => FieldType.Currency,
                ("TIMEVAR", false) or ("TIME", true) => FieldType.Time,
                ("DATEVAR", false) or ("DATE", true) => FieldType.Date,
                ("DATETIMEVAR", false) or ("DATETIME", true) => FieldType.DateTime,
                _ => throw _tokens.Unsupported(_current.Offset, "The variable type is unsupported.")
            };
        }

        private bool IsAssignment() {
            if (_current.Kind != TokenKind.Word || !_variables.ContainsKey(_current.Text)) return false;
            int index = _tokenIndex + 1;
            if (TokenAt(index) is { Kind: TokenKind.Symbol, Text: "[" }) {
                int level = 1;
                while (level > 0) {
                    var next = TokenAt(++index);
                    if (next.Kind == TokenKind.End) return false;
                    if (next is { Kind: TokenKind.Symbol, Text: "[" }) level++;
                    if (next is { Kind: TokenKind.Symbol, Text: "]" }) level--;
                }
                index++;
            }
            return TokenAt(index) is { Kind: TokenKind.Symbol, Text: ":=" };
        }

        private Variable Target(string name) {
            if (!_variables.TryGetValue(name, out var variable)) throw _tokens.Unsupported(_current.Offset, "Undeclared variable.");
            Require(!_protected.Contains(variable.Slot), "An active loop control or bound variable cannot be reassigned.");
            return variable;
        }

        private Statement ReadAssignment(int depth) {
            var variable = Target(Read(TokenKind.Word));
            if (variable == _formula) _assignsFormula = true;
            Operand? index = null;
            if (variable.Shape == Shape.Array && Take(TokenKind.Symbol, _basicSyntax ? "(" : "["))
                index = Track(ReadIndex(depth, MaximumArrayLength));
            Expect(TokenKind.Symbol, _basicSyntax ? "=" : ":=");
            var value = ReadAssignedValue(variable.Type, index is null ? variable.Shape : Shape.Scalar, depth);
            if (index is null) return Store(variable, value);

            string name = _name;
            return new Statement(frame => {
                if (index.Value(frame.Scope, frame.Token) is not { } position) return Control.Null;
                var array = frame.Values[variable.Slot] as object[] ?? throw UninitializedArray(name);
                int offset = Integer(position, 1, array.Length, name) - 1;
                if (value.Value(frame.Scope, frame.Token) is not { } item) return Control.Null;
                frame.Result = array[offset] = item;
                return Control.Continue;
            }, variable.Type);
        }

        private Operand ReadAssignedValue(FieldType type, Shape shape, int depth) {
            var input = shape switch {
                Shape.Array => ReadArray(depth).Expression,
                Shape.Range => ReadRange(depth).Expression,
                _ when type == FieldType.Boolean => ReadBoolean(depth),
                _ => ReadValue(depth)
            };
            if (shape == Shape.Scalar && type == FieldType.Currency && input.Type == FieldType.Number)
                input = ConvertNumberToCurrency(input);
            Require(input.Type == type, "The expression and its destination have different types.");
            return Track(input);
        }

        private Statement Store(Variable variable, Operand expression) {
            _writesGlobal |= variable.Global;
            bool scalar = variable.Shape == Shape.Scalar;
            return new Statement(frame => {
                if (expression.Value(frame.Scope, frame.Token) is not { } value) return Control.Null;
                if (value is object[] array) {
                    frame.Scope.SpendWork(array.Length);
                    value = array.Clone();
                }
                frame.Result = frame.Values[variable.Slot] = value;
                return Control.Continue;
            }, scalar ? variable.Type : null, scalar ? new Assignment(variable, expression, variable.Global && expression.IncrementedSlot == variable.Slot) : null);
        }

        private Statement ReadResize(int depth) {
            bool preserve = Take(TokenKind.Word, "Preserve");
            var variable = Target(Read(TokenKind.Word));
            Require(variable.Shape == Shape.Array, "ReDim requires an array.");
            Expect(TokenKind.Symbol, _basicSyntax ? "(" : "[");
            var size = Track(ReadValue(depth + 1));
            IntegerArgument(size, 0, MaximumArrayLength);
            Expect(TokenKind.Symbol, _basicSyntax ? ")" : "]");
            return Resize(variable, size, preserve);
        }

        private Statement Resize(Variable variable, Operand size, bool preserve) {
            string name = _name;
            return new Statement(frame => {
                if (size.Value(frame.Scope, frame.Token) is not { } length) return Control.Null;
                int count = Integer(length, 0, MaximumArrayLength, name);
                frame.Scope.SpendWork(count + 1L);
                var result = new object[count];
                int copied = 0;
                if (preserve) {
                    var existing = frame.Values[variable.Slot] as object[] ?? throw UninitializedArray(name);
                    copied = Math.Min(existing.Length, count);
                    Array.Copy(existing, result, copied);
                }
                if (copied < count) {
                    object initial = DefaultValue(variable.Type, name);
                    for (int i = copied; i < count; ++i) result[i] = initial;
                }
                frame.Values[variable.Slot] = result;
                return Control.Continue;
            });
        }
    }
}
