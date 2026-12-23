using System.Globalization;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Scans one scalar operand from <paramref name="position"/>: an error literal, or text up to the next
        /// top-level operator or closing parenthesis. Shared by the interpreting parser and the compiler, so both
        /// split an expression at the same places.
        /// </summary>
        private static bool TryScanScalarAtom(string text, ref int position, out int start, out string? errorLiteral) {
            errorLiteral = null;
            start = position;
            if (text[start] == '#') {
                foreach (string error in ScalarFormulaParser.ScalarErrorLiterals) {
                    if (text.Length - start >= error.Length && string.Compare(text, start, error, 0, error.Length, StringComparison.OrdinalIgnoreCase) == 0) {
                        position += error.Length;
                        errorLiteral = error;
                        return true;
                    }
                }
            }
            int parentheses = 0, brackets = 0;
            char quote = '\0';
            while (position < text.Length) {
                char ch = text[position];
                if (quote == '\0' && brackets > 0 && ch == '\'' && position + 1 < text.Length) {
                    position += 2;
                    continue;
                }
                if (quote != '\0') {
                    if (ch == quote) {
                        if (position + 1 < text.Length && text[position + 1] == quote) {
                            position += 2;
                            continue;
                        }
                        quote = '\0';
                    }
                } else if (brackets == 0 && (ch == '"' || ch == '\'')) {
                    quote = ch;
                } else if (ch == '[') { brackets++; }
                else if (ch == ']') { if (--brackets < 0) return false; }
                else if (brackets == 0) {
                    if (ch == '(') { if (++parentheses > 128) return false; }
                    else if (ch == ')') { if (parentheses == 0) break; parentheses--; }
                    else if (parentheses == 0 && ScalarFormulaParser.IsOperator(ch)) {
                        // A sign in a scientific numeric literal belongs to the literal.
                        bool exponentSign = (ch == '+' || ch == '-') && position > start
                            && (text[position - 1] == 'e' || text[position - 1] == 'E')
                            && OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(text.Substring(start, position - start - 1), NumberStyles.Float, CultureInfo.InvariantCulture, out double _);
                        if (!exponentSign) break;
                    }
                }
                position++;
            }
            return quote == '\0' && parentheses == 0 && brackets == 0 && start != position;
        }

        /// <summary>
        /// What a compiled node does. An atom's kind also says what its text is when that alone decides how operand
        /// resolution reads it: an unqualified cell address, a shape cell (see <see cref="ExcelFormulaShape"/>), a quoted
        /// text literal or a plain decimal number. Every other atom is resolved from its text.
        /// </summary>
        private enum ScalarExpressionNodeKind : byte {
            Atom,
            CellReference,
            ShapeCellReference,
            TextLiteral,
            Number,
            Error,
            Unary,
            Parentheses,
            Chain
        }

        /// <summary>One operator of a chain: a binary operator with its right operand, or <c>%</c> without one.</summary>
        private readonly struct ScalarExpressionStep {
            internal ScalarExpressionStep(string @operator, ScalarExpressionNode? right) {
                Operator = @operator;
                Right = right;
            }

            internal string Operator { get; }
            internal ScalarExpressionNode? Right { get; }
        }

        /// <summary>
        /// One node of a compiled scalar expression. A node marked <see cref="IsLevel"/> is where the interpreting parser
        /// starts a nested precedence level, which checks the stack and rejects an unresolved result exactly where the
        /// parser would. A <see cref="ScalarExpressionNodeKind.Chain"/> applies a level's operators in a loop, as the
        /// parser does, so a long flat formula needs no deeper stack. Each field serves the kinds that need it: the text
        /// is an atom's text, a literal's value or an error code, and the number is a literal's value or a sign's factor.
        /// </summary>
        private sealed class ScalarExpressionNode {
            private ScalarExpressionNode(ScalarExpressionNodeKind kind, ScalarExpressionNode? left = null,
                string? text = null, ScalarExpressionStep[]? steps = null, double number = 0) {
                Kind = kind;
                Left = left;
                Text = text;
                Steps = steps;
                Number = number;
            }

            internal ScalarExpressionNodeKind Kind { get; private set; }
            internal bool IsLevel { get; private set; }
            internal ScalarExpressionNode? Left { get; }
            internal string? Text { get; private set; }
            internal ScalarExpressionStep[]? Steps { get; }
            internal double Number { get; private set; }
            internal int Row { get; private set; }
            internal int Column { get; private set; }
            internal byte ShapeFlags { get; private set; }

            internal ScalarExpressionNode AsLevel() {
                IsLevel = true;
                return this;
            }

            internal static ScalarExpressionNode Atom(string text) {
                var node = new ScalarExpressionNode(ScalarExpressionNodeKind.Atom, text: text);
                // The checks follow TryResolveFormulaArgument without scalar expressions: none of these texts is a
                // function call, TRUE, FALSE or an error literal, so the first branch that accepts them decides.
                if (ExcelFormulaExpressionParser.TryParseTextLiteral(text, out string literal)) {
                    node.Kind = ScalarExpressionNodeKind.TextLiteral;
                    node.Text = literal;
                } else if (IsPlainDecimal(text)) {
                    // Digits are no reference, table reference or defined name, so the numeric parse reads them.
                    if (OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double number)) {
                        node.Kind = ScalarExpressionNodeKind.Number;
                        node.Number = number;
                    }
                } else if (text.IndexOf('(') < 0) {
                    var syntax = new FormulaReferenceSyntax(text);
                    if (syntax.Split && syntax.SheetName == null) {
                        if (syntax.IsShape) {
                            if (!syntax.IsShapeRange) {
                                node.Kind = ScalarExpressionNodeKind.ShapeCellReference;
                                node.Row = syntax.ShapeFirst.Row;
                                node.Column = syntax.ShapeFirst.Column;
                                node.ShapeFlags = syntax.ShapeFirst.Flags;
                            }
                        } else if (syntax.CellRow > 0 && syntax.CellColumn > 0
                            && syntax.CellRow <= ExcelA1.MaxRows && syntax.CellColumn <= ExcelA1.MaxColumns) {
                            node.Kind = ScalarExpressionNodeKind.CellReference;
                            node.Row = syntax.CellRow;
                            node.Column = syntax.CellColumn;
                        }
                    }
                }
                return node;
            }

            private static bool IsPlainDecimal(string text) {
                if (text.Length == 0 || text.Length > 15) return false;
                bool point = false;
                for (int index = 0; index < text.Length; index++) {
                    char ch = text[index];
                    if (ch == '.' && !point && index > 0 && index < text.Length - 1) { point = true; continue; }
                    if (ch < '0' || ch > '9') return false;
                }
                return true;
            }
            internal static ScalarExpressionNode Error(string literal) => new(ScalarExpressionNodeKind.Error, text: literal);
            internal static ScalarExpressionNode Unary(ScalarExpressionNode operand, double factor) => new(ScalarExpressionNodeKind.Unary, operand, number: factor);
            internal static ScalarExpressionNode Parentheses(ScalarExpressionNode inner) => new(ScalarExpressionNodeKind.Parentheses, inner);
            internal static ScalarExpressionNode Chain(ScalarExpressionNode first, ScalarExpressionStep[] steps) =>
                new(ScalarExpressionNodeKind.Chain, first, steps: steps);
        }

        /// <summary>
        /// Compiles an expression with the interpreting parser's grammar, without evaluating anything. It accepts
        /// only text the parser would read to the end, so a compiled expression evaluates its operands in the same
        /// order and stops at the same failure; anything else returns null and the parser runs as before.
        /// </summary>
        private struct ScalarExpressionCompiler {
            private readonly string _text;
            private readonly bool _allowArrayConstants;
            private int _position;
            private int _depth;

            private ScalarExpressionCompiler(string text, bool allowArrayConstants) {
                _text = text;
                _allowArrayConstants = allowArrayConstants;
                _position = 0;
                _depth = 0;
            }

            internal static ScalarExpressionNode? Compile(string text, bool allowArrayConstants = false) {
                var compiler = new ScalarExpressionCompiler(text, allowArrayConstants);
                ScalarExpressionNode? root = compiler.ParseLevel(1);
                if (root == null) return null;
                compiler.SkipWhiteSpace();
                return compiler._position == text.Length ? root : null;
            }

            private ScalarExpressionNode? ParseLevel(int minimumPrecedence) {
                if (++_depth > 128) { _depth--; return null; }
                try {
                    SkipWhiteSpace();
                    if (_position == _text.Length) return null;
                    char first = _text[_position];
                    ScalarExpressionNode? value;
                    if (first == '+' || first == '-') {
                        _position++;
                        ScalarExpressionNode? operand = ParseLevel(7);
                        if (operand == null) return null;
                        value = ScalarExpressionNode.Unary(operand, first == '-' ? -1 : 1);
                    } else if (first == '(') {
                        _position++;
                        ScalarExpressionNode? inner = ParseLevel(1);
                        if (inner == null) return null;
                        SkipWhiteSpace();
                        if (_position == _text.Length || _text[_position++] != ')') return null;
                        value = ScalarExpressionNode.Parentheses(inner);
                    } else {
                        value = ReadAtom();
                        if (value == null) return null;
                    }

                    List<ScalarExpressionStep>? steps = null;
                    while (true) {
                        SkipWhiteSpace();
                        if (_position == _text.Length) break;
                        string op = ScalarFormulaParser.ReadScalarOperator(_text, _position);
                        int precedence = ScalarFormulaParser.Precedence(op);
                        if (precedence < minimumPrecedence) break;
                        _position += op.Length;
                        ScalarExpressionNode? right = null;
                        if (op != "%") {
                            right = ParseLevel(precedence + 1);
                            if (right == null) return null;
                        }
                        (steps ??= new List<ScalarExpressionStep>()).Add(new ScalarExpressionStep(op, right));
                    }
                    // A level of a single operand marks that operand, so it needs no node of its own.
                    return (steps == null ? value : ScalarExpressionNode.Chain(value, steps.ToArray())).AsLevel();
                } finally { _depth--; }
            }

            private ScalarExpressionNode? ReadAtom() {
                if (_allowArrayConstants && _text[_position] == '{') return ReadArrayConstant();
                if (!TryScanScalarAtom(_text, ref _position, out int start, out string? errorLiteral)) return null;
                if (errorLiteral != null) return ScalarExpressionNode.Error(errorLiteral);
                // Operand resolution trims its text first; trimming once here hands it the same instance every pass.
                return ScalarExpressionNode.Atom(_text.Substring(start, _position - start).Trim());
            }

            private ScalarExpressionNode? ReadArrayConstant() {
                int start = _position++;
                bool quoted = false;
                while (_position < _text.Length) {
                    char character = _text[_position++];
                    if (character == '"') quoted = !quoted;
                    if (character == '}' && !quoted)
                        return ScalarExpressionNode.Atom(_text.Substring(start, _position - start));
                }
                return null;
            }

            private void SkipWhiteSpace() {
                while (_position < _text.Length && char.IsWhiteSpace(_text[_position])) _position++;
            }
        }

        private struct ScalarEvaluationState {
            internal bool LastOperationWasAddition;
            internal double LastLeft;
            internal double LastRight;
        }

        private bool TryEvaluateCompiledScalarExpression(ScalarExpressionNode root, out FormulaArgumentValue value) {
            var state = new ScalarEvaluationState();
            if (!TryEvaluateScalarNode(root, ref state, out value)) return false;
            if (state.LastOperationWasAddition && value.Number.HasValue) {
                value = ScalarFormulaParser.CancelAdditionNoise(value, state.LastLeft, state.LastRight);
            }
            return !value.IsUnresolvedFormula;
        }

        private bool TryEvaluateScalarNode(ScalarExpressionNode node, ref ScalarEvaluationState state, out FormulaArgumentValue value) {
            if (node.IsLevel) {
                value = default;
                if (!HasSufficientFormulaExecutionStack()) return false;
                if (!TryEvaluateScalarNodeBody(node, ref state, out value)) return false;
                return !value.IsUnresolvedFormula;
            }
            return TryEvaluateScalarNodeBody(node, ref state, out value);
        }

        // An operator takes one value from each side, which a range in an ordinary formula gives by its position.
        private bool TryEvaluateScalarOperand(ScalarExpressionNode node, ref ScalarEvaluationState state, out FormulaArgumentValue value) {
            if (TryEvaluateScalarNode(node, ref state, out value)) return true;
            bool grouped = node.Kind == ScalarExpressionNodeKind.Parentheses;
            while (node.Kind == ScalarExpressionNodeKind.Parentheses) node = node.Left!;
            if (node.Kind is not (ScalarExpressionNodeKind.Atom or ScalarExpressionNodeKind.ShapeCellReference)
                || t_formulaArrayMode != FormulaArrayMode.Ordinary) return false;
            // The commas of a union belong to the parentheses around it.
            string operand = grouped && node.Text!.IndexOf(',') >= 0 && SplitFormulaArguments(node.Text, preserveEmpty: true).Count > 1 ? "(" + node.Text + ")" : node.Text!;
            return TryIntersectRange(operand, out value, out _);
        }

        private bool TryEvaluateScalarNodeBody(ScalarExpressionNode node, ref ScalarEvaluationState state, out FormulaArgumentValue value) {
            switch (node.Kind) {
                case ScalarExpressionNodeKind.Error:
                    value = FormulaArgumentValue.Error(node.Text!);
                    return true;
                case ScalarExpressionNodeKind.CellReference:
                    value = ResolveFormulaDependency(this, node.Row, node.Column);
                    return true;
                case ScalarExpressionNodeKind.ShapeCellReference:
                    if (new ExcelFormulaShape.ShapeCorner(node.Row, node.Column, node.ShapeFlags)
                        .TryResolve(_formulaShapeRow, _formulaShapeColumn, out int row, out int column)) {
                        value = ResolveFormulaDependency(this, row, column);
                        return true;
                    }
                    return TryResolveFormulaArgument(node.Text!, out value, allowScalarExpression: false);
                case ScalarExpressionNodeKind.TextLiteral:
                    value = new FormulaArgumentValue(null, node.Text);
                    return true;
                case ScalarExpressionNodeKind.Number:
                    value = new FormulaArgumentValue(node.Number, node.Text);
                    return true;
                case ScalarExpressionNodeKind.Atom:
                    return TryResolveFormulaArgument(node.Text!, out value, allowScalarExpression: false);
                case ScalarExpressionNodeKind.Unary:
                    if (!TryEvaluateScalarOperand(node.Left!, ref state, out value)) return false;
                    value = ScalarFormulaParser.NumericUnary(this, value, node.Number);
                    state.LastOperationWasAddition = false;
                    return true;
                case ScalarExpressionNodeKind.Parentheses:
                    if (!TryEvaluateScalarNode(node.Left!, ref state, out value)) return false;
                    state.LastOperationWasAddition = false;
                    return true;
                case ScalarExpressionNodeKind.Chain:
                    if (!TryEvaluateScalarOperand(node.Left!, ref state, out value)) return false;
                    foreach (ScalarExpressionStep step in node.Steps!) {
                        if (step.Right == null) {
                            value = ScalarFormulaParser.NumericUnary(this, value, 0.01);
                            state.LastOperationWasAddition = false;
                            continue;
                        }
                        if (!TryEvaluateScalarOperand(step.Right, ref state, out FormulaArgumentValue right)
                            || !ScalarFormulaParser.ApplyOperator(this, value, step.Operator, right, out value,
                                ref state.LastOperationWasAddition, ref state.LastLeft, ref state.LastRight)) return false;
                    }
                    return true;
                default:
                    value = default;
                    return false;
            }
        }
    }
}
