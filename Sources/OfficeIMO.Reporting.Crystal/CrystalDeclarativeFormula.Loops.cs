using FieldType = OfficeIMO.Reporting.Crystal.CrystalSavedFieldType;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    private sealed partial class Parser {
        private Statement ReadExit() {
            Control exit = Read(TokenKind.Word).ToUpperInvariant() switch {
                "FOR" => Control.ExitFor,
                "DO" when _basicSyntax => Control.ExitDo,
                "WHILE" when !_basicSyntax => Control.ExitWhile,
                _ => throw _tokens.Unsupported(_current.Offset, "The loop exit is unsupported.")
            };
            Require(_loops.Contains(exit), "A loop exit must be inside a matching loop.");
            return new Statement(_ => exit);
        }

        private Statement ReadLoopBody(int depth, Control exit) {
            _loops.Push(exit);
            if (_basicSyntax) ExpectBasicSeparator();
            var body = _basicSyntax ? ReadBlock(depth) : ReadStatement(depth);
            _loops.Pop();
            return body;
        }

        private Statement ReadFor(int depth) {
            string counter = Read(TokenKind.Word);
            var variable = Target(counter);
            Require(variable != _formula && !variable.Global && variable.Type == FieldType.Number && variable.Shape == Shape.Scalar,
                "A For counter must be a local Number variable.");
            Expect(TokenKind.Symbol, _basicSyntax ? "=" : ":=");
            var from = Track(ReadValue(depth));
            Expect(TokenKind.Word, "To");
            var bounds = _readingBounds = new HashSet<int>();
            var to = Track(ReadValue(depth));
            var step = Take(TokenKind.Word, "Step") ? Track(ReadValue(depth)) : IntegerConstant(1);
            _readingBounds = null;
            Require(!bounds.Contains(variable.Slot), "A loop bound cannot reference its own counter.");
            Require(from.Type == FieldType.Number && to.Type == FieldType.Number && step.Type == FieldType.Number,
                "A For loop requires numeric bounds.");
            if (!_basicSyntax) Expect(TokenKind.Word, "Do");
            _protected.Add(variable.Slot);
            var added = bounds.Where(_protected.Add).ToArray();
            var body = ReadLoopBody(depth, Control.ExitFor);
            foreach (int slot in added) _protected.Remove(slot);
            _protected.Remove(variable.Slot);
            if (_basicSyntax) {
                Expect(TokenKind.Word, "Next");
                if (_current.Kind == TokenKind.Word) Expect(TokenKind.Word, counter);
            }
            string name = _name;
            return new Statement(frame => {
                if (from.Value(frame.Scope, frame.Token) is not { } start || to.Value(frame.Scope, frame.Token) is not { } end
                    || step.Value(frame.Scope, frame.Token) is not { } increment) return Control.Null;
                long current = Integer(start, int.MinValue, int.MaxValue, name);
                int last = Integer(end, int.MinValue, int.MaxValue, name);
                int stride = Integer(increment, int.MinValue, int.MaxValue, name);
                if (stride == 0) throw OutOfRange(name);
                while (true) {
                    frame.CheckLoop();
                    if (stride > 0 ? current > last : current < last) {
                        frame.Values[variable.Slot] = CompletedCounter;
                        return Control.Continue;
                    }
                    frame.Values[variable.Slot] = (double)current;
                    var control = frame.Execute(body);
                    if (control == Control.ExitFor) return Control.Continue;
                    if (control != Control.Continue) return control;
                    current += stride;
                }
            });
        }

        private Statement ReadWhile(int depth) {
            var condition = ReadTest(depth);
            if (!_basicSyntax) Expect(TokenKind.Word, "Do");
            var body = ReadLoopBody(depth, Control.ExitWhile);
            if (_basicSyntax) Expect(TokenKind.Word, "Wend");
            Require(body.Projection is not { } assignment || !ReferenceEquals(assignment.Source, assignment.Target.Load),
                "A While loop cannot progress by assigning only a variable to itself.");
            return Repeat(body, condition, Control.ExitWhile, post: false, until: false);
        }

        private Statement ReadDo(int depth) {
            bool post = !_basicSyntax || !AtWord("While") && !AtWord("Until");
            bool until = false;
            Condition? condition = null;
            if (!post) {
                until = Take(TokenKind.Word, "Until");
                if (!until) Expect(TokenKind.Word, "While");
                condition = ReadTest(depth);
            }
            var exit = _basicSyntax ? Control.ExitDo : Control.ExitWhile;
            var body = ReadLoopBody(depth, exit);
            if (_basicSyntax) Expect(TokenKind.Word, "Loop");
            if (post) {
                until = _basicSyntax && Take(TokenKind.Word, "Until");
                if (!until) Expect(TokenKind.Word, "While");
                condition = ReadTest(depth);
            }
            return Repeat(body, condition!, exit, post, until);
        }

        private static Statement Repeat(Statement body, Condition condition, Control exit, bool post, bool until) =>
            new(frame => {
                bool test = !post;
                while (true) {
                    if (test) {
                        frame.CheckLoop();
                        if (condition.Evaluate(frame.Scope, frame.Token) is not bool outcome) return Control.Null;
                        if (outcome == until) return Control.Continue;
                    }
                    var control = frame.Execute(body);
                    if (control == exit) return Control.Continue;
                    if (control != Control.Continue) return control;
                    test = true;
                }
            });
    }
}
