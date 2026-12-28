namespace OfficeIMO.Drawing;

public static partial class OfficeMathRenderer {
    private sealed partial class LayoutEngine {
        // A root token is inside the math element's implicit row. Nested rows apply
        // their own spacing; a child's raw Layout deliberately excludes outside space.
        internal LayoutBox LayoutRoot(OfficeMathExpression expression, double scale) {
            LayoutBox box = AddOperatorSpace(Layout(expression, scale), expression, "infix", scale).Contain();
            box.AllowRounding();
            return box;
        }

        private LayoutBox AddOperatorSpace(LayoutBox box, OfficeMathExpression expression, string inferredForm, double scale) {
            OfficeMathExpression carrier = expression;
            expression = OfficeMathOperatorSpacing.Core(expression);
            if (expression.Kind != OfficeMathKind.Operator || expression.LayoutHint == OfficeMathLayoutHint.Unspaced) return box;
            // A bar with a script closes what it stands around.
            if (carrier != expression && expression.Text == "|" && expression.LayoutHint == OfficeMathLayoutHint.None) return box;
            string form = expression.OperatorForm ?? inferredForm;
            bool known = OfficeMathOperatorSpacing.TryGetClassSpace(expression.LayoutHint, form, out double leftEm, out double rightEm);
            known = known || TryOperatorDictionary(expression.Text, form, out leftEm, out rightEm);
            if (!known && expression.OperatorForm == null) {
                // MathML Core tries the other forms only when form was not authored.
                known = TryOperatorDictionary(expression.Text, "infix", out leftEm, out rightEm)
                    || TryOperatorDictionary(expression.Text, "postfix", out leftEm, out rightEm)
                    || TryOperatorDictionary(expression.Text, "prefix", out leftEm, out rightEm);
            }
            if (!known) leftEm = rightEm = 5D / 18D;
            double em = FontSize(scale);
            double pixels = _options.MathMlPixelScale ?? _options.Scale * 72D / 96D;
            double left = OfficeMathOperatorSpacing.ResolveLength(expression.OperatorLeftSpace, leftEm * em, em, pixels);
            double right = OfficeMathOperatorSpacing.ResolveLength(expression.OperatorRightSpace, rightEm * em, em, pixels);
            if (left == 0D && right == 0D) return box;
            double width = box.Width + left + right;
            var spaced = new LayoutBox(width, box.Height, box.Baseline);
            spaced.Add(box, left, 0D);
            spaced.ItalicCorrection = box.ItalicCorrection;
            return spaced;
        }

        // Selected ordinary arithmetic, relation, fence and punctuation entries from
        // MathML Core 2025-06-24 Appendix B. This is not the complete operator dictionary.
        private static bool TryOperatorDictionary(string? text, string form, out double left, out double right) {
            left = right = 0D;
            if (form == "infix") {
                switch (text) {
                    case "+": case "-": case "−": case "±": case "÷": left = right = 2D / 9D; return true;
                    case "×": case "*": case "·": left = right = 1D / 6D; return true;
                    case "=": case "<": case ">": case "≤": case "≥": case "≠": case "|":
                        left = right = 5D / 18D; return true;
                    case ",": case ":": case ";": right = 1D / 6D; return true;
                    case "/": case "\\": case "⁡": case "⁢": case "⁣": case "⁤": return true;
                }
            } else if (form == "prefix") {
                switch (text) {
                    case "+": case "-": case "−": case "±": case "!":
                    case "(": case "[": case "{": case "|": case "‖": case "⟨": return true;
                }
            } else if (form == "postfix") {
                switch (text) {
                    case "!": case "'": case "′": case "\"": case "″": case "‴": case "⁗": case "%":
                    case ")": case "]": case "}": case "|": case "‖": case "⟩": return true;
                }
            }
            // The other listed signs take the space of their class; relations are what an unknown operator is taken for.
            if (!OfficeMathSymbols.TryGetValue(text, out _, out OfficeMathSymbolClass kind)) return false;
            if (kind == OfficeMathSymbolClass.Binary && form == "infix") {
                left = right = 2D / 9D;
                return true;
            }
            if (kind == OfficeMathSymbolClass.Large && form == "prefix") {
                left = right = 1D / 6D;
                return true;
            }
            return kind is OfficeMathSymbolClass.Opening or OfficeMathSymbolClass.Closing or OfficeMathSymbolClass.Fence && text != "|";
        }
    }
}
