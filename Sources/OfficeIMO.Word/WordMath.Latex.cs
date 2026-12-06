using OfficeIMO.OpenXml.Internal;
using System.Text;

namespace OfficeIMO.Word {
    internal static partial class WordMath {
        internal static string ToLatex(OfficeXmlNode element) {
            EnsureMaximumProjectionDepth(element, DefaultMaximumProjectionDepth);
            var builder = new StringBuilder();
            AppendLatex(builder, element);
            return builder.ToString();
        }
        private static void AppendLatex(StringBuilder builder, OfficeXmlNode element) {
            if (element.Is(MathNamespaceId, "t")) {
                builder.Append(EscapeLatex(MathTokenText(element)));
                return;
            }

            switch (element.LocalName) {
                case "f":
                    AppendFractionLatex(builder, element);
                    return;
                case "sSup":
                    AppendLatexChild(builder, element, "e");
                    AppendLatexScript(builder, '^', element, "sup");
                    return;
                case "sSub":
                    AppendLatexChild(builder, element, "e");
                    AppendLatexScript(builder, '_', element, "sub");
                    return;
                case "sSubSup":
                    AppendLatexChild(builder, element, "e");
                    AppendLatexScript(builder, '_', element, "sub");
                    AppendLatexScript(builder, '^', element, "sup");
                    return;
                case "sPre":
                    builder.Append("{} ");
                    AppendLatexScript(builder, '^', element, "sup");
                    AppendLatexScript(builder, '_', element, "sub");
                    AppendLatexChild(builder, element, "e");
                    return;
                case "rad":
                    OfficeXmlNode degree = FindFirstChild(element, "deg");
                    builder.Append("\\sqrt");
                    if (!degree.IsNone && GetText(degree).Length > 0) {
                        builder.Append('[');
                        AppendLatex(builder, degree);
                        builder.Append(']');
                    }
                    builder.Append('{');
                    AppendLatexChild(builder, element, "e");
                    builder.Append('}');
                    return;
                case "nary":
                case "int":
                    AppendNaryLatex(builder, element);
                    return;
                case "func":
                    builder.Append("\\operatorname{");
                    AppendLatexChild(builder, element, "fName");
                    builder.Append("}\\left(");
                    AppendLatexChild(builder, element, "e");
                    builder.Append("\\right)");
                    return;
                case "acc":
                    AppendAccentLatex(builder, element);
                    return;
                case "bar":
                    builder.Append(ReadCharacter(element, "pos").Value == "bot" ? "\\underline{" : "\\overline{");
                    AppendLatexChild(builder, element, "e");
                    builder.Append('}');
                    return;
                case "d":
                    AppendDelimiterLatex(builder, element);
                    return;
                case "groupChr":
                    AppendGroupCharacterLatex(builder, element);
                    return;
                case "m":
                    AppendMatrixLatex(builder, element);
                    return;
                case "eqArr":
                    AppendEquationArrayLatex(builder, element);
                    return;
                case "limLow":
                    AppendLatexChild(builder, element, "e");
                    AppendLatexScript(builder, '_', element, "lim");
                    return;
                case "limUpp":
                    AppendLatexChild(builder, element, "e");
                    AppendLatexScript(builder, '^', element, "lim");
                    return;
            }

            foreach (OfficeXmlNode child in MathChildren(element)) {
                AppendLatex(builder, child);
            }
        }

        private static void AppendLatexCommandWithTwoChildren(StringBuilder builder, string command, OfficeXmlNode element, string first, string second) {
            builder.Append(command);
            builder.Append('{');
            AppendLatexChild(builder, element, first);
            builder.Append("}{");
            AppendLatexChild(builder, element, second);
            builder.Append('}');
        }

        private static void AppendFractionLatex(StringBuilder builder, OfficeXmlNode element) {
            switch (ReadFractionType(element)) {
                case MathFractionType.Linear:
                    builder.Append('{');
                    AppendLatexChild(builder, element, "num");
                    builder.Append("}/{");
                    AppendLatexChild(builder, element, "den");
                    builder.Append('}');
                    return;
                case MathFractionType.NoBar:
                    builder.Append("\\genfrac{}{}{0pt}{}{");
                    AppendLatexChild(builder, element, "num");
                    builder.Append("}{");
                    AppendLatexChild(builder, element, "den");
                    builder.Append('}');
                    return;
                case MathFractionType.Skewed:
                    builder.Append("{}^{");
                    AppendLatexChild(builder, element, "num");
                    builder.Append("}\\! / \\!{}_{");
                    AppendLatexChild(builder, element, "den");
                    builder.Append('}');
                    return;
                default:
                    AppendLatexCommandWithTwoChildren(builder, "\\frac", element, "num", "den");
                    return;
            }
        }

        private static void AppendLatexChild(StringBuilder builder, OfficeXmlNode element, string localName) {
            OfficeXmlNode child = FindFirstChild(element, localName);
            if (!child.IsNone) AppendLatex(builder, child);
        }

        private static void AppendLatexScript(StringBuilder builder, char marker, OfficeXmlNode element, string localName) {
            OfficeXmlNode child = FindFirstChild(element, localName);
            if (child.IsNone || GetText(child).Length == 0) return;
            builder.Append(marker);
            builder.Append('{');
            AppendLatex(builder, child);
            builder.Append('}');
        }

        private static void AppendNaryLatex(StringBuilder builder, OfficeXmlNode element) {
            string operatorText = ReadNaryOperatorText(element);
            builder.Append(operatorText switch {
                "sum" => "\\sum",
                "prod" => "\\prod",
                "int" => "\\int",
                _ => "\\operatorname{" + EscapeLatex(operatorText) + "}"
            });
            AppendLatexScript(builder, '_', element, "sub");
            AppendLatexScript(builder, '^', element, "sup");
            OfficeXmlNode expression = FindFirstChild(element, "e");
            if (!expression.IsNone && GetText(expression).Length > 0) {
                builder.Append(" ");
                AppendLatex(builder, expression);
            }
        }

        private static void AppendAccentLatex(StringBuilder builder, OfficeXmlNode element) {
            string accent = ReadCharacterOrDefault(element, "chr", "\u0302");
            string command = accent switch {
                "^" => "\\hat",
                "\u0302" => "\\hat",
                "~" => "\\tilde",
                "\u0303" => "\\tilde",
                "." => "\\dot",
                "\u0307" => "\\dot",
                "\u00a8" => "\\ddot",
                "\u0308" => "\\ddot",
                _ => "\\overset{" + EscapeLatex(accent) + "}"
            };
            builder.Append(command);
            builder.Append('{');
            AppendLatexChild(builder, element, "e");
            builder.Append('}');
        }

        private static void AppendDelimiterLatex(StringBuilder builder, OfficeXmlNode element) {
            MathCharacter begin = ReadCharacter(element, "begChr");
            MathCharacter end = ReadCharacter(element, "endChr");
            builder.Append("\\left");
            builder.Append(ToLatexDelimiter(begin.Present ? begin.Value : "("));
            string separator = ReadDelimiterSeparator(element);
            bool first = true;
            foreach (OfficeXmlNode expression in FindChildren(element, "e")) {
                if (!first && separator.Length > 0) {
                    builder.Append("\\middle");
                    builder.Append(ToLatexDelimiter(separator));
                }
                AppendLatex(builder, expression);
                first = false;
            }
            builder.Append("\\right");
            builder.Append(ToLatexDelimiter(end.Present ? end.Value : ")"));
        }

        private static void AppendGroupCharacterLatex(StringBuilder builder, OfficeXmlNode element) {
            string character = ReadCharacterOrDefault(element, "chr", "\u23df");
            string command = character switch {
                "\u23de" => "\\overbrace",
                "\u23df" => "\\underbrace",
                "\u23b4" => "\\overbracket",
                "\u23b5" => "\\underbracket",
                _ => "\\overbrace"
            };
            builder.Append(command);
            builder.Append('{');
            AppendLatexChild(builder, element, "e");
            builder.Append('}');
        }

        private static void AppendMatrixLatex(StringBuilder builder, OfficeXmlNode element) {
            builder.Append("\\begin{matrix}");
            bool firstRow = true;
            foreach (OfficeXmlNode row in FindChildren(element, "mr")) {
                if (!firstRow) builder.Append(" \\\\ ");
                bool firstCell = true;
                foreach (OfficeXmlNode cell in FindChildren(row, "e")) {
                    if (!firstCell) builder.Append(" & ");
                    AppendLatex(builder, cell);
                    firstCell = false;
                }
                firstRow = false;
            }
            builder.Append("\\end{matrix}");
        }

        private static void AppendEquationArrayLatex(StringBuilder builder, OfficeXmlNode element) {
            builder.Append("\\begin{aligned}");
            bool first = true;
            foreach (OfficeXmlNode expression in FindChildren(element, "e")) {
                if (!first) builder.Append(" \\\\ ");
                AppendLatex(builder, expression);
                first = false;
            }
            builder.Append("\\end{aligned}");
        }

        private static string ToLatexDelimiter(string value) {
            if (value.Length == 0) return ".";
            return value switch {
                "{" => "\\{",
                "}" => "\\}",
                "[" => "[",
                "]" => "]",
                "|" => "|",
                "\u2502" => "|",
                "\u2016" => "\\|",
                _ => EscapeLatex(value)
            };
        }

        private static string EscapeLatex(string? value) {
            if (string.IsNullOrEmpty(value)) return string.Empty;
            var builder = new StringBuilder(value!.Length);
            foreach (char character in value) {
                switch (character) {
                    case '\\': builder.Append("\\backslash{}"); break;
                    case '{': builder.Append("\\{"); break;
                    case '}': builder.Append("\\}"); break;
                    case '#': builder.Append("\\#"); break;
                    case '$': builder.Append("\\$"); break;
                    case '%': builder.Append("\\%"); break;
                    case '&': builder.Append("\\&"); break;
                    case '_': builder.Append("\\_"); break;
                    case '^': builder.Append("\\hat{}"); break;
                    case '~': builder.Append("\\tilde{}"); break;
                    default: builder.Append(character); break;
                }
            }
            return builder.ToString();
        }

    }
}
