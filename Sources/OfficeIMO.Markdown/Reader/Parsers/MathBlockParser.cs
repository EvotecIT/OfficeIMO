namespace OfficeIMO.Markdown;

internal static partial class MarkdownReader {
    /// <summary>
    /// Parses display math when <see cref="MarkdownLoadOptions.Math"/> is enabled: either a line holding only
    /// <c>$$...$$</c>, or an opening <c>$$</c> line, TeX lines and a closing <c>$$</c> line, or a TeX display environment
    /// such as <c>\begin{align}</c> that stands without delimiters. An unclosed block is left to the paragraph parser.
    /// </summary>
    internal sealed class MathBlockParser : MarkdownSourceLinesBlockParser {
        public override bool TryParse(MarkdownSourceLines lines, ref int i, MarkdownLoadOptions options, MarkdownDocument doc, MarkdownReaderState state) {
            if (!options.Math || lines == null || i < 0 || i >= lines.Length) return false;
            string line = lines[i] ?? string.Empty;
            int indent = CountMathIndent(line);
            if (indent > 3) return false;
            if (string.CompareOrdinal(line, indent, "\\begin{", 0, 7) == 0) return TryParseEnvironment(lines, ref i, indent, doc, state);
            if (string.CompareOrdinal(line, indent, "$$", 0, 2) != 0) return false;
            string trimmed = line.Substring(indent).TrimEnd();

            if (trimmed.Length > 4 && trimmed.EndsWith("$$", StringComparison.Ordinal)) {
                string inner = trimmed.Substring(2, trimmed.Length - 4);
                if (inner.Trim().Length == 0 || inner.IndexOf("$$", StringComparison.Ordinal) >= 0) return false;
                doc.Add(new MathBlock(inner) { IsSingleLine = true, IndentColumns = indent });
                i++;
                return true;
            }

            if (trimmed.Length != 2) return false;
            int lineLimit = lines.Length - (state.HasSyntheticTerminalLine ? 1 : 0);
            int j = i + 1;
            while (j < lineLimit && !IsMathClosingLine(lines[j])) {
                if (lines.IsBlank(j)) return false;
                j++;
            }

            if (j >= lineLimit || j == i + 1) return false;
            var content = new System.Text.StringBuilder();
            for (int k = i + 1; k < j; k++) {
                if (k > i + 1) content.Append('\n');
                content.Append(StripLeadingIndentColumns(lines[k], indent));
            }

            doc.Add(new MathBlock(content.ToString()) { IndentColumns = indent });
            i = j + 1;
            return true;
        }

        private static bool TryParseEnvironment(MarkdownSourceLines lines, ref int i, int indent, MarkdownDocument doc, MarkdownReaderState state) {
            string line = lines[i];
            int nameStart = indent + 7, nameEnd = line.IndexOf('}', nameStart);
            if (nameEnd < 0) return false;
            string name = line.Substring(nameStart, nameEnd - nameStart);
            // The environments that start display math on their own in TeX.
            string plainName = name.EndsWith("*", StringComparison.Ordinal) ? name.Substring(0, name.Length - 1) : name;
            if (plainName is not ("equation" or "align" or "gather" or "multline" or "eqnarray" or "alignat" or "flalign" or "displaymath" or "math")) return false;
            string opening = line.Substring(indent, nameEnd + 1 - indent), closing = "\\end{" + name + "}";
            int lineLimit = lines.Length - (state.HasSyntheticTerminalLine ? 1 : 0);
            var content = new System.Text.StringBuilder();
            for (int j = i; j < lineLimit && !lines.IsBlank(j); j++) {
                string text = StripLeadingIndentColumns(lines[j], indent);
                if (j > i) {
                    // These environments don't nest, so the next one means that this one has no end. No line is scanned twice for one name.
                    if (string.CompareOrdinal(text, CountMathIndent(text), opening, 0, opening.Length) == 0) return false;
                    content.Append('\n');
                }
                int end = text.IndexOf(closing, StringComparison.Ordinal);
                // The space at the end of a line may belong to the command before it, as in "\ ".
                content.Append(end < 0 ? text : text.TrimEnd());
                if (end < 0) continue;
                // Text after the environment makes the lines a paragraph.
                if (end + closing.Length != text.TrimEnd().Length) return false;
                doc.Add(new MathBlock(content.ToString()) {
                    IsEnvironment = true, IndentColumns = indent, TrailingCharacters = lines[j].Length - lines[j].TrimEnd().Length
                });
                i = j + 1;
                return true;
            }

            return false;
        }

        private static bool IsMathClosingLine(string? line) {
            if (line == null) return false;
            int indent = CountMathIndent(line);
            return indent <= 3 && line.Substring(indent).TrimEnd() == "$$";
        }

        private static int CountMathIndent(string line) {
            int count = 0;
            while (count < line.Length && line[count] == ' ') count++;
            return count;
        }
    }
}
