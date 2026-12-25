namespace OfficeIMO.Markdown;

internal static partial class MarkdownReader {
    internal sealed class FootnoteParser : MarkdownSourceLinesBlockParser {
        public override bool TryParse(MarkdownSourceLines lines, ref int i, MarkdownLoadOptions options, MarkdownDocument doc, MarkdownReaderState state) {
            var line = lines[i];
            if (string.IsNullOrWhiteSpace(line)) return false;
            // Do not treat indented code as a footnote definition.
            int leading0 = 0; while (leading0 < line.Length && line[leading0] == ' ') leading0++;
            if (leading0 >= 4) return false;
            if (leading0 < line.Length && line[leading0] == '\t') return false;
            if (leading0 + 1 >= line.Length || line[leading0] != '[' || line[leading0 + 1] != '^') return false;
            var t = leading0 == 0 ? line : line.Substring(leading0);
            if (t.Length <= 4) return false;
            int rb = t.IndexOf(']'); if (rb < 0) return false;
            if (rb + 1 >= t.Length || t[rb + 1] != ':') return false;
            string label = t.Substring(2, rb - 2);

            int firstContentIndex = rb + 2;
            while (firstContentIndex < t.Length && char.IsWhiteSpace(t[firstContentIndex])) {
                firstContentIndex++;
            }

            int absoluteLine = state.SourceLineOffset + i + 1;
            var contentSourceLines = new List<MarkdownSourceLineSlice> {
                new MarkdownSourceLineSlice(
                    firstContentIndex < t.Length ? t.Substring(firstContentIndex) : string.Empty,
                    absoluteLine,
                    leading0 + firstContentIndex + 1)
            };

            int contentIndent = GetFootnoteContentIndent(lines, i + 1, options);
            int j = i + 1;
            while (j < lines.Length) {
                var ln = lines[j] ?? string.Empty;

                if (ln.Length == 0) {
                    int peek = j + 1;
                    if (peek >= lines.Length) break;
                    var next = lines[peek] ?? string.Empty;
                    bool indentedNext = CountLeadingIndentColumns(next) >= 2;
                    if (!indentedNext) break;

                    contentSourceLines.Add(new MarkdownSourceLineSlice(string.Empty, state.SourceLineOffset + j + 1, 1));
                    j++;
                    continue;
                }

                if (CountLeadingIndentColumns(ln) >= 2) {
                    contentSourceLines.Add(new MarkdownSourceLineSlice(
                        StripLeadingIndentColumns(ln, contentIndent),
                        state.SourceLineOffset + j + 1,
                        GetStartColumnAfterStrippingIndent(ln, contentIndent)));
                    j++;
                    continue;
                }

                break;
            }

            string content = string.Join("\n", contentSourceLines.Select(slice => slice.Text ?? string.Empty));
            var (blocks, syntaxChildren) = ParseFootnoteBody(contentSourceLines, options, state);
            var footnote = new FootnoteDefinitionBlock(label, content, blocks, syntaxChildren) {
                OpeningMarkerSourceSpan = CreateSpan(
                    state,
                    absoluteLine,
                    leading0 + 1,
                    absoluteLine,
                    leading0 + 2),
                LabelSourceSpan = CreateSpan(
                    state,
                    absoluteLine,
                    leading0 + 3,
                    absoluteLine,
                    leading0 + 2 + label.Length),
                SeparatorMarkerSourceSpan = CreateSpan(
                    state,
                    absoluteLine,
                    leading0 + rb + 1,
                    absoluteLine,
                    leading0 + rb + 2)
            };

            doc.Add(footnote);
            i = j; return true;
        }
    }

    // The body of a note is indented by four columns, as GitHub writes it, or by two, as this library writes it.
    // A body whose least indented line has six or seven columns is code in a two-column note.
    private static int GetFootnoteContentIndent(MarkdownSourceLines lines, int start, MarkdownLoadOptions options) {
        int least = int.MaxValue;
        for (int i = start; i < lines.Length; i++) {
            if (lines.GetSpan(i).Length == 0) {
                if (i + 1 >= lines.Length || lines.GetIndentColumns(i + 1) < 2) break;
                continue;
            }

            int indent = lines.GetIndentColumns(i);
            if (indent < 2) break;
            if (lines.IsBlank(i)) continue;
            least = Math.Min(least, indent);
            if (least < 4) return 2;
        }

        return least is 4 or 5 || (options.StrictListIndentation && least is >= 8 and < int.MaxValue) ? 4 : 2;
    }

    private static (IReadOnlyList<IMarkdownBlock> Blocks, IReadOnlyList<MarkdownSyntaxNode> SyntaxChildren) ParseFootnoteBody(
        List<MarkdownSourceLineSlice> contentSourceLines,
        MarkdownLoadOptions options,
        MarkdownReaderState state) {
        if (contentSourceLines == null || contentSourceLines.Count == 0) {
            return (Array.Empty<IMarkdownBlock>(), Array.Empty<MarkdownSyntaxNode>());
        }

        // A note's lead is prose even when it contains a colon. Keep explicit
        // multi-line definition lists, but do not reinterpret narrative note text.
        var bodyOptions = GetSharedDerivedOptions(options, state, MarkdownReaderDerivedOptions.FootnoteBody, static source => {
            var clone = source.Clone();
            clone.PreferNarrativeSingleLineDefinitions = true;
            return clone;
        });
        var suppressedParagraphAttributeStartLines = GetContinuationParagraphGenericAttributeSuppressionLines(contentSourceLines);
        var (blocks, syntaxChildren) = ParseNestedMarkdownBlocks(
            contentSourceLines,
            bodyOptions,
            state,
            suppressedParagraphAttributeStartLines);
        if (blocks.Count > 0) {
            return (blocks, syntaxChildren);
        }

        var paragraphs = ParseParagraphBlocksFromSourceLines(contentSourceLines, options, state);
        var paragraphSyntax = new List<MarkdownSyntaxNode>();
        AddParagraphSyntaxNodes(paragraphSyntax, contentSourceLines, options, state);
        return (paragraphs, paragraphSyntax);
    }

    private static IReadOnlyCollection<int> GetContinuationParagraphGenericAttributeSuppressionLines(
        IReadOnlyList<MarkdownSourceLineSlice> sourceLines) {
        if (sourceLines == null || sourceLines.Count == 0) {
            return Array.Empty<int>();
        }

        List<int>? suppressedLines = null;
        bool seenContent = false;
        bool seenBlankAfterContent = false;

        for (int lineIndex = 0; lineIndex < sourceLines.Count; lineIndex++) {
            if (string.IsNullOrWhiteSpace(sourceLines[lineIndex].Text)) {
                if (seenContent) {
                    seenBlankAfterContent = true;
                }

                continue;
            }

            if (seenBlankAfterContent) {
                suppressedLines ??= new List<int>();
                suppressedLines.Add(lineIndex);
            }

            seenContent = true;
            seenBlankAfterContent = false;
        }

        return suppressedLines ?? (IReadOnlyCollection<int>)Array.Empty<int>();
    }
}

