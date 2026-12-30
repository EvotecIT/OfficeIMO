namespace OfficeIMO.Reader;

/// <summary>
/// Finds the pictures, links and blocks of Markdown that a Reader wrote, so that recognized text is put beside a picture and not
/// into the syntax around it. It reads a text once from the start and does not build a document.
/// </summary>
internal static class ReaderMarkdownSyntax {
    /// <summary>Longer nesting of parentheses, or longer marks of code, are read as text, as other Markdown readers do.</summary>
    private const int MaximumNesting = 32;

    private static readonly char[] InlineMarks = { '\n', '\\', '`', '!', '[', ']' };
    private static readonly char[] AttributeEnds = { '}', '\n' };

    /// <summary>
    /// Finds the address of each picture and the end of the picture with its attributes, in document order. Code and escaped
    /// syntax are no pictures.
    /// </summary>
    /// <param name="text">The Markdown.</param>
    /// <param name="parts">The offsets, in order, at which parts of the text start that were cut between two lines or within one.</param>
    internal static List<(int Address, int End)> FindPictures(string text, List<int> parts) {
        var pictures = new List<(int Address, int End)>();
        // The open brackets of the paragraph; true for those of a picture.
        var brackets = new Stack<bool>();
        int line = 0;
        for (int index = 0; index < text.Length;) {
            if (index >= line) {
                int code = SkipFencedCode(text, index, parts);
                if (code > index) {
                    index = line = code;
                    brackets.Clear();
                    continue;
                }
                line = NextLine(text, index, parts);
                if (IsBlank(text, index, line)) {
                    index = line;
                    brackets.Clear();
                    continue;
                }
            }
            int next = text.IndexOfAny(InlineMarks, index, line - index);
            if (next < 0) {
                index = line;
                continue;
            }
            index = next + 1;
            switch (text[next]) {
                case '\\':
                    if (index < line) index++;
                    break;
                case '`':
                    index = SkipCodeSpan(text, next);
                    break;
                case '!' when index < text.Length && text[index] == '[':
                    brackets.Push(true);
                    index++;
                    break;
                case '[':
                    brackets.Push(false);
                    break;
                case ']' when brackets.Count > 0:
                    bool isPicture = brackets.Pop();
                    int end = index < text.Length && text[index] == '(' ? FindLinkEnd(text, index, text.Length) : -1;
                    if (end < 0) break;
                    if (isPicture) {
                        int address = SkipWhiteSpace(text, index + 1, end);
                        int attributes = end < text.Length && text[end] == '{' ? text.IndexOfAny(AttributeEnds, end) : -1;
                        if (attributes >= 0 && text[attributes] == '}') end = attributes + 1;
                        pictures.Add((address, end));
                    }
                    index = end;
                    break;
            }
            // Code and links can go on over the next lines.
            if (index > line) line = NextLine(text, index - 1, parts);
        }
        return pictures;
    }

    /// <summary>
    /// Returns the offset behind the parenthesis that closes the address and title of a link or picture, or -1 when these are not
    /// complete before <paramref name="end"/>.
    /// </summary>
    /// <param name="text">The Markdown.</param>
    /// <param name="open">The offset of the opening parenthesis.</param>
    /// <param name="end">The offset at which the search stops.</param>
    internal static int FindLinkEnd(string text, int open, int end) {
        int index = SkipWhiteSpace(text, open + 1, end);
        if (index < end && text[index] == '<') {
            index = FindDelimiter(text, index + 1, end, '>') + 1;
            if (index == 0) return -1;
        } else {
            for (int depth = 0; index < end && !char.IsWhiteSpace(text[index]); index++) {
                char character = text[index];
                if (character == '\\' && index + 1 < end && !char.IsWhiteSpace(text[index + 1])) index++;
                else if (character == '(' && ++depth > MaximumNesting) return -1;
                else if (character == ')' && --depth < 0) break;
            }
        }
        int title = SkipWhiteSpace(text, index, end);
        if (title > index && title < end && text[title] is '"' or '\'' or '(') {
            title = FindDelimiter(text, title + 1, end, text[title] == '(' ? ')' : text[title]);
            if (title < 0) return -1;
            title = SkipWhiteSpace(text, title + 1, end);
        }
        return title < end && text[title] == ')' ? title + 1 : -1;
    }

    private static int FindDelimiter(string text, int index, int end, char delimiter) {
        for (; index < end; index++) {
            char character = text[index];
            if (character == delimiter) return index;
            if (character == '\\') index++;
            // An address stays on its line, and a blank line ends every title.
            else if (character == '\n' && (delimiter == '>' || IsBlank(text, index + 1, end))) return -1;
            else if (character == '<' && delimiter == '>' || character == '(' && delimiter == ')') return -1;
        }
        return -1;
    }

    private static int SkipWhiteSpace(string text, int index, int end) {
        while (index < end && char.IsWhiteSpace(text[index])) index++;
        return index;
    }

    /// <summary>Returns the offset behind code between backticks, or behind the backticks when nothing closes it in the paragraph.</summary>
    internal static int SkipCodeSpan(string text, int start) {
        int length = RunLength(text, start), index = start + length;
        if (length > MaximumNesting) return index;
        for (int next = index; next < text.Length;) {
            char character = text[next];
            if (character == '`') {
                int run = RunLength(text, next);
                next += run;
                if (run == length) return next;
            } else if (++next < text.Length && character == '\n' && IsBlank(text, next, text.Length)) break;
        }
        return index;
    }

    /// <summary>
    /// Finds the block that holds an offset. The mark is that of a table (<c>|</c>), quotation (<c>&gt;</c>), heading (<c>#</c>),
    /// list item (<c>-</c>) or fenced code (<c>`</c>), or none for a paragraph. A list item goes on up to the next block in it.
    /// </summary>
    internal static char FindBlock(string text, int offset, out int first, out int end) {
        char block = '\0';
        bool open = false, blank = true, inList = false;
        first = end = 0;
        for (int start = 0, next; start < text.Length; start = next) {
            next = NextLine(text, start, null);
            if (IsBlank(text, start, next)) {
                blank = true;
                if (offset >= next && next < text.Length || offset < start && block == '-') continue;
                if (offset < start) break;
                // The offset stands between blocks.
                first = end = offset;
                return '\0';
            }
            char mark = BlockMark(text, start);
            bool indented = SkipSpaces(text, start) - start >= 2;
            // The code of a quotation has the marks of the quotation.
            int code = mark == '>' ? start : SkipFencedCode(text, start, null);
            if (code > start) {
                next = code;
                if (mark == '\0') mark = '`';
            }
            bool continues = mark switch {
                '|' or '>' => open && !blank && block == mark,
                '\0' when !blank => open && block is '\0' or '-' or '>',
                '\0' => open && block == '-' && indented,
                _ => false
            };
            if (!continues) {
                if (offset < start) break;
                inList = mark == '-' || inList && indented;
                block = mark == '\0' && inList ? '-' : mark;
                first = start;
            }
            open = true;
            blank = false;
            // The line break stays outside.
            end = next > start && text[next - 1] == '\n' ? next - 1 : next;
        }
        // The offset stands on an empty line behind the last block.
        if (offset <= end || text[text.Length - 1] != '\n') return block;
        first = end = offset;
        return '\0';
    }

    /// <summary>The mark that starts the block of a line: a table, quotation, heading or list item, or none.</summary>
    private static char BlockMark(string text, int start) {
        int index = SkipSpaces(text, start);
        if (index >= text.Length) return '\0';
        char mark = text[index];
        if (mark is '|' or '>') return mark;
        if (mark != '#') return SkipListMark(text, index) > index ? '-' : '\0';
        while (index < text.Length && text[index] == '#') index++;
        return index < text.Length && text[index] is ' ' or '\t' ? mark : '\0';
    }

    /// <summary>Returns the offset behind the mark of a list item, or the start when there is none.</summary>
    private static int SkipListMark(string text, int start) {
        int index = start;
        if (index >= text.Length) return start;
        if (text[index] is '-' or '*' or '+') {
            index++;
        } else {
            while (index < text.Length && text[index] is >= '0' and <= '9') index++;
            if (index == start || index >= text.Length || text[index] is not ('.' or ')')) return start;
            index++;
        }
        return index < text.Length && text[index] is ' ' or '\t' ? index : start;
    }

    /// <summary>
    /// Returns the start of the line behind the code when the line at <paramref name="start"/> opens fenced code, also in a list
    /// item or quotation, or <paramref name="start"/> itself.
    /// </summary>
    private static int SkipFencedCode(string text, int start, List<int>? parts) {
        int index = start;
        for (int before = -1; before != index;) {
            before = index;
            index = SkipQuoteMarks(text, index);
            index = SkipListMark(text, index);
        }
        if (index >= text.Length || text[index] is not ('`' or '~')) return start;
        // The marks can go on in the next part.
        int length = RunLength(text, index), line = NextLine(text, index + length - 1, parts);
        // Code in the text of a paragraph can start a line too.
        if (length < 3 || text[index] == '`' && text.IndexOf('`', index + length, line - index - length) >= 0) return start;
        while (line < text.Length) {
            int next = NextLine(text, line, parts), fence = SkipQuoteMarks(text, line);
            if (fence < next && text[fence] == text[index]) {
                int closing = RunLength(text, fence);
                next = NextLine(text, fence + closing - 1, parts);
                if (closing >= length && IsBlank(text, fence + closing, next)) return next;
            }
            line = next;
        }
        return text.Length;
    }

    private static int SkipQuoteMarks(string text, int index) {
        while (index < text.Length && text[index] is ' ' or '\t' or '>') index++;
        return index;
    }

    /// <summary>Returns the offset behind the spaces and tabs at an offset.</summary>
    internal static int SkipSpaces(string text, int index) {
        while (index < text.Length && text[index] is ' ' or '\t') index++;
        return index;
    }

    /// <summary>Returns the offset of the next line break, or the length of the text.</summary>
    internal static int EndOfLine(string text, int index) {
        int end = text.IndexOf('\n', index);
        return end < 0 ? text.Length : end;
    }

    private static int RunLength(string text, int start) {
        int index = start;
        while (index < text.Length && text[index] == text[start]) index++;
        return index - start;
    }

    /// <summary>Whether only white space stands between an offset and the end of its line.</summary>
    private static bool IsBlank(string text, int index, int end) {
        while (index < end && text[index] != '\n') {
            if (!char.IsWhiteSpace(text[index++])) return false;
        }
        return true;
    }

    private static int NextLine(string text, int index, List<int>? parts) {
        int limit = text.Length;
        if (parts != null) {
            int part = parts.BinarySearch(index + 1);
            if (part < 0) part = ~part;
            if (part < parts.Count && parts[part] < limit) limit = parts[part];
        }
        // A line can go on over many parts, so the search stops where the part does.
        int end = text.IndexOf('\n', index, limit - index);
        return end < 0 ? limit : end + 1;
    }
}
