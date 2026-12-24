using System.Globalization;
using System.Text;

namespace OfficeIMO.Markdown;

/// <summary>
/// Replaces the content of inline code outside fenced blocks with tokens, so text repairs can't change it, and puts it
/// back afterwards. Tokens keep their backticks, because some repairs treat text with code in it differently.
/// </summary>
internal sealed class MarkdownInlineCodeProtector {
    private readonly List<string> _code = new();
    private readonly char _token;
    private static readonly char[] LineEndings = { '\r', '\n' };

    /// <param name="markdown">Markdown text.</param>
    /// <param name="protectUnclosed">Whether a code span that never closes is protected up to the end of its paragraph.</param>
    public MarkdownInlineCodeProtector(string markdown, bool protectUnclosed) {
        if (markdown.IndexOf('`') < 0) {
            Text = markdown;
            return;
        }

        // A character the text doesn't use, so a token can't be confused with the text around it. The first candidates are
        // private-use characters, which no repair treats as a letter, digit or space.
        _token = '\uE000';
        while (_token < char.MaxValue && markdown.IndexOf(_token) >= 0) {
            _token++;
        }

        Text = markdown.IndexOf(_token) >= 0
            ? markdown
            : MarkdownFence.ApplyTransformOutsideFencedCodeBlocks(markdown, segment => Protect(segment, protectUnclosed));
    }

    /// <summary>The text with every code span replaced by a token.</summary>
    public string Text { get; }

    /// <param name="text">Text with tokens.</param>
    /// <param name="joinLines">Whether code between single backticks is put back on one line.</param>
    public string Restore(string text, bool joinLines = false) {
        if (_code.Count == 0) {
            return text;
        }

        var output = new StringBuilder(text.Length);
        var position = 0;
        while (position < text.Length) {
            var start = text.IndexOf(_token, position);
            var end = start < 0 ? -1 : text.IndexOf(_token, start + 1);
            if (end < 0) {
                break;
            }

            // The token stands for the code including its backticks.
            output.Append(text, position, start - 1 - position);
            var code = _code[int.Parse(text.Substring(start + 1, end - start - 1), NumberStyles.None, CultureInfo.InvariantCulture)];
            output.Append(joinLines ? JoinLines(code) : code);
            position = end + 2;
        }

        return output.Append(text, position, text.Length - position).ToString();
    }

    private static string JoinLines(string code) =>
        code[1] == '`' || code.IndexOfAny(LineEndings) < 0
            ? code
            : "`" + code.Substring(1, code.Length - 2).Replace("\r\n", " ").Replace('\r', ' ').Replace('\n', ' ').Trim() + "`";

    private string Protect(string text, bool protectUnclosed) {
        if (text.IndexOf('`') < 0) {
            return text;
        }

        var output = new StringBuilder(text.Length);
        var runs = new List<(int Start, int Length)>();
        var paragraphStart = 0;
        while (paragraphStart < text.Length) {
            var paragraphEnd = FindParagraphEnd(text, paragraphStart, runs);
            ProtectParagraph(text, paragraphStart, paragraphEnd, runs, protectUnclosed, output);
            paragraphStart = paragraphEnd;
        }

        return output.ToString();
    }

    // A code span can't continue past a blank line, a heading, a rule or into a quote or the next list item, so each of these is matched on its own.
    private static int FindParagraphEnd(string text, int start, List<(int Start, int Length)> runs) {
        runs.Clear();
        // Text in a quote follows the same rules after its markers.
        var isQuote = IsQuote(text, start);
        var position = SkipQuoteMarkers(text, start);
        var isHeading = IsHeading(text, position);
        var isListItem = IsListItem(text, position);
        var isTableRow = IsTableRow(text, position);
        var lineIsBlank = true;
        while (position < text.Length) {
            var c = text[position];
            if (c == '`') {
                var runStart = position;
                while (position < text.Length && text[position] == '`') {
                    position++;
                }

                runs.Add((runStart, position - runStart));
                lineIsBlank = false;
                continue;
            }

            position++;
            if (c == '\n' || (c == '\r' && (position >= text.Length || text[position] != '\n'))) {
                var content = SkipQuoteMarkers(text, position);
                if (lineIsBlank || isHeading || IsHeading(text, content) || (!isQuote && IsQuote(text, position)) || (isTableRow && IsTableRow(text, content)) || (isListItem ? IsListItem(text, content) : IsListItemAfterText(text, content))) {
                    return position;
                }

                position = content;
                lineIsBlank = true;
            } else if (!char.IsWhiteSpace(c)) {
                lineIsBlank = false;
            }
        }

        return position;
    }

    private static bool IsHeading(string text, int lineStart) {
        var position = lineStart;
        while (position < text.Length && text[position] == ' ') {
            position++;
        }

        var isIndentedAsText = position - lineStart <= 3;
        if (isIndentedAsText && IsUnderline(text, position)) {
            return true;
        }

        var markers = 0;
        while (position < text.Length && text[position] == '#') {
            position++;
            markers++;
        }

        return isIndentedAsText && markers is > 0 and <= 6 && (position == text.Length || char.IsWhiteSpace(text[position]));
    }

    // The line that makes the text above it a heading, or a rule. Either one ends the paragraph.
    private static bool IsUnderline(string text, int position) {
        var start = position;
        if (position == text.Length || text[position] is not ('=' or '-' or '*' or '_')) {
            return false;
        }

        while (position < text.Length && text[position] == text[start]) {
            position++;
        }

        var length = position - start;
        position = SkipSpaces(text, position);
        return (length >= 3 || text[start] is '=' or '-') && (position == text.Length || text[position] is '\r' or '\n');
    }

    private static bool IsTableRow(string text, int lineStart) {
        var position = SkipSpaces(text, lineStart);
        return position < text.Length && text[position] == '|';
    }

    private static int SkipQuoteMarkers(string text, int lineStart) {
        while (IsQuote(text, lineStart)) {
            lineStart = text.IndexOf('>', lineStart) + 1;
            if (lineStart < text.Length && text[lineStart] == ' ') {
                lineStart++;
            }
        }

        return lineStart;
    }

    private static bool IsQuote(string text, int lineStart) {
        var position = lineStart;
        while (position < text.Length && text[position] == ' ') {
            position++;
        }

        return position - lineStart <= 3 && position < text.Length && text[position] == '>';
    }

    private static bool IsListItem(string text, int lineStart) {
        var position = SkipSpaces(text, lineStart);
        var digits = position;
        while (position < text.Length && text[position] is >= '0' and <= '9') {
            position++;
        }

        return position + 1 < text.Length
            && (position > digits ? text[position] is '.' or ')' : text[position] is '-' or '*' or '+')
            && text[position + 1] is ' ' or '\t';
    }

    // Below a line of text only a bullet or the number one starts a list, and only when the item has content.
    private static bool IsListItemAfterText(string text, int lineStart) {
        var position = lineStart;
        while (position < text.Length && text[position] == ' ') {
            position++;
        }

        if (position - lineStart > 3 || !IsListItem(text, position)) {
            return false;
        }

        if (text[position] is >= '0' and <= '9') {
            while (text[position] == '0') {
                position++;
            }

            if (text[position] != '1' || text[position + 1] is >= '0' and <= '9') {
                return false;
            }

            position++;
        }

        position = SkipSpaces(text, position + 1);
        return position < text.Length && text[position] is not ('\r' or '\n');
    }

    private static int SkipSpaces(string text, int position) {
        while (position < text.Length && text[position] is ' ' or '\t') {
            position++;
        }

        return position;
    }

    private void ProtectParagraph(
        string text,
        int start,
        int end,
        List<(int Start, int Length)> runs,
        bool protectUnclosed,
        StringBuilder output) {
        // For each run, the next run of the same length: the only one that can close it. When the first backtick is escaped,
        // the rest of the run can still open code, which a run one shorter closes.
        var closing = new int[runs.Count];
        var closingAfterEscape = new int[runs.Count];
        var latestByLength = new Dictionary<int, int>();
        for (var i = runs.Count - 1; i >= 0; i--) {
            closing[i] = latestByLength.TryGetValue(runs[i].Length, out var next) ? next : -1;
            closingAfterEscape[i] = latestByLength.TryGetValue(runs[i].Length - 1, out next) ? next : -1;
            latestByLength[runs[i].Length] = i;
        }

        // The line break at the end stays outside, because a fence may follow it.
        var contentEnd = end;
        while (contentEnd > start && text[contentEnd - 1] is '\r' or '\n') {
            contentEnd--;
        }

        var position = start;
        for (var i = 0; i < runs.Count; i++) {
            var openStart = runs[i].Start;
            if (openStart < position) {
                continue;
            }

            var closingRun = closing[i];
            if (IsEscaped(text, position, openStart)) {
                if (runs[i].Length == 1) {
                    continue;
                }

                openStart++;
                closingRun = closingAfterEscape[i];
            }

            if (closingRun < 0 && !protectUnclosed) {
                continue;
            }

            var codeEnd = closingRun < 0 ? contentEnd : runs[closingRun].Start + runs[closingRun].Length;
            output.Append(text, position, openStart - position);
            output.Append('`').Append(_token).Append(_code.Count.ToString(CultureInfo.InvariantCulture)).Append(_token).Append('`');
            _code.Add(text.Substring(openStart, codeEnd - openStart));
            position = codeEnd;
        }

        output.Append(text, position, end - position);
    }

    private static bool IsEscaped(string text, int from, int position) {
        var backslashes = 0;
        while (position - backslashes - 1 >= from && text[position - backslashes - 1] == '\\') {
            backslashes++;
        }

        return backslashes % 2 == 1;
    }
}
