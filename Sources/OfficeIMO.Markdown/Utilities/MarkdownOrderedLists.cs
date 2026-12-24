namespace OfficeIMO.Markdown;

using System.Text;

/// <summary>
/// Helpers for repairing malformed ordered-list spacing in markdown text.
/// </summary>
internal static class MarkdownOrderedLists {
    /// <summary>Puts a blank line between ordered list items on neighbouring lines. The text must not contain fenced blocks.</summary>
    /// <param name="markdown">Text between fenced blocks.</param>
    /// <param name="insideList">Whether a list is open at the start, and on return at the end, so a list continues after a fenced block.</param>
    public static string SeparateAdjacentOrderedListItems(string markdown, ref bool insideList) {
        StringBuilder? output = null;
        var copied = 0;
        var previousIsItem = false;
        var previousEnding = string.Empty;
        var position = 0;
        while (position < markdown.Length) {
            var lineStart = position;
            var lineEnd = markdown.IndexOfAny(LineEndings, position);
            if (lineEnd < 0) {
                lineEnd = markdown.Length;
            }

            var line = markdown.Substring(lineStart, lineEnd - lineStart);
            var isIndented = line.StartsWith("    ", StringComparison.Ordinal) || line.StartsWith("\t", StringComparison.Ordinal);
            if (!isIndented && !string.IsNullOrWhiteSpace(line)) {
                insideList = IsInsideList(line, insideList);
            }

            // Four spaces outside a list make code, not a nested item.
            var isItem = (insideList || !isIndented) && IsOrderedListLine(line);
            if (isItem && previousIsItem) {
                output ??= new StringBuilder(markdown.Length + 32);
                output.Append(markdown, copied, lineStart - copied).Append(previousEnding);
                copied = lineStart;
            }

            position = lineEnd;
            if (position < markdown.Length) {
                position += markdown[position] == '\r' && position + 1 < markdown.Length && markdown[position + 1] == '\n' ? 2 : 1;
            }

            previousIsItem = isItem;
            previousEnding = markdown.Substring(lineEnd, position - lineEnd);
        }

        return output == null ? markdown : output.Append(markdown, copied, markdown.Length - copied).ToString();
    }

    /// <summary>Returns whether a list is open after a line that is not blank.</summary>
    public static bool IsInsideList(string line, bool insideList) =>
        !IsThematicBreak(line) && (IsOrderedListLine(line) || IsBulletListLine(line) || (insideList && line[0] is ' ' or '\t'));

    private static readonly char[] LineEndings = { '\r', '\n' };

    private static bool IsBulletListLine(string line) {
        var text = line.Trim();
        return text[0] is '-' or '*' or '+' && (text.Length == 1 || char.IsWhiteSpace(text[1]));
    }

    // Three or more markers and nothing else, such as "* * *", draw a line.
    private static bool IsThematicBreak(string line) {
        var text = line.Trim();
        if (text[0] is not ('-' or '*' or '_')) {
            return false;
        }

        var markers = 0;
        foreach (var c in text) {
            if (c == text[0]) {
                markers++;
            } else if (!char.IsWhiteSpace(c)) {
                return false;
            }
        }

        return markers >= 3;
    }

    private static bool IsOrderedListLine(string? line) {
        if (string.IsNullOrWhiteSpace(line)) {
            return false;
        }

        var value = line!;
        var i = 0;
        while (i < value.Length && char.IsWhiteSpace(value[i])) {
            i++;
        }

        var numberStart = i;
        while (i < value.Length && char.IsDigit(value[i])) {
            i++;
        }

        if (i == numberStart || i >= value.Length || value[i] != '.') {
            return false;
        }

        i++;
        return i < value.Length && char.IsWhiteSpace(value[i]);
    }
}
