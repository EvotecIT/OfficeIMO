namespace OfficeIMO.Markdown;

using System.Text;

/// <summary>
/// Helpers for repairing malformed ordered-list spacing in markdown text.
/// </summary>
internal static class MarkdownOrderedLists {
    /// <summary>Puts a blank line between ordered list items on neighbouring lines. The text must not contain fenced blocks.</summary>
    public static string SeparateAdjacentOrderedListItems(string markdown) {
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

            var isItem = IsOrderedListLine(markdown.Substring(lineStart, lineEnd - lineStart));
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

    private static readonly char[] LineEndings = { '\r', '\n' };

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
