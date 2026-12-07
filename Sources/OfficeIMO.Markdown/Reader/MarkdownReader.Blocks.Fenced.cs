using System.Globalization;
using System.Text;

namespace OfficeIMO.Markdown;

internal static partial class MarkdownReader {
    private static bool IsCodeFenceOpen(string line, out string infoString, out char fenceChar, out int fenceLength) =>
        IsCodeFenceOpen(line, out infoString, out fenceChar, out fenceLength, out _, out _);

    private static bool IsCodeFenceOpen(
        string line,
        out string infoString,
        out char fenceChar,
        out int fenceLength,
        out int fenceIndentColumns,
        out int infoPaddingColumns) =>
        IsCodeFenceOpen(line, out infoString, out fenceChar, out fenceLength, out fenceIndentColumns, out infoPaddingColumns, out _);

    private static bool IsCodeFenceOpen(
        string line,
        out string infoString,
        out char fenceChar,
        out int fenceLength,
        out int fenceIndentColumns,
        out int infoPaddingColumns,
        out int infoPaddingCharacters) {
        infoString = string.Empty;
        fenceChar = '\0';
        fenceLength = 0;
        fenceIndentColumns = 0;
        infoPaddingColumns = 0;
        infoPaddingCharacters = 0;
        if (line is null) return false;
        int indent = CountLeadingIndentColumns(line);
        if (indent > 3) return false;

        line = indent > 0 ? StripLeadingIndentColumns(line, indent) : line;
        if (line.Length < 3) return false;
        char ch = line[0];
        if (ch != '`' && ch != '~') return false;

        int run = 0;
        while (run < line.Length && line[run] == ch) run++;
        if (run < 3) return false;

        var parsedInfoString = line.Length > run ? line.Substring(run) : string.Empty;
        if (ch == '`' && parsedInfoString.IndexOf('`') >= 0) return false;

        fenceChar = ch;
        fenceLength = run;
        fenceIndentColumns = indent;
        infoPaddingColumns = CountLeadingWhitespaceColumns(parsedInfoString, indent + run + 1);
        infoPaddingCharacters = CountLeadingWhitespaceCharacters(parsedInfoString);
        infoString = parsedInfoString.Trim();
        return true;
    }
    private static bool IsCodeFenceClose(string line, char fenceChar, int fenceLength) =>
        TryGetCodeFenceCloseInfo(line, fenceChar, fenceLength, out _, out _);

    private static bool IsCodeFenceClose(MarkdownSourceLines lines, int index, char fenceChar, int fenceLength) =>
        TryGetCodeFenceCloseInfo(lines, index, fenceChar, fenceLength, out _, out _);

    // Same result as TryGetCodeFenceCloseInfo(lines[index], ...), read in place.
    private static bool TryGetCodeFenceCloseInfo(MarkdownSourceLines lines, int index, char fenceChar, int fenceLength, out int fenceIndentColumns, out int closingFenceLength) {
        fenceIndentColumns = 0;
        closingFenceLength = 0;
        lines.GetSlice(index, out var text, out int start, out int end);
        int columns = 0;
        int current = start;
        while (current < end && text[current] is ' ' or '\t') {
            columns += text[current] == '\t' ? 4 - (columns % 4) : 1;
            current++;
        }
        if (columns > 3) return false;

        int run = 0;
        while (current + run < end && text[current + run] == fenceChar) run++;
        if (run < Math.Max(3, fenceLength)) return false;
        for (int i = current + run; i < end; i++) {
            if (!char.IsWhiteSpace(text[i])) return false;
        }

        fenceIndentColumns = columns;
        closingFenceLength = run;
        return true;
    }

    // Same result as IsCodeFenceOpen(lines[index], ...). An unindented fence is read in place, so only
    // its info string is copied; an indented one goes through the string version.
    private static bool IsCodeFenceOpen(
        MarkdownSourceLines lines,
        int index,
        out string infoString,
        out char fenceChar,
        out int fenceLength,
        out int fenceIndentColumns,
        out int infoPaddingColumns,
        out int infoPaddingCharacters) {
        lines.GetSlice(index, out var text, out int start, out int end);
        if (start < end && text[start] is ' ' or '\t') {
            return IsCodeFenceOpen(lines[index], out infoString, out fenceChar, out fenceLength, out fenceIndentColumns, out infoPaddingColumns, out infoPaddingCharacters);
        }

        infoString = string.Empty;
        fenceChar = '\0';
        fenceLength = 0;
        fenceIndentColumns = 0;
        infoPaddingColumns = 0;
        infoPaddingCharacters = 0;
        if (end - start < 3) return false;
        char ch = text[start];
        if (ch != '`' && ch != '~') return false;

        int run = 0;
        while (start + run < end && text[start + run] == ch) run++;
        if (run < 3) return false;

        var parsedInfoString = end - start > run ? text.Substring(start + run, end - start - run) : string.Empty;
        if (ch == '`' && parsedInfoString.IndexOf('`') >= 0) return false;

        fenceChar = ch;
        fenceLength = run;
        infoPaddingColumns = CountLeadingWhitespaceColumns(parsedInfoString, run + 1);
        infoPaddingCharacters = CountLeadingWhitespaceCharacters(parsedInfoString);
        infoString = parsedInfoString.Trim();
        return true;
    }

    private static bool TryGetCodeFenceCloseInfo(string line, char fenceChar, int fenceLength, out int fenceIndentColumns, out int closingFenceLength) {
        fenceIndentColumns = 0;
        closingFenceLength = 0;
        if (line is null) return false;
        int indent = CountLeadingIndentColumns(line);
        if (indent > 3) return false;

        var candidate = indent > 0 ? StripLeadingIndentColumns(line, indent) : line;
        int run = 0;
        while (run < candidate.Length && candidate[run] == fenceChar) run++;
        if (run < Math.Max(3, fenceLength)) return false;
        for (int i = run; i < candidate.Length; i++) {
            if (!char.IsWhiteSpace(candidate[i])) return false;
        }

        fenceIndentColumns = indent;
        closingFenceLength = run;
        return true;
    }

    private static IMarkdownBlock CreateParsedFencedBlock(
        string infoString,
        string content,
        bool isFenced,
        string? caption,
        MarkdownLoadOptions options,
        int fenceIndentColumns = 0,
        int fenceLength = 3,
        int infoPaddingColumns = 0,
        int infoPaddingCharacters = 0,
        char fenceChar = '`',
        bool hasClosingFence = true,
        int closingFenceIndentColumns = 0,
        int closingFenceLength = 3,
        int? fencedContentLineCount = null) {
        var extendedBlock = TryCreateExtendedFencedBlock(options?.FencedBlockExtensions.AsReadOnlyList(), infoString, content, isFenced, caption);
        if (extendedBlock != null) {
            ApplyFenceSourceInfo(extendedBlock, fenceIndentColumns, fenceLength, infoPaddingColumns, infoPaddingCharacters, fenceChar, hasClosingFence, closingFenceIndentColumns, closingFenceLength, fencedContentLineCount);
            return extendedBlock;
        }

        if (options?.Math == true && isFenced && IsMathFenceLanguage(infoString)) {
            var math = new SemanticFencedBlock(MarkdownSemanticKinds.Math, infoString, content, caption);
            math.SetFenceSourceInfo(fenceIndentColumns, fenceLength, infoPaddingColumns, infoPaddingCharacters, fenceChar, hasClosingFence, closingFenceIndentColumns, closingFenceLength, fencedContentLineCount);
            return math;
        }

        var codeBlock = new CodeBlock(infoString, content, isFenced) {
            Caption = caption
        };
        codeBlock.SetFenceSourceInfo(fenceIndentColumns, fenceLength, infoPaddingColumns, infoPaddingCharacters, fenceChar, hasClosingFence, closingFenceIndentColumns, closingFenceLength, fencedContentLineCount);
        return codeBlock;
    }

    private static bool IsMathFenceLanguage(string infoString) =>
        string.Equals(MarkdownCodeFenceInfo.Parse(infoString).Language, "math", StringComparison.OrdinalIgnoreCase);

    private static void ApplyFenceSourceInfo(
        IMarkdownBlock block,
        int fenceIndentColumns,
        int fenceLength,
        int infoPaddingColumns,
        int infoPaddingCharacters,
        char fenceChar,
        bool hasClosingFence,
        int closingFenceIndentColumns,
        int closingFenceLength,
        int? fencedContentLineCount) {
        switch (block) {
            case CodeBlock code:
                code.SetFenceSourceInfo(fenceIndentColumns, fenceLength, infoPaddingColumns, infoPaddingCharacters, fenceChar, hasClosingFence, closingFenceIndentColumns, closingFenceLength, fencedContentLineCount);
                break;
            case SemanticFencedBlock semantic:
                semantic.SetFenceSourceInfo(fenceIndentColumns, fenceLength, infoPaddingColumns, infoPaddingCharacters, fenceChar, hasClosingFence, closingFenceIndentColumns, closingFenceLength, fencedContentLineCount);
                break;
        }
    }

    private static int CountLeadingWhitespaceCharacters(string text) {
        if (string.IsNullOrEmpty(text)) {
            return 0;
        }

        int count = 0;
        while (count < text.Length && char.IsWhiteSpace(text[count])) {
            count++;
        }

        return count;
    }

    private static int CountLeadingWhitespaceColumns(string text, int startColumn) {
        if (string.IsNullOrEmpty(text)) {
            return 0;
        }

        int column = Math.Max(1, startColumn);
        int initialColumn = column;
        for (int i = 0; i < text.Length && char.IsWhiteSpace(text[i]); i++) {
            column = MarkdownSourceColumns.AdvanceColumn(column, text[i]);
        }

        return column - initialColumn;
    }

    internal static IMarkdownBlock? TryCreateExtendedFencedBlock(
        IReadOnlyList<MarkdownFencedBlockExtension>? extensions,
        string infoString,
        string content,
        bool isFenced,
        string? caption) {
        if (extensions == null || extensions.Count == 0) {
            return null;
        }

        var context = new MarkdownFencedBlockFactoryContext(infoString, content, isFenced, caption);
        for (int i = extensions.Count - 1; i >= 0; i--) {
            var extension = extensions[i];
            if (extension == null || !FencedBlockExtensionHandlesLanguage(extension, context.Language)) {
                continue;
            }

            var block = extension.CreateBlock(context);
            if (block == null) {
                continue;
            }

            if (block is MarkdownObject markdownObject && markdownObject.Attributes.IsEmpty) {
                markdownObject.SetAttributes(MarkdownAttributeSet.Create(
                    context.FenceInfo.ElementId,
                    context.FenceInfo.Classes,
                    context.FenceInfo.Attributes));
            }

            if (!string.IsNullOrWhiteSpace(caption) && block is ICaptionable captionable && string.IsNullOrWhiteSpace(captionable.Caption)) {
                captionable.Caption = caption;
            }

            return block;
        }

        return null;
    }

    // Same result as RemoveSingleTrailingLineEnding(builder.ToString()), with one copy; releases the builder.
    private static string ToStringWithoutSingleTrailingLineEnding(System.Text.StringBuilder builder) {
        int length = builder.Length;
        if (length >= 2 && builder[length - 2] == '\r' && builder[length - 1] == '\n') {
            length -= 2;
        } else if (length >= 1 && (builder[length - 1] == '\n' || builder[length - 1] == '\r')) {
            length--;
        }

        string text = length == 0 ? string.Empty : builder.ToString(0, length);
        MarkdownStringBuilderCache.Release(builder);
        return text;
    }

    private static string RemoveSingleTrailingLineEnding(string text) {
        if (string.IsNullOrEmpty(text)) {
            return string.Empty;
        }

        if (text.EndsWith("\r\n", StringComparison.Ordinal)) {
            return text.Substring(0, text.Length - 2);
        }

        if (text[text.Length - 1] == '\n' || text[text.Length - 1] == '\r') {
            return text.Substring(0, text.Length - 1);
        }

        return text;
    }

    private static bool FencedBlockExtensionHandlesLanguage(MarkdownFencedBlockExtension extension, string language) {
        var languages = extension.Languages;
        if (languages == null || languages.Count == 0) {
            return false;
        }

        for (int i = 0; i < languages.Count; i++) {
            var candidate = languages[i];
            if (!string.IsNullOrWhiteSpace(candidate) && string.Equals(candidate, language, StringComparison.OrdinalIgnoreCase)) {
                return true;
            }
        }

        return false;
    }

    private static bool TryParseCaption(string line, out string caption) {
        caption = string.Empty;
        if (string.IsNullOrEmpty(line)) return false;
        var t = line.Trim();
        if (t.Length >= 3 && t[0] == '_' && t[t.Length - 1] == '_' && t.IndexOf('_', 1) == t.Length - 1) { caption = t.Substring(1, t.Length - 2); return true; }
        return false;
    }

}
