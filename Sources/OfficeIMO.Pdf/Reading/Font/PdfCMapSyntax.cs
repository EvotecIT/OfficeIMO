namespace OfficeIMO.Pdf;

/// <summary>Shared syntax rules of character maps, which are PostScript programs.</summary>
internal static class PdfCMapSyntax {
    private static readonly char[] Starts = { '%', '(' };

    /// <summary>
    /// Replaces comments and literal strings with spaces, because neither holds mappings although both can contain text
    /// that looks like them. Every other character keeps its place, and a program without any is returned as it is.
    /// </summary>
    internal static string RemoveCommentsAndStrings(string program) {
        int start = program.IndexOfAny(Starts);
        if (start < 0) return program;
        char[]? cleaned = null;
        bool hasStrings = true;
        while (start >= 0) {
            int end = program[start] == '%' ? FindCommentEnd(program, start) : hasStrings ? FindStringEnd(program, start) : -1;
            if (end < 0) {
                // The string never ends, so neither does one that starts in it.
                hasStrings = false;
                end = start + 1;
            } else {
                cleaned ??= program.ToCharArray();
                for (int index = start; index < end; index++) cleaned[index] = ' ';
            }
            start = end < program.Length ? program.IndexOfAny(Starts, end) : -1;
        }
        return cleaned == null ? program : new string(cleaned);
    }

    private static int FindCommentEnd(string program, int start) {
        while (start < program.Length && program[start] is not ('\r' or '\n')) start++;
        return start;
    }

    /// <summary>Returns the index behind a string, whose parentheses are balanced or escaped, or -1 when it does not end.</summary>
    private static int FindStringEnd(string program, int start) {
        int depth = 0;
        for (int index = start; index < program.Length; index++) {
            switch (program[index]) {
                case '\\': index++; break;
                case '(': depth++; break;
                case ')' when --depth == 0: return index + 1;
            }
        }
        return -1;
    }
}
