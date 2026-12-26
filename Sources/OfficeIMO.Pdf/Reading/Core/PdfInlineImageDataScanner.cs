namespace OfficeIMO.Pdf;

internal static class PdfInlineImageDataScanner {
    // How far the text after a possible EI is read to tell it from image data. Every candidate reads at most this much.
    private const int MaximumLookahead = 512;

    public static int FindLength(string content, int dataStart) =>
        FindLength(new PdfStringContentText(content), dataStart);

    public static bool IsTerminatorAt(string content, int index) =>
        IsTerminatorAt(new PdfStringContentText(content), index);

    // Generic over the content text, so a byte-backed content stream is scanned in place
    // instead of being copied into a string first.
    public static int FindLength<TText>(TText content, int dataStart) where TText : struct, IPdfContentText {
        int index = dataStart;
        while (index + 2 < content.Length) {
            if (char.IsWhiteSpace(content[index]) &&
                content[index + 1] == 'E' &&
                content[index + 2] == 'I' &&
                (index + 3 >= content.Length || IsDelimiter(content[index + 3])) &&
                IsLikelyContentAfterInlineImage(content, index + 3)) {
                return index - dataStart;
            }

            index++;
        }

        return -1;
    }

    public static bool IsTerminatorAt<TText>(TText content, int index) where TText : struct, IPdfContentText =>
        index + 1 < content.Length &&
        content[index] == 'E' &&
        content[index + 1] == 'I' &&
        (index + 2 >= content.Length || IsDelimiter(content[index + 2])) &&
        IsLikelyContentAfterInlineImage(content, index + 2);

    private static bool IsLikelyContentAfterInlineImage<TText>(TText content, int index) where TText : struct, IPdfContentText {
        // Plain white space says nothing about what follows, and no two candidates share a run of it.
        while (index < content.Length && PdfContentStreamInterpreter.IsWhiteSpace(content[index])) index++;
        int limit = Math.Min(content.Length, index + MaximumLookahead);
        SkipWhitespaceAndComments(content, ref index, limit);
        if (index >= limit) {
            return true;
        }

        string token = ReadToken(content, index, limit, out int afterToken);
        if (IsKnownContentOperator(token)) {
            return true;
        }

        if (!IsLikelyOperandStart(content[index])) {
            return false;
        }

        int scan = afterToken;
        int window = limit;
        limit = Math.Min(limit, index + 128);
        while (scan < limit) {
            SkipWhitespaceAndComments(content, ref scan, limit);
            if (scan >= limit) {
                return false;
            }

            if (scan + 1 < content.Length &&
                content[scan] == 'E' &&
                content[scan + 1] == 'I' &&
                (scan + 2 >= content.Length || IsDelimiter(content[scan + 2]))) {
                return false;
            }

            // An operand such as the /ActualText of marked content can be long, and its text can hold any word.
            int stringEnd = FindStringEnd(content, scan, window);
            if (stringEnd > scan) {
                // The search stops inside a string only when content follows it. At the end of the content no operator can follow.
                if (stringEnd == window && window < content.Length) return true;
                limit = Math.Min(window, limit + stringEnd - scan);
                scan = stringEnd;
                continue;
            }

            string next = ReadToken(content, scan, limit, out int nextIndex);
            if (next.Length == 0) {
                scan++;
                continue;
            }

            if ((nextIndex < limit || limit == content.Length) && IsKnownContentOperator(next)) {
                return true;
            }

            scan = nextIndex;
        }

        return false;
    }

    /// <summary>Finds where a literal or hexadecimal string ends: <paramref name="limit"/> when it goes on, <paramref name="start"/> when there is none.</summary>
    private static int FindStringEnd<TText>(TText content, int start, int limit) where TText : struct, IPdfContentText {
        int index = start + 1;
        if (content[start] == '<') {
            while (index < limit && (Uri.IsHexDigit(content[index]) || PdfContentStreamInterpreter.IsWhiteSpace(content[index]))) index++;
            return index >= limit ? limit : content[index] == '>' ? index + 1 : start;
        }

        if (content[start] != '(') return start;
        for (int depth = 1; index < limit; index++) {
            char value = content[index];
            if (value == '\\') index++;
            else if (value == '(') depth++;
            else if (value == ')' && --depth == 0) return index + 1;
        }
        return limit;
    }

    private static bool IsLikelyOperandStart(char ch) =>
        ch == '/' ||
        ch == '[' ||
        ch == '<' ||
        ch == '(' ||
        ch == '+' ||
        ch == '-' ||
        ch == '.' ||
        char.IsDigit(ch);

    private static string ReadToken<TText>(TText content, int index, int limit, out int nextIndex) where TText : struct, IPdfContentText {
        nextIndex = index;
        if (index >= content.Length) {
            return string.Empty;
        }

        char ch = content[index];
        if (ch == '\'' || ch == '"') {
            nextIndex = index + 1;
            return ch.ToString();
        }

        int start = index;
        while (nextIndex < limit && !IsDelimiter(content[nextIndex])) {
            nextIndex++;
        }

        return content.Substring(start, nextIndex - start);
    }

    private static void SkipWhitespaceAndComments<TText>(TText content, ref int index, int limit) where TText : struct, IPdfContentText {
        while (index < limit) {
            while (index < limit && PdfContentStreamInterpreter.IsWhiteSpace(content[index])) {
                index++;
            }

            if (index >= limit || content[index] != '%') {
                return;
            }

            while (index < limit && content[index] != '\r' && content[index] != '\n') {
                index++;
            }
        }
    }

    private static bool IsKnownContentOperator(string token) {
        switch (token) {
            case "q":
            case "Q":
            case "cm":
            case "w":
            case "J":
            case "j":
            case "M":
            case "d":
            case "ri":
            case "i":
            case "gs":
            case "m":
            case "l":
            case "c":
            case "v":
            case "y":
            case "h":
            case "re":
            case "S":
            case "s":
            case "f":
            case "F":
            case "f*":
            case "B":
            case "B*":
            case "b":
            case "b*":
            case "n":
            case "W":
            case "W*":
            case "BT":
            case "BI":
            case "ET":
            case "Tc":
            case "Tw":
            case "Tz":
            case "TL":
            case "Tf":
            case "Tr":
            case "Ts":
            case "Td":
            case "TD":
            case "Tm":
            case "T*":
            case "Tj":
            case "TJ":
            case "'":
            case "\"":
            case "d0":
            case "d1":
            case "CS":
            case "cs":
            case "SC":
            case "SCN":
            case "sc":
            case "scn":
            case "G":
            case "g":
            case "RG":
            case "rg":
            case "K":
            case "k":
            case "sh":
            case "Do":
            case "MP":
            case "DP":
            case "BMC":
            case "BDC":
            case "EMC":
            case "BX":
            case "EX":
                return true;
            default:
                return false;
        }
    }

    private static bool IsDelimiter(char ch) =>
        PdfContentStreamInterpreter.IsWhiteSpace(ch) ||
        ch == '/' ||
        ch == '[' ||
        ch == ']' ||
        ch == '<' ||
        ch == '>' ||
        ch == '(' ||
        ch == ')' ||
        ch == '%';
}
