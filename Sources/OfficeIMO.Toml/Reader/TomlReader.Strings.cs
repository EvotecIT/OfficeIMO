namespace OfficeIMO.Toml;

public sealed partial class TomlReader {
#if NET8_0_OR_GREATER
    private static readonly System.Buffers.SearchValues<char> BasicStops = CreateStops("\"\\");
    private static readonly System.Buffers.SearchValues<char> LiteralStops = CreateStops("'");
    private static readonly System.Buffers.SearchValues<char> CommentStops = CreateStops("");

    // Reuse the scalar rules so bulk scans stop at exactly the same error positions.
    private static System.Buffers.SearchValues<char> CreateStops(string syntax) {
        Span<char> stops = stackalloc char[128];
        int count = 0;
        for (char c = '\0'; c < 128; c++) {
            if (TomlScalars.IsForbiddenControl(c) || syntax.IndexOf(c) >= 0) stops[count++] = c;
        }
        return System.Buffers.SearchValues.Create(stops.Slice(0, count));
    }

    private static int FindStop(ReadOnlySpan<char> text, int start, System.Buffers.SearchValues<char> stops) {
        int relative = text.Slice(start).IndexOfAny(stops);
        return relative < 0 ? text.Length : start + relative;
    }
#endif

    private bool _basicHasEscapes;

    // Validation already inspected every character. A basic string without
    // escapes can use the literal decoder while retaining its original style.
    internal bool IsUnescapedBasic => _style == TomlStringStyle.Basic && !_basicHasEscapes;

    /// <summary>Scans a single-line basic string starting at its opening quote.</summary>
    private void ScanBasic(ReadOnlySpan<char> s, int start) {
        _basicHasEscapes = false;
        int i = start + 1;
        while (true) {
#if NET8_0_OR_GREATER
            i = FindStop(s, i, BasicStops);
#endif
            if (i >= s.Length) throw Error(TomlErrorCodes.UnterminatedString, "The string is not closed.", start);
            char ch = s[i];
            if (ch == '"') break;
            if (ch == '\\') {
                _basicHasEscapes = true;
                int length = TomlScalars.EscapeLength(s, i);
                if (length == 0) throw Error(TomlErrorCodes.InvalidEscape, "The escape sequence is not valid.", i);
                i += length;
                continue;
            }
            if (ch == '\n' || ch == '\r') throw Error(TomlErrorCodes.UnterminatedString, "The string is not closed before the end of the line.", start);
            if (TomlScalars.IsForbiddenControl(ch)) throw Error(TomlErrorCodes.InvalidCharacter, "Control characters must be escaped in strings.", i);
            i++;
        }
        Finish(TomlTokenType.String, TomlStringStyle.Basic, start, i + 1);
    }

    /// <summary>Scans a single-line literal string starting at its opening quote.</summary>
    private void ScanLiteral(ReadOnlySpan<char> s, int start) {
        int i = start + 1;
        while (true) {
#if NET8_0_OR_GREATER
            i = FindStop(s, i, LiteralStops);
#endif
            if (i >= s.Length) throw Error(TomlErrorCodes.UnterminatedString, "The string is not closed.", start);
            char ch = s[i];
            if (ch == '\'') break;
            if (ch == '\n' || ch == '\r') throw Error(TomlErrorCodes.UnterminatedString, "The string is not closed before the end of the line.", start);
            if (TomlScalars.IsForbiddenControl(ch)) throw Error(TomlErrorCodes.InvalidCharacter, "Control characters are not allowed in literal strings.", i);
            i++;
        }
        Finish(TomlTokenType.String, TomlStringStyle.Literal, start, i + 1);
    }

    /// <summary>Scans a multi-line basic string starting at its opening <c>"""</c>.</summary>
    private void ScanMultilineBasic(ReadOnlySpan<char> s, int start) {
        int line = _line, lineStart = _lineStart;
        int i = start + 3;
        while (true) {
            if (i >= s.Length) {
                if (_final) throw new TomlException(TomlErrorCodes.UnterminatedString, "The multi-line string is not closed.", Position(start, line, lineStart));
                int shift = More(start, i, line, lineStart);
                start -= shift;
                i -= shift;
                lineStart -= shift;
                s = Text;
                continue;
            }
            char ch = s[i];
            if (ch == '"') {
                int run = QuoteRun(s, i, '"');
                if (run >= 3) {
                    if (run > 5) throw Error(TomlErrorCodes.UnexpectedToken, "A multi-line string can end with at most two quotes before its closing delimiter.", i + 5);
                    i += run;
                    break;
                }
                i += run;
                continue;
            }
            if (ch == '\\') {
                if (i + 1 < s.Length && (s[i + 1] == ' ' || s[i + 1] == '\t' || s[i + 1] == '\n' || s[i + 1] == '\r')) {
                    // A line-ending backslash: only whitespace may follow it on its line.
                    int j = i + 1;
                    while (j < s.Length && (s[j] == ' ' || s[j] == '\t')) j++;
                    if (j >= s.Length || (s[j] != '\n' && !(s[j] == '\r' && j + 1 < s.Length && s[j + 1] == '\n'))) {
                        throw Error(TomlErrorCodes.InvalidEscape, "Only whitespace may follow a line-ending backslash.", i);
                    }
                    i = j;
                    continue;
                }
                int length = TomlScalars.EscapeLength(s, i);
                if (length == 0) throw Error(TomlErrorCodes.InvalidEscape, "The escape sequence is not valid.", i);
                i += length;
                continue;
            }
            i = ScanMultilineChar(s, i, ch);
        }
        FinishMultiline(TomlStringStyle.MultilineBasic, start, i, line, lineStart);
    }

    /// <summary>Scans a multi-line literal string starting at its opening <c>'''</c>.</summary>
    private void ScanMultilineLiteral(ReadOnlySpan<char> s, int start) {
        int line = _line, lineStart = _lineStart;
        int i = start + 3;
        while (true) {
            if (i >= s.Length) {
                if (_final) throw new TomlException(TomlErrorCodes.UnterminatedString, "The multi-line string is not closed.", Position(start, line, lineStart));
                int shift = More(start, i, line, lineStart);
                start -= shift;
                i -= shift;
                lineStart -= shift;
                s = Text;
                continue;
            }
            char ch = s[i];
            if (ch == '\'') {
                int run = QuoteRun(s, i, '\'');
                if (run >= 3) {
                    if (run > 5) throw Error(TomlErrorCodes.UnexpectedToken, "A multi-line string can end with at most two quotes before its closing delimiter.", i + 5);
                    i += run;
                    break;
                }
                i += run;
                continue;
            }
            i = ScanMultilineChar(s, i, ch);
        }
        FinishMultiline(TomlStringStyle.MultilineLiteral, start, i, line, lineStart);
    }

    /// <summary>Checks one content character of a multi-line string, counting lines, and returns the next index.</summary>
    private int ScanMultilineChar(ReadOnlySpan<char> s, int i, char ch) {
        if (ch == '\n') {
            _line++;
            _lineStart = i + 1;
            return i + 1;
        }
        if (ch == '\r') {
            if (i + 1 >= s.Length || s[i + 1] != '\n') throw Error(TomlErrorCodes.InvalidCharacter, "A carriage return must be followed by a line feed.", i);
            _line++;
            _lineStart = i + 2;
            return i + 2;
        }
        if (TomlScalars.IsForbiddenControl(ch)) throw Error(TomlErrorCodes.InvalidCharacter, "Control characters are not allowed in strings.", i);
        return i + 1;
    }

    /// <summary>
    /// Reads more input while a multi-line string continues past the visible text, failing once the string is already
    /// longer than <see cref="TomlReaderOptions.MaxScalarLength"/>. Returns how far the text moved.
    /// </summary>
    private int More(int start, int i, int line, int lineStart) {
        if (i - start > _options.MaxScalarLength) throw new TomlLimitExceededException(nameof(TomlReaderOptions.MaxScalarLength), _options.MaxScalarLength, Position(start, line, lineStart));
        return Fill(start);
    }

    private static int QuoteRun(ReadOnlySpan<char> s, int i, char quote) {
        int run = 0;
        while (i + run < s.Length && s[i + run] == quote) run++;
        return run;
    }

    private void Finish(TomlTokenType type, TomlStringStyle style, int start, int end) {
        if (end - start > _options.MaxScalarLength) throw new TomlLimitExceededException(nameof(TomlReaderOptions.MaxScalarLength), _options.MaxScalarLength, Position(start));
        _style = style;
        Token(type, start, end - start);
    }

    private void FinishMultiline(TomlStringStyle style, int start, int end, int line, int lineStart) {
        if (end - start > _options.MaxScalarLength) throw new TomlLimitExceededException(nameof(TomlReaderOptions.MaxScalarLength), _options.MaxScalarLength, Position(start, line, lineStart));
        _style = style;
        _pos = end;
        Token(TomlTokenType.String, start, line, lineStart);
    }
}
