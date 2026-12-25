namespace OfficeIMO.Email;

internal enum MailMergeMarkerKind {
    Field,
    SectionStart,
    InvertedSectionStart,
    SectionEnd,
    EachStart,
    EachEnd
}

/// <summary>
/// One <c>{{...}}</c> marker: <c>{{Name}}</c>, <c>{{Name:format|fallback}}</c>, <c>{{#Name}}</c>, <c>{{^Name}}</c>,
/// <c>{{/Name}}</c>, <c>{{#each Name}}</c> or <c>{{/each Name}}</c>.
/// </summary>
internal sealed class MailMergeMarker {
    private MailMergeMarker(MailMergeMarkerKind kind, string name, string expression, string? format = null, string? fallback = null) {
        Kind = kind;
        Name = name;
        Source = "{{" + expression + "}}";
        Format = format;
        Fallback = fallback;
    }

    internal MailMergeMarkerKind Kind { get; }
    internal string Name { get; }
    internal string Source { get; }
    internal string? Format { get; }
    internal string? Fallback { get; }
    internal bool IsBlock => Kind != MailMergeMarkerKind.Field;
    internal bool IsBlockStart => Kind is MailMergeMarkerKind.SectionStart or MailMergeMarkerKind.InvertedSectionStart or MailMergeMarkerKind.EachStart;
    internal bool IsEach => Kind is MailMergeMarkerKind.EachStart or MailMergeMarkerKind.EachEnd;

    /// <summary>Reads the text between the braces, or returns null when it is not a marker.</summary>
    internal static MailMergeMarker? Parse(string text) {
        string expression = NormalizeSpaces(text);
        if (expression.Length == 0) return null;
        char kind = expression[0];
        if (kind is '#' or '^' or '/') {
            string rest = expression.Substring(1).TrimStart();
            bool each = kind != '^' && rest.Length > 5 && rest.StartsWith("each", StringComparison.OrdinalIgnoreCase) && rest[4] == ' ';
            string name = each ? rest.Substring(5) : rest;
            if (!IsName(name)) return null;
            return new MailMergeMarker(kind switch {
                '#' => each ? MailMergeMarkerKind.EachStart : MailMergeMarkerKind.SectionStart,
                '^' => MailMergeMarkerKind.InvertedSectionStart,
                _ => each ? MailMergeMarkerKind.EachEnd : MailMergeMarkerKind.SectionEnd
            }, name, expression);
        }

        int fallbackStart = FindFallback(expression);
        string head = fallbackStart < 0 ? expression : expression.Substring(0, fallbackStart);
        string? fallback = fallbackStart < 0 ? null : expression.Substring(fallbackStart + 1).Trim();
        int formatStart = head.IndexOf(':');
        string field = (formatStart < 0 ? head : head.Substring(0, formatStart)).Trim();
        string? format = formatStart < 0 ? null : head.Substring(formatStart + 1).Trim();
        if (!IsName(field) || format?.Length == 0) return null;
        return new MailMergeMarker(MailMergeMarkerKind.Field, field, expression, format, fallback);
    }

    // A quoted part of a format, such as d 'de' MMMM, can hold any character.
    private static int FindFallback(string expression) {
        char quote = '\0';
        int format = expression.IndexOf(':');
        for (int index = 0; index < expression.Length; index++) {
            char character = expression[index];
            if (quote != '\0') {
                if (character == quote) quote = '\0';
            } else if (character == '|') {
                return index;
            } else if (format >= 0 && index > format && character is '\'' or '"' && expression.IndexOf(character, index + 1) > 0) {
                quote = character;
            }
        }
        return -1;
    }

    private static bool IsName(string value) {
        if (value.Length == 0 || value.Length > 256 || value[value.Length - 1] == ' ' || value[0] is ' ' or '.' or '-') return false;
        foreach (char character in value) {
            if (!char.IsLetterOrDigit(character) && character is not ('_' or '.' or '-' or ' ')) return false;
        }
        return true;
    }

    // Editors wrap long lines and turn spaces into no-break spaces, also inside the braces.
    private static string NormalizeSpaces(string text) {
        var result = new StringBuilder(text.Length);
        foreach (char character in text) {
            if (character is '\u200B' or '\uFEFF' or '\u00AD') continue;
            if (!char.IsWhiteSpace(character)) result.Append(character);
            else if (result.Length > 0 && result[result.Length - 1] != ' ') result.Append(' ');
        }
        return result.ToString().TrimEnd(' ');
    }
}

/// <summary>A marker found in text, or braces that are not one when <see cref="Marker"/> is null.</summary>
internal readonly struct MailMergeMarkerSpan {
    private MailMergeMarkerSpan(int start, int end, MailMergeMarker? marker, string text) {
        Start = start;
        End = end;
        Marker = marker;
        Text = text;
    }

    internal int Start { get; }
    internal int End { get; }
    internal MailMergeMarker? Marker { get; }
    internal string Text { get; }

    internal static List<MailMergeMarkerSpan> Find(string text) {
        var spans = new List<MailMergeMarkerSpan>();
        int position = 0;
        while (position < text.Length) {
            int open = text.IndexOf("{{", position, StringComparison.Ordinal);
            if (open < 0) break;
            int close = text.IndexOf("}}", open + 2, StringComparison.Ordinal);
            int limit = close < 0 ? text.Length : close;
            int inner = text.LastIndexOf("{{", limit - 1, limit - open, StringComparison.Ordinal);
            if (inner > open && text.Substring(open, inner - open).Trim('{').Length > 0) AddMalformed(open, inner);
            if (inner > open) open = inner;
            if (close < 0) {
                AddMalformed(open, text.Length);
                break;
            }
            MailMergeMarker? marker = MailMergeMarker.Parse(text.Substring(open + 2, close - open - 2));
            if (marker == null) AddMalformed(open, close + 2);
            else spans.Add(new MailMergeMarkerSpan(open, close + 2, marker, marker.Source));
            position = close + 2;
        }
        return spans;

        void AddMalformed(int start, int end) {
            string source = text.Substring(start, Math.Min(end - start, 60)).Trim();
            spans.Add(new MailMergeMarkerSpan(start, end, null, source));
        }
    }
}
