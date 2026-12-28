namespace OfficeIMO.Email;

/// <summary>
/// Finds the related resources that HTML content refers to. The content is read once, however many attachments are looked up.
/// </summary>
internal sealed class MimeRelatedResourceReferences {
    private readonly string? _html;
    private HashSet<string>? _contentIds;
    private HashSet<string>? _contentLocations;

    internal MimeRelatedResourceReferences(string? html) => _html = string.IsNullOrWhiteSpace(html) ? null : html;

    internal bool Contains(EmailAttachment attachment) => _html != null &&
        (!string.IsNullOrWhiteSpace(attachment.ContentId) && ContainsContentId(attachment.ContentId!) ||
            !string.IsNullOrWhiteSpace(attachment.ContentLocation) && ContainsContentLocation(attachment.ContentLocation!));

    private bool ContainsContentId(string contentId) {
        _contentIds ??= new HashSet<string>(ReadContentIds(_html!).Select(DecodeReference), StringComparer.OrdinalIgnoreCase);
        string expected = contentId.Trim().Trim('<', '>');
        return expected.Length > 0 && _contentIds.Contains(expected);
    }

    private bool ContainsContentLocation(string contentLocation) {
        _contentLocations ??= new HashSet<string>(ReadContentLocations(_html!).Select(DecodeReference), StringComparer.Ordinal);
        string expected = DecodeReference(contentLocation.Trim());
        return expected.Length > 0 && _contentLocations.Contains(expected);
    }

    private static IEnumerable<string> ReadContentIds(string html) {
        int searchStart = 0;
        while (searchStart < html.Length) {
            int marker = html.IndexOf("cid:", searchStart, StringComparison.OrdinalIgnoreCase);
            if (marker < 0) yield break;
            if (marker > 0 && IsSchemeCharacter(html[marker - 1])) {
                searchStart = marker + 4;
                continue;
            }

            int valueStart = marker + 4;
            int valueEnd = valueStart;
            while (valueEnd < html.Length && !IsCidTerminator(html[valueEnd])) valueEnd++;
            if (valueEnd > valueStart) yield return html.Substring(valueStart, valueEnd - valueStart);
            // Some identifiers have characters that a URL should escape. In quotation marks, the whole value can be one.
            int fullEnd = marker > 0 && html[marker - 1] is '"' or '\'' ? html.IndexOf(html[marker - 1], valueEnd) : -1;
            if (fullEnd > valueEnd) yield return html.Substring(valueStart, fullEnd - valueStart);
            searchStart = valueEnd;
        }
    }

    private static IEnumerable<string> ReadContentLocations(string html) {
        int searchStart = 0;
        while (searchStart < html.Length) {
            int equals = html.IndexOf('=', searchStart);
            if (equals < 0) break;
            string? attributeName = GetReferenceAttributeName(html, equals);
            if (attributeName == null) {
                searchStart = equals + 1;
                continue;
            }
            int valueStart = SkipWhitespace(html, equals + 1);
            if (TryReadValue(html, valueStart, out string value, out int valueEnd)) {
                if (string.Equals(attributeName, "srcset", StringComparison.OrdinalIgnoreCase)) {
                    foreach (string candidate in ReadSrcSetCandidates(value)) yield return candidate;
                } else {
                    yield return value;
                }
            }
            searchStart = Math.Max(valueEnd, equals + 1);
        }

        searchStart = 0;
        while (searchStart < html.Length) {
            int marker = html.IndexOf("url(", searchStart, StringComparison.OrdinalIgnoreCase);
            if (marker < 0) yield break;
            int valueStart = SkipWhitespace(html, marker + 4);
            if (TryReadCssUrl(html, valueStart, out string value, out int valueEnd)) yield return value;
            searchStart = Math.Max(valueEnd, marker + 4);
        }
    }

    private static IEnumerable<string> ReadSrcSetCandidates(string value) {
        int candidateStart = 0;
        while (candidateStart < value.Length) {
            while (candidateStart < value.Length &&
                (char.IsWhiteSpace(value[candidateStart]) || value[candidateStart] == ',')) {
                candidateStart++;
            }
            int candidateEnd = candidateStart;
            while (candidateEnd < value.Length &&
                !char.IsWhiteSpace(value[candidateEnd]) && value[candidateEnd] != ',') {
                candidateEnd++;
            }
            if (candidateEnd > candidateStart) yield return value.Substring(candidateStart, candidateEnd - candidateStart);
            while (candidateEnd < value.Length && value[candidateEnd] != ',') candidateEnd++;
            candidateStart = candidateEnd + 1;
        }
    }

    private static bool TryReadValue(string html, int start, out string value, out int end) {
        value = string.Empty;
        end = start;
        if (start >= html.Length) return false;
        char quote = html[start] == '"' || html[start] == '\'' ? html[start++] : '\0';
        end = start;
        if (quote != '\0') {
            while (end < html.Length && html[end] != quote) end++;
        } else {
            while (end < html.Length && !char.IsWhiteSpace(html[end]) && html[end] != '>') end++;
        }
        if (end <= start) return false;
        value = html.Substring(start, end - start);
        if (end < html.Length) end++;
        return true;
    }

    private static bool TryReadCssUrl(string html, int start, out string value, out int end) {
        value = string.Empty;
        end = start;
        if (start >= html.Length) return false;
        char quote = html[start] == '"' || html[start] == '\'' ? html[start++] : '\0';
        end = start;
        if (quote != '\0') {
            while (end < html.Length && html[end] != quote) end++;
        } else {
            while (end < html.Length && html[end] != ')') end++;
        }
        int valueEnd = end;
        while (valueEnd > start && char.IsWhiteSpace(html[valueEnd - 1])) valueEnd--;
        if (valueEnd <= start) return false;
        value = html.Substring(start, valueEnd - start);
        while (end < html.Length && html[end] != ')') end++;
        if (end < html.Length) end++;
        return true;
    }

    private static string DecodeReference(string value) {
        string decoded = System.Net.WebUtility.HtmlDecode(value);
        try {
            return Uri.UnescapeDataString(decoded);
        } catch (UriFormatException) {
            return decoded;
        }
    }

    private static int SkipWhitespace(string value, int start) {
        while (start < value.Length && char.IsWhiteSpace(value[start])) start++;
        return start;
    }

    private static string? GetReferenceAttributeName(string html, int equals) {
        int end = equals - 1;
        while (end >= 0 && char.IsWhiteSpace(html[end])) end--;
        int start = end;
        while (start >= 0 && (char.IsLetterOrDigit(html[start]) || html[start] == '-' || html[start] == ':')) {
            start--;
        }
        string name = html.Substring(start + 1, end - start);
        return string.Equals(name, "src", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(name, "href", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(name, "background", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(name, "poster", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(name, "data", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(name, "action", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(name, "formaction", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(name, "cite", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(name, "longdesc", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(name, "usemap", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(name, "srcset", StringComparison.OrdinalIgnoreCase)
                ? name
                : null;
    }

    private static bool IsSchemeCharacter(char value) {
        return char.IsLetterOrDigit(value) || value == '+' || value == '-' || value == '.';
    }

    private static bool IsCidTerminator(char value) {
        return char.IsWhiteSpace(value) || value == '"' || value == '\'' || value == '<' || value == '>' ||
            value == '(' || value == ')' || value == '[' || value == ']' || value == '{' || value == '}' ||
            value == '/';
    }
}
