namespace OfficeIMO.Email;

internal static partial class MimeWriter {
    private const int PreferredLineLength = 78;
    private const int MaximumLineLength = 998;

    /// <summary>
    /// Formats a whole header field. ASCII text is kept as it is and folded where it has a space. Only text that a header
    /// cannot carry otherwise becomes encoded words, and never in a field with a defined syntax.
    /// </summary>
    private static string FormatHeaderField(string name, string value, bool forceEncoding = false) {
        string text = MimeHeaderSafety.SanitizeValue(value);
        bool ascii = text.All(character => character == '\t' || character >= 32 && character <= 126);
        if (MimeHeaderSafety.IsStructured(name)) {
            if (!ascii) text = MimeHeaderSafety.IsAddressList(name) ? FormatAddressList(name, text) : EncodeLeadingPhrase(text);
            // An address list is already folded between its mailboxes.
            return text.IndexOf('\n') >= 0 ? string.Concat(name, ": ", text) : FoldHeaderField(name, text, out _);
        }
        // A value that looks like an encoded word would be decoded by the reader.
        if (ascii && !forceEncoding && !MimeTextCodec.ContainsEncodedWord(text)) {
            if (text.Length <= 72 || name.Length + 2 + text.Length <= PreferredLineLength) return string.Concat(name, ": ", text);
            // Readers drop white space at both ends of a value and can drop more than one space where a line is folded.
            bool keepsSpaces = !IsBlank(text[0]) && !IsBlank(text[text.Length - 1]);
            string folded = FoldHeaderField(name, text, out int longestLine);
            if (keepsSpaces && longestLine <= MaximumLineLength) return folded;
        }
        return string.Concat(name, ": ", EncodeHeaderText(text, name.Length + 2));
    }

    /// <summary>Folds at single spaces, so the value is unchanged when a reader joins its lines.</summary>
    private static string FoldHeaderField(string name, string text, out int longestLine) {
        var result = new StringBuilder(text.Length + 32).Append(name).Append(": ");
        int lineLength = result.Length;
        int start = 0;
        longestLine = 0;
        while (start < text.Length) {
            int end = start + 1;
            while (end < text.Length && !(text[end] == ' ' && !IsBlank(text[end - 1]) &&
                end + 1 < text.Length && !IsBlank(text[end + 1]))) end++;
            if (start > 0 && lineLength + end - start > PreferredLineLength) {
                result.Append("\r\n");
                lineLength = 0;
            }
            result.Append(text, start, end - start);
            lineLength += end - start;
            longestLine = Math.Max(longestLine, lineLength);
            start = end;
        }
        return result.ToString();
    }

    /// <summary>
    /// Whether a header field that the caller added is written with a line that is longer than mail allows, because its
    /// value has a defined syntax and no space to fold at. Values that were read from a message are not checked again.
    /// </summary>
    internal static bool HasOverlongLine(EmailHeader header) {
        string name = MimeHeaderSafety.SanitizeName(header.Name);
        if (header.RawValue != null || name.Length + Encoding.UTF8.GetByteCount(header.Value) < MaximumLineLength - 2 || ManagedHeaders.Contains(name)) return false;
        return FormatHeaderField(name, header.Value).Split('\n').Any(line =>
            Encoding.UTF8.GetByteCount(line.TrimEnd('\r')) > MaximumLineLength);
    }

    private static bool IsBlank(char character) => character == ' ' || character == '\t';

    private static string FormatAddressList(string name, string value) {
        var diagnostics = new List<EmailDiagnostic>();
        EmailAddress[] addresses = MimeAddressParser.ParseMany(value, diagnostics, name).ToArray();
        // Only a name can be encoded. An address with other text stays UTF-8 (RFC 6532), so the list is not rebuilt for it.
        bool hasNameToEncode = addresses.Any(address => address.DisplayName?.Any(character => character > 126) == true);
        return !hasNameToEncode || diagnostics.Count > 0 ? value : string.Join(",\r\n ", addresses.Select(FormatAddress));
    }

    // "Phrase <identifier>", as in List-Id. RFC 6532 allows other text in these fields as UTF-8.
    private static string EncodeLeadingPhrase(string value) {
        int less = value.IndexOf('<');
        if (less <= 0 || value.Skip(less).Any(character => character > 126)) return value;
        string phrase = value.Substring(0, less).Trim();
        if (phrase.Length > 1 && phrase[0] == '"' && phrase[phrase.Length - 1] == '"') {
            phrase = phrase.Substring(1, phrase.Length - 2).Replace("\\\"", "\"");
        }
        return string.Concat(FormatDisplayName(phrase, out bool encoded), encoded ? "\r\n " : " ", value.Substring(less));
    }

    /// <summary>RFC 2557 allows no folding inside a location, only encoded words for one that needs them.</summary>
    private static string FormatContentLocation(string value) {
        const string name = "Content-Location: ";
        string text = MimeHeaderSafety.SanitizeValue(value).Trim();
        return name.Length + text.Length <= MaximumLineLength && text.All(character => character > 32 && character <= 126) &&
            !MimeTextCodec.ContainsEncodedWord(text)
            ? name + text
            : name + EncodeHeaderText(text, name.Length);
    }
}
