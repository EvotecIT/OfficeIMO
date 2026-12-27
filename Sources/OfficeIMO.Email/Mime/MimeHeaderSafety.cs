namespace OfficeIMO.Email;

/// <summary>Normalizes caller-controlled header fields before artifact serialization.</summary>
internal static class MimeHeaderSafety {
    /// <summary>
    /// Drops the characters that no field name may contain. A name that loses some gets the prefix "X-", because the rest
    /// may be the name of another field: a damaged "Sub ject" must not become the subject.
    /// </summary>
    internal static string SanitizeName(string value) {
        if (MimeHeaderParser.IsValidFieldName(value)) return value;
        var result = new StringBuilder(value.Length + 2);
        foreach (char character in value) {
            if (MimeHeaderParser.IsValidFieldNameCharacter(character)) result.Append(character);
        }
        if (result.Length == 0) return "X-OfficeIMO-Header";
        string name = result.ToString();
        return name.StartsWith("X-", StringComparison.OrdinalIgnoreCase) ? name : "X-" + name;
    }

    /// <summary>Puts a value on one line and drops its control characters, which no header field may contain.</summary>
    internal static string SanitizeValue(string value) => RemoveControls(value, keepWhiteSpace: true);

    /// <summary>Drops every control character, including line breaks and tabs.</summary>
    internal static string RemoveControls(string value, bool keepWhiteSpace = false) {
        int index = 0;
        while (index < value.Length && (!char.IsControl(value[index]) || keepWhiteSpace && value[index] == '\t')) index++;
        if (index == value.Length) return value;
        var result = new StringBuilder(value.Length).Append(value, 0, index);
        for (; index < value.Length; index++) {
            char character = value[index];
            if (!char.IsControl(character) || keepWhiteSpace && character == '\t') result.Append(character);
            else if (keepWhiteSpace && character == '\n') result.Append(' ');
        }
        return result.ToString();
    }

    /// <summary>Header fields that hold a list of mailboxes, besides those that the message model writes.</summary>
    internal static bool IsAddressList(string name) => AddressLists.Contains(name);

    /// <summary>
    /// Header fields with a defined syntax other than free text. An encoded word is not allowed in them, except in a
    /// phrase such as the name of a mailing list (RFC 2047 section 5).
    /// </summary>
    internal static bool IsStructured(string name) => Structured.Contains(name) || IsAddressList(name) ||
        name.StartsWith("List-", StringComparison.OrdinalIgnoreCase) || name.StartsWith("ARC-", StringComparison.OrdinalIgnoreCase) ||
        name.StartsWith("Content-", StringComparison.OrdinalIgnoreCase) &&
        !name.Equals("Content-Description", StringComparison.OrdinalIgnoreCase);

    private static readonly HashSet<string> AddressLists = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
        "Resent-From", "Resent-Sender", "Resent-To", "Resent-Cc", "Resent-Bcc", "Resent-Reply-To",
        "Errors-To", "Delivered-To", "Envelope-To", "X-Original-To", "Mail-Followup-To", "Mail-Reply-To", "Apparently-To"
    };

    private static readonly HashSet<string> Structured = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
        "Received", "Return-Path", "Resent-Date", "Resent-Message-ID", "Date", "Message-ID", "References", "In-Reply-To", "MIME-Version",
        "DKIM-Signature", "DomainKey-Signature", "Authentication-Results", "Received-SPF", "Auto-Submitted", "Autocrypt",
        "Accept-Language", "X-Accept-Language", "Thread-Index", "Original-Message-ID", "Supersedes", "Expires"
    };
}
