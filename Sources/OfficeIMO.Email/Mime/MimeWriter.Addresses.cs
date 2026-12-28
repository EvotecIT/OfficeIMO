namespace OfficeIMO.Email;

internal static partial class MimeWriter {
    internal static string FormatAddress(EmailAddress address) {
        string? display = string.IsNullOrWhiteSpace(address.DisplayName) ? null : address.DisplayName;
        if (string.IsNullOrWhiteSpace(address.Address)) {
            // A name without an address is an empty group. "Name <>" is not valid and is refused by some servers.
            if (display != null) return string.Concat(FormatDisplayName(display, out _), ":;");
            string raw = MimeHeaderSafety.RemoveControls(address.RawValue ?? string.Empty).Trim();
            return IsOneRawAddress(raw) ? raw : Quote(raw);
        }
        string value = MimeHeaderSafety.RemoveControls(address.Address!).Trim();
        if (display != null) value = value.Trim('<', '>');
        if (!IsOneAddress(value)) {
            if (FindMailbox(value) is { } mailbox) {
                display ??= mailbox.DisplayName;
                value = mailbox.Address!;
            } else {
                value = QuoteAddress(value);
            }
        }
        // A line with encoded words has room for little else.
        return display == null ? value : string.Concat(FormatDisplayName(display, out bool encoded), encoded ? "\r\n <" : " <", value, ">");
    }

    /// <summary>Whether an address has a name and nothing else, which is written as an empty group.</summary>
    internal static bool IsNameOnly(EmailAddress address) =>
        string.IsNullOrWhiteSpace(address.Address) && !string.IsNullOrWhiteSpace(address.DisplayName);

    /// <summary>Whether an address has to be quoted, because it would name several recipients or hide the next ones.</summary>
    internal static bool NeedsQuoting(EmailAddress address) {
        if (IsNameOnly(address)) return false;
        if (string.IsNullOrWhiteSpace(address.Address)) {
            return !IsOneRawAddress(MimeHeaderSafety.RemoveControls(address.RawValue ?? string.Empty).Trim());
        }
        string value = MimeHeaderSafety.RemoveControls(address.Address!).Trim();
        if (!string.IsNullOrWhiteSpace(address.DisplayName)) value = value.Trim('<', '>');
        return !IsOneAddress(value) && FindMailbox(value) == null;
    }

    // The original text can be an empty group, such as "undisclosed-recipients:;".
    private static bool IsOneRawAddress(string value) =>
        IsOneAddress(value, allowSeparators: true) && !MimeAddressParser.ParseMany(value).Skip(1).Any();

    // Outside a quoted local part these characters end the address, start another one or hide the rest of the header.
    private static bool IsOneAddress(string value, bool allowSeparators = false) {
        bool quoted = false;
        int comment = 0;
        for (int index = 0; index < value.Length; index++) {
            char character = value[index];
            if (quoted) {
                if (character == '\\') index++;
                else if (character == '"') quoted = false;
            } else if (comment > 0 && character is '\\' or '"') {
                // A quotation mark has no meaning in a comment, and a backslash hides the next character.
                if (character == '\\') index++;
            } else if (character == '"') {
                quoted = true;
            } else if (character == '(') {
                comment++;
            } else if (character == ')') {
                if (--comment < 0) return false;
            } else if (!allowSeparators && (character is ',' or ';' or '<' or '>')) {
                return false;
            }
        }
        return !quoted && comment == 0;
    }

    /// <summary>Finds the mailbox when the address holds a complete one, such as "Jane Doe &lt;jane@example.com&gt;".</summary>
    private static EmailAddress? FindMailbox(string value) {
        var diagnostics = new List<EmailDiagnostic>();
        EmailAddress[] mailboxes = MimeAddressParser.ParseMany(value, diagnostics, string.Empty).Take(2).ToArray();
        return mailboxes.Length == 1 && diagnostics.Count == 0 && mailboxes[0].Address is { } address &&
            address.IndexOf('@') > 0 && IsOneAddress(address) ? mailboxes[0] : null;
    }

    private static string QuoteAddress(string value) {
        int at = value.LastIndexOf('@');
        bool hasDomain = at > 0 && at < value.Length - 1;
        for (int index = at + 1; hasDomain && index < value.Length; index++) {
            hasDomain = char.IsLetterOrDigit(value[index]) || value[index] == '-' || value[index] == '.';
        }
        return hasDomain ? string.Concat(Quote(value.Substring(0, at)), value.Substring(at)) : Quote(value);
    }

    private static string FormatDisplayName(string value, out bool encoded) {
        string sanitized = MimeHeaderSafety.SanitizeValue(value);
        encoded = sanitized.Length > 72 || sanitized.Any(character => character < 32 || character > 126) || MimeTextCodec.ContainsEncodedWord(sanitized);
        // The longest name of an ordinary address field is "Reply-To: ".
        if (encoded) return EncodeHeaderText(sanitized, 10);
        return sanitized.All(IsAddressPhraseCharacter) ? sanitized : Quote(sanitized);
    }

    private static string Quote(string value) => string.Concat("\"", value.Replace("\\", "\\\\").Replace("\"", "\\\""), "\"");

    private static bool IsAddressPhraseCharacter(char character) {
        return (character >= 'A' && character <= 'Z') || (character >= 'a' && character <= 'z') ||
            (character >= '0' && character <= '9') || character == ' ' || character == '\t' ||
            "!#$%&'*+-/=?^_`{|}~".IndexOf(character) >= 0;
    }
}
