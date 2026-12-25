namespace OfficeIMO.Email;

internal static partial class MimeWriter {
    internal static string FormatAddress(EmailAddress address) {
        string? display = string.IsNullOrWhiteSpace(address.DisplayName) ? null : address.DisplayName;
        if (string.IsNullOrWhiteSpace(address.Address)) {
            // A name without an address is an empty group. "Name <>" is not valid and is refused by some servers.
            if (display != null) return string.Concat(FormatDisplayName(display), ":;");
            string raw = MimeHeaderSafety.RemoveControls(address.RawValue ?? string.Empty).Trim();
            return MimeAddressParser.ParseMany(raw).Skip(1).Any() ? Quote(raw) : raw;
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
        return display == null ? value : string.Concat(FormatDisplayName(display), " <", value, ">");
    }

    /// <summary>
    /// Whether an address has to be changed to be written: it would name several recipients, or it has only a name.
    /// </summary>
    internal static bool HasInvalidAddress(EmailAddress address) {
        if (string.IsNullOrWhiteSpace(address.Address)) return !string.IsNullOrWhiteSpace(address.DisplayName);
        string value = MimeHeaderSafety.RemoveControls(address.Address!).Trim();
        if (!string.IsNullOrWhiteSpace(address.DisplayName)) value = value.Trim('<', '>');
        return !IsOneAddress(value) && FindMailbox(value) == null;
    }

    // Outside a quoted local part these characters end the address, start another one or hide the rest of the header.
    private static bool IsOneAddress(string value) {
        bool quoted = false;
        int comment = 0;
        for (int index = 0; index < value.Length; index++) {
            char character = value[index];
            if (quoted) {
                if (character == '\\') index++;
                else if (character == '"') quoted = false;
            } else if (character == '"') {
                quoted = true;
            } else if (character == '(') {
                comment++;
            } else if (character == ')') {
                if (--comment < 0) return false;
            } else if (character is ',' or ';' or '<' or '>') {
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

    private static string FormatDisplayName(string value) {
        string sanitized = MimeHeaderSafety.SanitizeValue(value);
        if (sanitized.Length > 72 || sanitized.Any(character => character < 32 || character > 126)) return EncodeHeaderText(sanitized);
        return sanitized.All(IsAddressPhraseCharacter) ? sanitized : Quote(sanitized);
    }

    private static string Quote(string value) => string.Concat("\"", value.Replace("\\", "\\\\").Replace("\"", "\\\""), "\"");

    private static bool IsAddressPhraseCharacter(char character) {
        return (character >= 'A' && character <= 'Z') || (character >= 'a' && character <= 'z') ||
            (character >= '0' && character <= '9') || character == ' ' || character == '\t' ||
            "!#$%&'*+-/=?^_`{|}~".IndexOf(character) >= 0;
    }
}
