namespace OfficeIMO.Email;

internal static class MimeAddressParser {
    /// <summary>Code of the diagnostic for an entry that is no address. Others are about decoded text.</summary>
    internal const string InvalidAddressCode = "EMAIL_MIME_ADDRESS_INVALID";

    private enum AddressListBoundary { GroupStart, GroupEnd, GroupMember, Separator, Semicolon }

    internal static IEnumerable<EmailAddress> ParseMany(string? input) {
        if (string.IsNullOrWhiteSpace(input)) yield break;
        foreach (string item in SplitMailboxes(input!)) {
            EmailAddress? address = ParseOne(item, DecodeDisplayName);
            if (address != null) yield return address;
        }
    }

    internal static IEnumerable<EmailAddress> ParseMany(string? input, IList<EmailDiagnostic> diagnostics,
        string location) => ParseMany(input, diagnostics, diagnostics, location);

    /// <summary>Reads a list of mailboxes, with the problems of decoded display names apart from those of the addresses.</summary>
    internal static IEnumerable<EmailAddress> ParseMany(string? input, IList<EmailDiagnostic> diagnostics,
        IList<EmailDiagnostic> nameDiagnostics, string location) {
        if (string.IsNullOrWhiteSpace(input)) yield break;
        foreach (string item in SplitMailboxes(input!)) {
            EmailAddress? address = ParseOne(item,
                value => DecodeDisplayName(MimeTextCodec.DecodeHeader(value, nameDiagnostics, location)),
                value => DecodeDisplayName(MimeTextCodec.DecodeHeader(value, diagnostics, location)));
            if (address != null) yield return address;
            else AddInvalidAddressDiagnostic(diagnostics, location);
        }
    }

    /// <summary>Reads an originator field, which the message model holds as one mailbox: the first one named.</summary>
    internal static EmailAddress? ParseFirst(string? input, IList<EmailDiagnostic> diagnostics, string location) {
        if (string.IsNullOrWhiteSpace(input)) return null;
        var problems = new List<EmailDiagnostic>();
        EmailAddress? result = ParseOne(input,
            value => DecodeDisplayName(MimeTextCodec.DecodeHeader(value, problems, location)));
        // An "@" in the name can be an earlier mailbox of a list, so the list decides which one is first.
        if (result == null || result.DisplayName?.IndexOf('@') >= 0) {
            var listProblems = new List<EmailDiagnostic>();
            List<EmailAddress> list = ParseMany(input, listProblems, location).ToList();
            EmailAddress? first = SelectAuthor(list);
            // A name fragment such as "Doe/Sales" can also read as a native address. It does not replace a real mailbox.
            if (first != null && (result == null || first.Address?.IndexOf('@') >= 0)) {
                result = first;
                problems = listProblems;
            }
        }
        foreach (EmailDiagnostic problem in problems) diagnostics.Add(problem);
        if (result == null) AddInvalidAddressDiagnostic(diagnostics, location);
        return result;
    }

    /// <summary>The mailbox of an originator list that the message model holds: the first with an address.</summary>
    internal static EmailAddress? SelectAuthor(IReadOnlyList<EmailAddress> authors) =>
        authors.FirstOrDefault(author => author.Address != null) ?? authors.FirstOrDefault();

    /// <summary>All mailboxes of a retained originator header while the model still has the one that was read from it. Empty when the
    /// header names just one, or the model's author was changed since.</summary>
    internal static IReadOnlyList<EmailAddress> RetainedAuthors(string? value, EmailAddress? current, IList<EmailDiagnostic> diagnostics, string location) {
        if (value == null || current == null || !HasStructuredList(value, multipleMailboxesAreStructured: true)) return Array.Empty<EmailAddress>();
        EmailAddress[] authors = ParseMany(value, diagnostics, location).ToArray();
        return authors.Length > 1 && SelectAuthor(authors) is { } author && string.Equals(author.Address, current.Address, StringComparison.Ordinal)
            && string.Equals(author.DisplayName, current.DisplayName, StringComparison.Ordinal) ? authors : Array.Empty<EmailAddress>();
    }

    private static EmailAddress? ParseOne(string? input, Func<string, string> decodeDisplayName, Func<string, string>? decodeMailbox = null) {
        if (string.IsNullOrWhiteSpace(input)) return null;
        string raw = input!.Trim();
        if (IsCommentOnly(raw)) return null;
        int less = FindAngleAddressStart(raw);
        if (less >= 0) return ParseAngleAddress(raw, less, decodeDisplayName);
        if (raw.IndexOf('>') >= 0) return null;
        if (TryParseAddressWithTrailingComment(raw, decodeDisplayName, out EmailAddress? commented)) return commented;
        if (IsPlausibleBareAddress(raw)) return new EmailAddress(raw, null, raw);
        return ParseLooseAddress(raw, decodeDisplayName, decodeMailbox ?? decodeDisplayName);
    }

    private static EmailAddress? ParseAngleAddress(string raw, int less, Func<string, string> decodeDisplayName) {
        int start = less + 1;
        while (start < raw.Length && raw[start] == '<') start++;
        int greater = raw.IndexOf('>', SkipQuotedLocalPart(raw, start));
        string address = NormalizeAddress(greater < 0 ? raw.Substring(start) : raw.Substring(start, greater - start));
        if (greater < 0 && !IsStrictAddress(address)) return null;
        string display = decodeDisplayName(raw.Substring(0, less));
        if (greater >= 0) {
            int rest = greater + 1;
            while (rest < raw.Length && raw[rest] == '>') rest++;
            if (!HasOnlyCommentsAfter(raw, rest)) {
                // Some mailers write the name after the address. The raw value keeps any other text.
                string trailing = raw.Substring(rest);
                if (trailing.IndexOfAny(new[] { '<', '>', '@' }) >= 0) return null;
                if (display.Length == 0) display = decodeDisplayName(trailing);
            }
        }
        return new EmailAddress(address.Length == 0 ? null : address, display.Length == 0 ? null : display, raw);
    }

    /// <summary>Recovers a mailbox written without angle brackets around the address.</summary>
    private static EmailAddress? ParseLooseAddress(string raw, Func<string, string> decodeDisplayName, Func<string, string> decodeMailbox) {
        string withoutComments = RemoveComments(raw, out string? comment).Trim();
        string address = NormalizeAddress(withoutComments);
        string? display = comment;
        if (!IsStrictAddress(address)) {
            int separator = withoutComments.LastIndexOfAny(new[] { ' ', '\t' });
            address = separator < 0 ? string.Empty : withoutComments.Substring(separator + 1);
            if (separator >= 0 && IsStrictAddress(address) && withoutComments.IndexOf('@') > separator) {
                display = withoutComments.Substring(0, separator);
            } else {
                // Some mailers encode the whole mailbox. It is used only when it decodes to exactly one address.
                string decoded = MimeTextCodec.ContainsEncodedWord(raw) ? decodeMailbox(raw).Trim() : string.Empty;
                int less = decoded.IndexOf('<');
                bool angle = less >= 0 && decoded[decoded.Length - 1] == '>';
                address = angle ? decoded.Substring(less + 1, decoded.Length - less - 2) : decoded;
                if (!IsStrictAddress(address)) return null;
                display = angle ? decoded.Substring(0, less).Trim().Trim('"') : null;
                if (display != null && display.IndexOfAny(new[] { '<', '>', '@' }) >= 0) return null;
                return new EmailAddress(address, string.IsNullOrEmpty(display) ? null : display, raw);
            }
        }
        if (display != null) display = decodeDisplayName(display);
        return new EmailAddress(address, string.IsNullOrEmpty(display) ? null : display, raw);
    }

    /// <summary>Splits a list into mailboxes and rejoins names such as <c>Doe, Jane</c> that were written without quotes.</summary>
    private static IEnumerable<string> SplitMailboxes(string input) {
        var names = new List<string>();
        bool newPart = false;
        foreach (string item in Split(input, allowSemicolonSeparator: true, ObserveBoundary)) {
            // Only a comma outside a group can be part of a name: a semicolon and a comma between group members end an item.
            if (newPart) {
                foreach (string name in names) yield return name;
                names.Clear();
                newPart = false;
            }
            if (IsPossibleNamePart(item)) {
                names.Add(item);
                continue;
            }
            if (names.Count > 0) {
                int less = FindAngleAddressStart(item);
                if (less > 0 && !string.IsNullOrWhiteSpace(item.Substring(0, less))) {
                    names.Add(item);
                    yield return string.Join(",", names);
                    names.Clear();
                    continue;
                }
                foreach (string name in names) yield return name;
                names.Clear();
            }
            yield return item;
        }
        foreach (string name in names) yield return name;

        void ObserveBoundary(AddressListBoundary boundary) => newPart |= boundary != AddressListBoundary.Separator;
    }

    private static bool IsPossibleNamePart(string item) =>
        !string.IsNullOrWhiteSpace(item) && item.IndexOfAny(new[] { '@', '<', '>', '"', '(', ')', '/' }) < 0;

    // Drops what may legally surround an address: a "mailto:" copied from a link, an obsolete source route, comments, and
    // spaces around "@" and ".". Native addresses without "@" are returned unchanged.
    private static string NormalizeAddress(string value) {
        string address = value.Trim();
        if (address.IndexOf('@') < 0 || address.IndexOf('"') >= 0) return address;
        if (address.IndexOf('(') >= 0) address = RemoveComments(address, out _).Trim();
        if (address.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase)) address = address.Substring(7).Trim();
        int route = address.Length > 0 && address[0] == '@' ? address.IndexOf(':') : -1;
        if (route > 0) address = address.Substring(route + 1).Trim();
        if (address.IndexOfAny(new[] { ' ', '\t' }) < 0) return address;
        var result = new StringBuilder(address.Length);
        for (int index = 0; index < address.Length; index++) {
            if (address[index] == ' ' || address[index] == '\t') {
                int next = index;
                while (address[next] == ' ' || address[next] == '\t') next++;
                // The whole run is taken at once, so a long one is not scanned again for each of its characters.
                if (!IsAtomSeparator(address[next]) && !IsAtomSeparator(address[index - 1])) {
                    result.Append(address, index, next - index);
                }
                index = next - 1;
                continue;
            }
            result.Append(address[index]);
        }
        return result.ToString();

        static bool IsAtomSeparator(char character) => character == '@' || character == '.';
    }

    private static bool IsStrictAddress(string value) {
        int at = value.LastIndexOf('@');
        if (at <= 0 || at == value.Length - 1) return false;
        for (int index = 0; index < value.Length; index++) {
            char character = value[index];
            if (index == at) continue;
            if (char.IsWhiteSpace(character) || char.IsControl(character) || "<>()[],;:\\\"@".IndexOf(character) >= 0) return false;
            if (index > at && !char.IsLetterOrDigit(character) && character != '-' && character != '.' && character != '_') return false;
        }
        return true;
    }

    private static string RemoveComments(string value, out string? firstComment) {
        firstComment = null;
        if (value.IndexOf('(') < 0) return value;
        var result = new StringBuilder(value.Length);
        var skipper = new TokenSkipper(value);
        for (int index = 0; index < value.Length;) {
            int next = skipper.Skip(index);
            if (value[index] == '(' && next > index) {
                firstComment ??= value.Substring(index + 1, next - index - 2);
                result.Append(' ');
                index = next;
            } else {
                next = Math.Max(next, index + 1);
                result.Append(value, index, next - index);
                index = next;
            }
        }
        return result.ToString();
    }

    internal static bool HasStructuredList(string value, bool multipleMailboxesAreStructured) {
        bool foundGroup = false;
        if (value.IndexOf(':') >= 0) {
            foreach (string mailbox in Split(value, allowSemicolonSeparator: false, ObserveGroup)) {
                if (foundGroup) return true;
            }
        }
        // Mailboxes can also be separated by semicolons or by nothing at all.
        return foundGroup || multipleMailboxesAreStructured &&
            SplitMailboxes(value).Count(mailbox => !string.IsNullOrWhiteSpace(mailbox)) > 1;

        void ObserveGroup(AddressListBoundary boundary) {
            if (boundary == AddressListBoundary.GroupStart) foundGroup = true;
        }
    }

    /// <summary>Recognizes a recipient list consisting only of complete groups with no mailboxes.</summary>
    internal static bool IsEmptyGroupList(string value) {
        int groupCount = 0;
        bool expectGroup = true;
        bool valid = true;
        foreach (string mailbox in Split(value, allowSemicolonSeparator: false, ObserveBoundary)) {
            if (!string.IsNullOrWhiteSpace(mailbox) && !IsCommentOnly(mailbox)) return false;
        }
        return valid && groupCount > 0 && !expectGroup;

        void ObserveBoundary(AddressListBoundary boundary) {
            switch (boundary) {
                case AddressListBoundary.GroupStart:
                    valid &= expectGroup;
                    break;
                case AddressListBoundary.GroupEnd:
                    groupCount++;
                    expectGroup = false;
                    break;
                case AddressListBoundary.Separator:
                    valid &= !expectGroup;
                    expectGroup = true;
                    break;
            }
        }
    }

    private static IEnumerable<string> Split(string input, bool allowSemicolonSeparator,
        Action<AddressListBoundary>? onBoundary = null) {
        StringBuilder current = new StringBuilder();
        var skipper = new TokenSkipper(input);
        bool inGroup = false;
        // Length of the current item up to its closing bracket, or zero before one was read.
        int angleEnd = 0;
        // An item that was not a group label at one colon is not one at a later colon either.
        bool isMailbox = false;
        for (int index = 0; index < input.Length; index++) {
            char character = input[index];
            int next = skipper.Skip(index);
            if (next == index && character == '<') {
                if (angleEnd > 0) {
                    // A second bracketed address in one item means that the comma between them is missing.
                    yield return current.ToString(0, angleEnd);
                    current.Remove(0, angleEnd);
                    angleEnd = 0;
                    isMailbox = false;
                }
                next = SkipAngleAddress(input, index);
                if (next > index) {
                    current.Append(input, index, next - index);
                    angleEnd = current.Length;
                } else {
                    // An address that is never closed ends at the next comma. The whole run of brackets is taken at once.
                    while (next < input.Length && input[next] == '<') next++;
                    current.Append(input, index, next - index);
                }
                index = next - 1;
                continue;
            }
            if (next > index) {
                current.Append(input, index, next - index);
                index = next - 1;
                continue;
            }
            if (character == ':' && !inGroup && angleEnd == 0 && !isMailbox) {
                if (IsGroupLabel(current)) {
                    onBoundary?.Invoke(AddressListBoundary.GroupStart);
                    current.Clear();
                    inGroup = true;
                    continue;
                }
                isMailbox = current.Length > 0;
            }
            bool groupEnd = character == ';' && inGroup;
            if (!groupEnd && character != ',' && !(allowSemicolonSeparator && character == ';')) {
                current.Append(character);
                continue;
            }
            if (current.Length > 0) yield return current.ToString();
            if (groupEnd) onBoundary?.Invoke(AddressListBoundary.GroupEnd);
            else if (inGroup) onBoundary?.Invoke(AddressListBoundary.GroupMember);
            else onBoundary?.Invoke(character == ';' ? AddressListBoundary.Semicolon : AddressListBoundary.Separator);
            current.Clear();
            angleEnd = 0;
            isMailbox = false;
            if (groupEnd) inGroup = false;
        }
        if (current.Length > 0) yield return current.ToString();
    }

    // Returns the position after the closing bracket, or the start when the address is never closed.
    private static int SkipAngleAddress(string value, int start) {
        int position = start;
        while (position < value.Length && value[position] == '<') position++;
        int end = value.IndexOfAny(new[] { '<', '>' }, SkipQuotedLocalPart(value, position));
        if (end < 0 || value[end] == '<') return start;
        while (end < value.Length && value[end] == '>') end++;
        return end;
    }

    // Brackets and commas inside the quotes of <"a, b"@example.com> belong to the address.
    private static int SkipQuotedLocalPart(string value, int start) {
        if (start >= value.Length || value[start] != '"') return start;
        for (int index = start + 1; index < value.Length; index++) {
            if (value[index] == '\\') index++;
            else if (value[index] == '"') return index + 1 < value.Length && value[index + 1] == '@' ? index + 1 : start;
        }
        return start;
    }

    private static bool IsGroupLabel(StringBuilder value) {
        string candidate = value.ToString().Trim();
        if (candidate.Length == 0) return false;
        return candidate.IndexOf('@') < 0 || candidate[0] == '"' && new TokenSkipper(candidate).Skip(0) == candidate.Length;
    }

    private static int FindAngleAddressStart(string value) {
        var skipper = new TokenSkipper(value);
        for (int index = 0; index < value.Length;) {
            int next = skipper.Skip(index);
            if (next == index && value[index] == '<') return index;
            index = Math.Max(next, index + 1);
        }
        return -1;
    }

    /// <summary>
    /// Steps over quoted strings, comments and encoded words, whose content is not list syntax. An opening character
    /// that is never closed is ordinary text, so it cannot hide the addresses after it.
    /// </summary>
    private struct TokenSkipper {
        private readonly string _value;
        private bool _noQuoteEnd;
        private bool _noCommentEnd;
        private bool _noWordEnd;

        internal TokenSkipper(string value) {
            _value = value;
            _noQuoteEnd = _noCommentEnd = _noWordEnd = false;
        }

        /// <summary>Returns the position after the token that starts here, or the same position when none does.</summary>
        internal int Skip(int start) {
            char character = _value[start];
            if (character == '"' && !_noQuoteEnd) {
                for (int index = start + 1; index < _value.Length; index++) {
                    if (_value[index] == '\\') index++;
                    else if (_value[index] == '"') return index + 1;
                }
                _noQuoteEnd = true;
            } else if (character == '(' && !_noCommentEnd) {
                int depth = 1;
                for (int index = start + 1; index < _value.Length; index++) {
                    if (_value[index] == '\\') index++;
                    else if (_value[index] == '(') depth++;
                    else if (_value[index] == ')' && --depth == 0) return index + 1;
                }
                _noCommentEnd = true;
            } else if (character == '=' && !_noWordEnd && start + 1 < _value.Length && _value[start + 1] == '?') {
                int end = _value.IndexOf("?=", start + 2, StringComparison.Ordinal);
                if (end >= 0) return end + 2;
                _noWordEnd = true;
            }
            return start;
        }
    }

    private static bool HasOnlyCommentsAfter(string value, int offset) {
        int commentDepth = 0;
        bool escaped = false;
        for (int index = offset; index < value.Length; index++) {
            char character = value[index];
            if (escaped) {
                escaped = false;
                continue;
            }
            if (character == '\\' && commentDepth > 0) {
                escaped = true;
                continue;
            }
            if (character == '(') {
                commentDepth++;
            } else if (character == ')' && commentDepth > 0) {
                commentDepth--;
            } else if (commentDepth == 0 && !char.IsWhiteSpace(character) && character != '"') {
                return false;
            }
        }
        return commentDepth == 0;
    }

    private static bool IsCommentOnly(string value) {
        int depth = 0;
        bool escaped = false;
        bool sawComment = false;
        for (int index = 0; index < value.Length; index++) {
            char character = value[index];
            if (escaped) {
                escaped = false;
                continue;
            }
            if (character == '\\' && depth > 0) {
                escaped = true;
                continue;
            }
            if (character == '(') {
                depth++;
                sawComment = true;
            } else if (character == ')' && depth > 0) {
                depth--;
            } else if (depth == 0 && !char.IsWhiteSpace(character)) {
                return false;
            }
        }
        return sawComment && depth == 0;
    }

    private static bool TryParseAddressWithTrailingComment(string value, Func<string, string> decodeDisplayName,
        out EmailAddress? address) {
        address = null;
        int open = value.IndexOf('(');
        if (open <= 0) return false;
        int close = value.LastIndexOf(')');
        if (close <= open || value.Substring(close + 1).Trim().Length != 0) return false;
        string addressText = value.Substring(0, open).Trim();
        if (addressText.Length == 0 || addressText.IndexOfAny(new[] { ' ', '\t', '<', '>' }) >= 0) return false;
        string displayName = decodeDisplayName(value.Substring(open + 1, close - open - 1));
        address = new EmailAddress(addressText, displayName.Length == 0 ? null : displayName, value);
        return true;
    }

    private static bool IsPlausibleBareAddress(string value) {
        bool quoted = false;
        bool escaped = false;
        bool hasAt = value.IndexOf('@') >= 0;
        for (int index = 0; index < value.Length; index++) {
            char character = value[index];
            if (escaped) {
                escaped = false;
                continue;
            }
            if (character == '\\' && quoted) {
                escaped = true;
                continue;
            }
            if (character == '"') {
                quoted = !quoted;
                continue;
            }
            // RFC 6532 allows any character beyond ASCII in an address, a no-break space included. It is only a sign of a
            // name when there is no address at all.
            bool space = char.IsWhiteSpace(character) && (character < 0x80 || !hasAt);
            if (!quoted && (space || character == ',' || character == ';' ||
                character == '<' || character == '>')) return false;
            if (char.IsControl(character)) return false;
        }
        if (quoted) return false;
        return hasAt || value.IndexOf("=?", StringComparison.Ordinal) < 0;
    }

    private static void AddInvalidAddressDiagnostic(IList<EmailDiagnostic> diagnostics, string location) {
        diagnostics.Add(new EmailDiagnostic(InvalidAddressCode,
            "A malformed address-list entry was retained only in the ordered source header.",
            OfficeDiagnosticSeverity.Warning, location));
    }

    private static string DecodeDisplayName(string value) {
        string display = value.Trim();
        if (display.Length < 2 || display[0] != '"' || display[display.Length - 1] != '"') {
            return display.Trim('"');
        }

        var result = new StringBuilder(display.Length - 2);
        for (int index = 1; index < display.Length - 1; index++) {
            char character = display[index];
            if (character == '\\' && index + 1 < display.Length - 1) {
                result.Append(display[++index]);
            } else {
                result.Append(character);
            }
        }
        return result.ToString();
    }
}
