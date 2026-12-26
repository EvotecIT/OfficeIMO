namespace OfficeIMO.Email;

/// <summary>Projects MAPI address properties without losing Exchange or source-specific values.</summary>
internal static class MsgAddressProjection {
    internal static EmailAddress? ReadAddress(
        IEnumerable<MapiProperty> properties,
        MapiPropertyKey<string> displayNameKey,
        MapiPropertyKey<string> smtpAddressKey,
        MapiPropertyKey<string> emailAddressKey,
        MapiPropertyKey<string> addressTypeKey,
        MapiPropertyKey<string>? originalAddressKey = null) {
        string? displayName = Clean(properties.GetMapiValueOrDefault(displayNameKey));
        string? addressType = Clean(properties.GetMapiValueOrDefault(addressTypeKey));
        string? smtp = CleanAddress(properties.GetMapiValueOrDefault(smtpAddressKey));
        string? native = CleanAddress(properties.GetMapiValueOrDefault(emailAddressKey));
        string? original = originalAddressKey != null
            ? CleanAddress(properties.GetMapiValueOrDefault(originalAddressKey))
            : null;

        string? address = string.Equals(addressType, "EX", StringComparison.OrdinalIgnoreCase)
            ? FirstNonEmpty(smtp, native)
            : FirstNonEmpty(native, smtp);
        if ((string.IsNullOrEmpty(address) || (address?.IndexOf('@') ?? -1) < 0) &&
            !string.IsNullOrEmpty(original) && (original?.IndexOf('@') ?? -1) >= 0) {
            address = original;
        }

        if (!LooksLikeInternetAddress(address) && LooksLikeInternetAddress(displayName)) {
            string? swap = address;
            address = displayName;
            displayName = swap;
        }
        if (string.Equals(address, displayName, StringComparison.OrdinalIgnoreCase)) displayName = null;
        if (address == null && displayName == null && native == null) return null;

        return new EmailAddress(address, displayName, native ?? original) {
            AddressType = addressType
        };
    }

    internal static EmailRecipientKind ReadRecipientKind(IEnumerable<MapiProperty> properties,
        bool allowDisplayTypeToOverrideRecipientType = true) {
        int recipientType = properties.GetNullableMapiValue(MapiKnownProperties.PidTag.RecipientType) ?? 0;
        int displayTypeEx = properties.GetNullableMapiValue(MapiKnownProperties.PidTag.DisplayTypeEx) ?? -1;
        if ((recipientType == 4 || allowDisplayTypeToOverrideRecipientType) && (displayTypeEx & 0xFF) == 7)
            return EmailRecipientKind.Room;

        return recipientType switch {
            1 => EmailRecipientKind.To,
            2 => EmailRecipientKind.Cc,
            3 => EmailRecipientKind.Bcc,
            4 => EmailRecipientKind.Resource,
            _ => EmailRecipientKind.Unknown
        };
    }

    private static string? Clean(string? value) {
        if (string.IsNullOrWhiteSpace(value)) return null;
        return Unquote(value!);
    }

    /// <summary>Outlook shows a name that is only known from a message in quotes, which are not part of it.</summary>
    internal static string Unquote(string value) {
        int start = 0, end = value.Length;
        char known = '\0';
        SkipWhitespace();
        while (end - start > 1 && value[start] is '\'' or '"' && value[end - 1] == value[start]) {
            // The text between the quotes of one kind stays the same when a pair of them is taken away.
            if (value[start] != known && !AreAround(value[start])) break;
            known = value[start++];
            end--;
            SkipWhitespace();
        }
        return value.Substring(start, end - start);

        void SkipWhitespace() {
            while (start < end && char.IsWhiteSpace(value[start])) start++;
            while (end > start && char.IsWhiteSpace(value[end - 1])) end--;
        }

        bool AreAround(char quote) {
            int first = start, last = end - 1;
            while (first < last && value[first] == quote) first++;
            while (last > first && value[last] == quote) last--;
            for (int index = first + 1; index < last; index++) {
                // An apostrophe within a word is part of the name. Otherwise the first and the last quote do not belong together.
                if (value[index] == quote && (!char.IsLetterOrDigit(value[index - 1]) || !char.IsLetterOrDigit(value[index + 1]))) return false;
            }
            return true;
        }
    }

    /// <summary>An address does not have the quotes, also when only one of them is left. A name can begin with an apostrophe.</summary>
    private static string? CleanAddress(string? value) {
        string? address = Clean(value);
        if (address == null || EmailSmtpAddress.NormalizeValue(address) != null) return address;
        string trimmed = address.Trim('\'', '"');
        return trimmed.Length != address.Length && EmailSmtpAddress.NormalizeValue(trimmed) != null ? trimmed : address;
    }

    private static string? FirstNonEmpty(string? first, string? second) =>
        !string.IsNullOrEmpty(first) ? first : second;

    private static bool LooksLikeInternetAddress(string? value) =>
        !string.IsNullOrEmpty(value) && value!.IndexOf('@') > 0;
}
