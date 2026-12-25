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
        value = value.Trim();
        while (value.Length > 1 && value[0] is '\'' or '"' && value[value.Length - 1] == value[0]) {
            char quote = value[0];
            string name = value.Trim(quote);
            for (int index = name.IndexOf(quote); index >= 0; index = name.IndexOf(quote, index + 1)) {
                // An apostrophe within a word is part of the name. Otherwise the first and the last quote do not belong together.
                if (!char.IsLetterOrDigit(name[index - 1]) || !char.IsLetterOrDigit(name[index + 1])) return value;
            }
            value = value.Substring(1, value.Length - 2).Trim();
        }
        return value;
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
