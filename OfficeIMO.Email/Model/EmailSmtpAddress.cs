using System.Net.Mail;

namespace OfficeIMO.Email;

/// <summary>Shared portable SMTP mailbox validation for email projection and serialization.</summary>
internal static class EmailSmtpAddress {
    internal static string? Normalize(EmailAddress? address) {
        if (!string.IsNullOrWhiteSpace(address?.AddressType) &&
            !string.Equals(address!.AddressType, "SMTP", StringComparison.OrdinalIgnoreCase)) return null;
        return NormalizeValue(address?.Address);
    }

    /// <summary>Validates an addr-spec already resolved by a native format's address projection.</summary>
    internal static string? NormalizeValue(string? value) {
        if (string.IsNullOrWhiteSpace(value) || value!.Any(char.IsControl)) return null;
        try {
            var parsed = new MailAddress(value!);
            return parsed.Address.Contains("@") && string.Equals(parsed.Address, value!.Trim(), StringComparison.OrdinalIgnoreCase) ? parsed.Address : null;
        } catch (FormatException) { return null; }
    }
}
