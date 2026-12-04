using System.Net.Mail;

namespace OfficeIMO.Email;

/// <summary>Shared portable SMTP mailbox validation for email projection and serialization.</summary>
internal static class EmailSmtpAddress {
    internal static string? Normalize(EmailAddress? address) {
        if (!string.IsNullOrWhiteSpace(address?.AddressType) &&
            !string.Equals(address!.AddressType, "SMTP", StringComparison.OrdinalIgnoreCase)) return null;
        return NormalizeValue(address?.Address);
    }

    internal static bool IsUnresolvedNativeEnvelopeAddress(EmailDocument document, EmailAddress? address,
        bool requirePortableAddress = false) {
        if (address == null) return false;
        bool isNativeSource = document.Format is EmailFileFormat.OutlookMsg or EmailFileFormat.OutlookTemplate or EmailFileFormat.Tnef;
        bool hasNativeAddressType = !string.IsNullOrWhiteSpace(address.AddressType) &&
            !string.Equals(address.AddressType, "SMTP", StringComparison.OrdinalIgnoreCase);
        // A native address type can still carry an SMTP addr-spec resolved by the source projection.
        return (requirePortableAddress || isNativeSource || hasNativeAddressType) && NormalizeValue(address.Address) == null;
    }

    internal static EmailAddress? SelectPortableEnvelopeAddress(EmailAddress? projected, IEnumerable<EmailHeader> headers,
        string name) {
        if (NormalizeValue(projected?.Address) != null) return projected;
        string? value = MimeHeaderParser.GetRawValue(headers, name);
        return MimeAddressParser.ParseMany(value).FirstOrDefault(address => NormalizeValue(address.Address) != null);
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
