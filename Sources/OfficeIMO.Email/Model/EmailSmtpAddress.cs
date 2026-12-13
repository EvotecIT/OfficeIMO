using OfficeIMO.Entities;

namespace OfficeIMO.Email;

/// <summary>Shared portable SMTP mailbox validation for email projection and serialization.</summary>
internal static class EmailSmtpAddress {
    internal static string? Normalize(EmailAddress? address) {
        return HasSmtpType(address) ? NormalizeValue(address?.Address) : null;
    }

    private static bool HasSmtpType(EmailAddress? address) => string.IsNullOrWhiteSpace(address?.AddressType) ||
        string.Equals(address!.AddressType, "SMTP", StringComparison.OrdinalIgnoreCase);

    internal static string? ComparisonKey(EmailAddress address) {
        if (!HasSmtpType(address)) return null;
        string? value = NormalizeValue(address.Address);
        return value == null ? null : InternetSchemes.Email.Decode(value)?.Properties["key"];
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
        // A comparison key is not a replacement for the source spelling in a message.
        return InternetSchemes.Email.IsValid(value) ? value!.Trim() : null;
    }
}
