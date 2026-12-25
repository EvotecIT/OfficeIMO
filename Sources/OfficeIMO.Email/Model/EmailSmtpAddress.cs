using OfficeIMO.Entities;

namespace OfficeIMO.Email;

/// <summary>Shared portable SMTP mailbox validation for email projection and serialization.</summary>
internal static class EmailSmtpAddress {
    private const int MaxLength = 254;
    private const int MaxLocalLength = 64;

    internal static string? Normalize(EmailAddress? address) {
        return HasSmtpType(address) ? NormalizeValue(address?.Address) : null;
    }

    private static bool HasSmtpType(EmailAddress? address) => !HasNativeType(address) || IsResolved(address);

    internal static bool HasNativeType(EmailAddress? address) => !string.IsNullOrWhiteSpace(address?.AddressType) &&
        !string.Equals(address!.AddressType, "SMTP", StringComparison.OrdinalIgnoreCase);

    /// <summary>Tells whether the SMTP address of somebody Outlook names in another way is known, because the item has both.</summary>
    internal static bool IsResolved(EmailAddress? address) => HasNativeType(address) && !string.IsNullOrWhiteSpace(address!.RawValue) &&
        !string.Equals(address.RawValue, address.Address, StringComparison.OrdinalIgnoreCase) && NormalizeValue(address.Address) != null;

    internal static string? ComparisonKey(EmailAddress address) {
        if (!HasSmtpType(address)) return null;
        string? value = NormalizeValue(address.Address);
        if (value == null) return null;
        int excess = GetExcessLength(value);
        string? key = InternetSchemes.Email.Decode(value.Substring(excess))?.Properties["key"];
        return key == null ? null : value.Substring(0, excess) + key;
    }

    internal static bool IsUnresolvedNativeEnvelopeAddress(EmailDocument document, EmailAddress? address,
        bool requirePortableAddress = false) {
        if (address == null) return false;
        bool isNativeSource = document.Format is EmailFileFormat.OutlookMsg or EmailFileFormat.OutlookTemplate or EmailFileFormat.Tnef;
        // A native address type can still carry an SMTP addr-spec resolved by the source projection.
        return (requirePortableAddress || isNativeSource || HasNativeType(address)) && NormalizeValue(address.Address) == null;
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
        string address = value!.Trim();
        return address.Length <= MaxLength && InternetSchemes.Email.IsValid(address.Substring(GetExcessLength(address))) ? address : null;
    }

    /// <summary>
    /// Meeting rooms and other services have names of more than 64 characters. RFC 5321 section 4.5.3.1 asks programs not to
    /// refuse them. Returns how many characters to skip until the rest has the usual length.
    /// </summary>
    private static int GetExcessLength(string address) {
        int length = address.IndexOf('@'), excess = length - MaxLocalLength;
        if (excess <= 0) return 0;
        // Only the length is unusual. The rest alone would not show that the whole name has another mistake.
        for (int index = 0; index < length; index++) {
            char character = address[index];
            if (character > 127 || !EmailScheme.IsAtom(character) &&
                (character != '.' || index == 0 || index == length - 1 || address[index + 1] == '.')) return 0;
        }
        // A name cannot start with a period, but this is not its start.
        return address[excess] == '.' ? excess + 1 : excess;
    }
}
