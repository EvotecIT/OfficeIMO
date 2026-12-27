namespace OfficeIMO.Email;

/// <summary>Creates deterministic MAPI identifiers and one-off address-book entries.</summary>
internal static class MsgIdentity {
    internal static byte[] CreateSearchKey(string? addressType, string? address) {
        string value = string.Concat(
            string.IsNullOrWhiteSpace(addressType) ? "SMTP" : addressType!.Trim().ToUpperInvariant(),
            ":",
            address?.Trim().ToUpperInvariant() ?? string.Empty,
            "\0");
        return Encoding.ASCII.GetBytes(value);
    }

    internal static byte[] CreateOneOffEntryId(EmailAddress address) => OutlookEntryIdCodec.EncodeOneOff(address);
}
