namespace OfficeIMO.Email;

/// <summary>Represents an email or Outlook address.</summary>
public sealed class EmailAddress {
    /// <summary>Creates an address.</summary>
    public EmailAddress(string? address, string? displayName = null, string? rawValue = null) {
        Address = address;
        DisplayName = displayName;
        RawValue = rawValue;
    }

    /// <summary>SMTP or source-specific address value.</summary>
    public string? Address { get; set; }

    /// <summary>Human-readable display name.</summary>
    public string? DisplayName { get; set; }

    /// <summary>Original source spelling when available.</summary>
    public string? RawValue { get; set; }

    /// <summary>Source address type such as SMTP, EX, X400, or FAX.</summary>
    public string? AddressType { get; set; }

    /// <summary>
    /// Reads one address in the form used by mail headers, such as <c>Ada Lovelace &lt;ada@example.com&gt;</c>, <c>"Lovelace, Ada" &lt;ada@example.com&gt;</c>
    /// or <c>ada@example.com</c>. Encoded words in the name are decoded.
    /// </summary>
    /// <param name="value">One address.</param>
    /// <returns>The address and its display name.</returns>
    /// <exception cref="FormatException">The text holds no valid address, or more than one.</exception>
    public static EmailAddress Parse(string value) {
        ArgumentNullException.ThrowIfNull(value);
        return TryParse(value, out EmailAddress? address) ? address! : throw new FormatException("The text is not one email address.");
    }

    /// <summary>Reads one address like <see cref="Parse"/>, without throwing when the text holds no valid address or more than one.</summary>
    /// <param name="value">One address, or null.</param>
    /// <param name="address">The address, or null when there is none.</param>
    /// <returns>True when the text holds exactly one valid address.</returns>
    public static bool TryParse(string? value, out EmailAddress? address) {
        EmailAddress[] addresses = MimeAddressParser.ParseMany(value, new List<EmailDiagnostic>(), "address").Take(2).ToArray();
        address = addresses.Length == 1 && EmailSmtpAddress.NormalizeValue(addresses[0].Address) != null ? addresses[0] : null;
        return address != null;
    }

    /// <summary>Checks an SMTP mailbox and returns its ordinal comparison key, preserving local-part case and mapping the domain to IDNA ASCII.</summary>
    /// <remarks>Non-SMTP address types require resolution first. A valid key does not establish deliverability.</remarks>
    public bool TryGetSmtpComparisonKey(out string? key) {
        key = EmailSmtpAddress.ComparisonKey(this);
        return key != null;
    }

    internal EmailAddress Clone() => (EmailAddress)MemberwiseClone();

    /// <inheritdoc />
    public override string ToString() {
        if (!string.IsNullOrWhiteSpace(DisplayName) && !string.IsNullOrWhiteSpace(Address)) {
            return string.Concat(DisplayName, " <", Address, ">");
        }
        return DisplayName ?? Address ?? RawValue ?? string.Empty;
    }
}

/// <summary>Associates an address with its recipient role.</summary>
public sealed class EmailRecipient {
    private readonly List<MapiProperty> _mapiProperties = new List<MapiProperty>();
    private MapiPropertyBag? _mapi;
    /// <summary>Creates a recipient.</summary>
    public EmailRecipient(EmailRecipientKind kind, EmailAddress address) {
        Kind = kind;
        Address = address ?? throw new ArgumentNullException(nameof(address));
    }

    /// <summary>Recipient role.</summary>
    public EmailRecipientKind Kind { get; set; }

    /// <summary>Recipient address.</summary>
    public EmailAddress Address { get; set; }

    /// <summary>MAPI row identifier when the source supplies one.</summary>
    public int? MapiRowId { get; set; }

    /// <summary>MAPI object type, normally 6 for a messaging user.</summary>
    public int? MapiObjectType { get; set; }

    /// <summary>MAPI display type.</summary>
    public int? MapiDisplayType { get; set; }

    /// <summary>Extended MAPI display type used to distinguish rooms.</summary>
    public int? MapiDisplayTypeEx { get; set; }

    /// <summary>Recipient-level MAPI properties.</summary>
    public IList<MapiProperty> MapiProperties => _mapiProperties;

    internal List<MapiProperty> MapiPropertyList => _mapiProperties;

    /// <summary>Copies the recipient with its own address. The MAPI property values are shared.</summary>
    internal EmailRecipient Clone() {
        var copy = new EmailRecipient(Kind, Address.Clone()) {
            MapiRowId = MapiRowId, MapiObjectType = MapiObjectType, MapiDisplayType = MapiDisplayType, MapiDisplayTypeEx = MapiDisplayTypeEx
        };
        copy._mapiProperties.AddRange(_mapiProperties);
        return copy;
    }

    /// <summary>Typed MAPI access backed by the exact <see cref="MapiProperties"/> collection.</summary>
    public MapiPropertyBag Mapi => _mapi ?? (_mapi = new MapiPropertyBag(_mapiProperties));
}
