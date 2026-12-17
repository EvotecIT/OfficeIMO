namespace OfficeIMO.Email.AddressBook;

/// <summary>Bounds and selection for an explicit integrity pass.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OfflineAddressBookValidationOptions {
    private string? _addressListId;

    /// <summary>Validation depth.</summary>
    public OfflineAddressBookValidationMode Mode { get; set; } = OfflineAddressBookValidationMode.FullDecode;
    /// <summary>Whether to recalculate and compare the OAB header CRC.</summary>
    public bool ValidateChecksum { get; set; } = true;
    /// <summary>Optional address-list identifier.</summary>
    public string? AddressListId { get => _addressListId; set => _addressListId = string.IsNullOrWhiteSpace(value) ? null : value; }
    /// <summary>Maximum records walked in each selected address list.</summary>
    public int MaxEntriesPerAddressList { get; set; } = int.MaxValue;
    /// <summary>Maximum bytes hashed in one Full Details component.</summary>
    public long MaxChecksumBytesPerFile { get; set; } = 64L * 1024 * 1024 * 1024;
    /// <summary>Record interval between progress notifications.</summary>
    public int ProgressEntryInterval { get; set; } = 10_000;
    /// <summary>Byte interval between checksum progress notifications.</summary>
    public long ProgressByteInterval { get; set; } = 64L * 1024 * 1024;
    /// <summary>Whether a value-level decode error is diagnosed and skipped when framing remains trustworthy.</summary>
    public bool ContinueOnEntryError { get; set; } = true;

    internal OfflineAddressBookValidationOptions Validated() {
        if (!Enum.IsDefined(typeof(OfflineAddressBookValidationMode), Mode)) {
            throw new ArgumentOutOfRangeException(nameof(Mode));
        }
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxEntriesPerAddressList);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxChecksumBytesPerFile);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(ProgressEntryInterval);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(ProgressByteInterval);
        return this;
    }
}
