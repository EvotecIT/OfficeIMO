namespace OfficeIMO.Email.AddressBook;

/// <summary>Selection and error policy for lazy OAB enumeration.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OfflineAddressBookEnumerationOptions {
    private string? _addressListId;

    /// <summary>Optional list identifier. Null enumerates every discovered Full Details file.</summary>
    public string? AddressListId { get => _addressListId; set => _addressListId = string.IsNullOrWhiteSpace(value) ? null : value; }
    /// <summary>Maximum successfully decoded entries returned.</summary>
    public int MaxEntries { get; set; } = int.MaxValue;
    /// <summary>Whether a corrupt or over-limit record is diagnosed and skipped when its boundary is known.</summary>
    public bool ContinueOnEntryError { get; set; } = true;

    internal OfflineAddressBookEnumerationOptions Validated() {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxEntries);
        return this;
    }
}
