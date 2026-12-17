namespace OfficeIMO.Email.AddressBook;

/// <summary>Bounds and matching policy used while building an offline directory identity index.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OfflineAddressBookIdentityIndexOptions {
    private string? _addressListId;

    /// <summary>Optional address-list identifier. Null indexes every discovered Full Details list.</summary>
    public string? AddressListId { get => _addressListId; set => _addressListId = string.IsNullOrWhiteSpace(value) ? null : value; }

    /// <summary>Maximum successfully decoded entries included in the index.</summary>
    public int MaxEntries { get; set; } = 250000;

    /// <summary>Maximum distinct lookup identities retained for one directory entry.</summary>
    public int MaxIdentitiesPerEntry { get; set; } = 128;

    /// <summary>Whether exact directory account names are indexed as non-address aliases.</summary>
    public bool IncludeAccountNames { get; set; } = true;

    /// <summary>
    /// Whether display names are indexed. They remain heuristic and must also be enabled by each query.
    /// </summary>
    public bool IncludeDisplayNames { get; set; }

    /// <summary>Whether safely framed corrupt records are diagnosed and skipped.</summary>
    public bool ContinueOnEntryError { get; set; } = true;

    internal OfflineAddressBookIdentityIndexOptions Validated() {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxEntries);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxIdentitiesPerEntry);
        return this;
    }
}
