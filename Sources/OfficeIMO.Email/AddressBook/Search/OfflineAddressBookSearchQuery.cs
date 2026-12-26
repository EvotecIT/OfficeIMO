namespace OfficeIMO.Email.AddressBook;

/// <summary>What <see cref="OfflineAddressBook.Search"/> looks for and how much it reads.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OfflineAddressBookSearchQuery {
    private int _maxEntriesScanned = 100_000;
    private int _maxResults = 100;
    private int _maxSearchableCharactersPerEntry = 1_000_000;
    private int _snippetCharacters = 240;
    private List<string> _terms = new List<string>();

    /// <summary>One to 32 words or phrases to find, ignoring case.</summary>
    public IList<string> Terms => _terms;

    /// <summary>Fields in which <see cref="Terms"/> are looked up.</summary>
    public OfflineAddressBookSearchFields Fields { get; set; } = OfflineAddressBookSearchFields.All;

    /// <summary>Whether every term or any term must occur.</summary>
    public EmailSearchMatchMode MatchMode { get; set; } = EmailSearchMatchMode.AllTerms;

    /// <summary>Address list to search. Null searches every list.</summary>
    public string? AddressListId { get; set; }

    /// <summary>Kind of entry, or null for every kind.</summary>
    public OfflineAddressBookObjectType? ObjectType { get; set; }

    /// <summary>Maximum entries read by one call. 100,000 by default.</summary>
    public int MaxEntriesScanned {
        get => _maxEntriesScanned;
        set { ArgumentOutOfRangeException.ThrowIfNegativeOrZero(value); _maxEntriesScanned = value; }
    }

    /// <summary>Maximum matches returned by one call. 100 by default.</summary>
    public int MaxResults {
        get => _maxResults;
        set { ArgumentOutOfRangeException.ThrowIfNegativeOrZero(value); _maxResults = value; }
    }

    /// <summary>Maximum characters of one entry in which <see cref="Terms"/> are looked up. 1,000,000 by default; the rest is not searched.</summary>
    public int MaxSearchableCharactersPerEntry {
        get => _maxSearchableCharactersPerEntry;
        set { ArgumentOutOfRangeException.ThrowIfNegativeOrZero(value); _maxSearchableCharactersPerEntry = value; }
    }

    /// <summary>Maximum length of <see cref="OfflineAddressBookSearchResult.Snippet"/>, at least 32.</summary>
    public int SnippetCharacters {
        get => _snippetCharacters;
        set { ArgumentOutOfRangeException.ThrowIfLessThan(value, 32); _snippetCharacters = value; }
    }

    /// <summary>Whether an entry that cannot be read is reported and skipped. When false the search throws.</summary>
    public bool ContinueOnError { get; set; } = true;

    /// <summary>Position from <see cref="OfflineAddressBookSearchReport.NextCheckpoint"/> of an earlier call with the same query.</summary>
    public OfflineAddressBookSearchCheckpoint? ContinueFrom { get; set; }

    internal IReadOnlyList<string> TermList => _terms;
    internal string Signature { get; private set; } = string.Empty;

    /// <summary>Creates an independent copy.</summary>
    public OfflineAddressBookSearchQuery Clone() {
        var copy = (OfflineAddressBookSearchQuery)MemberwiseClone();
        copy._terms = new List<string>(_terms);
        return copy;
    }

    /// <summary>Returns a checked copy, so that changing the query cannot affect a search that has started.</summary>
    internal OfflineAddressBookSearchQuery Validated() {
        if (Fields == OfflineAddressBookSearchFields.None || (Fields & ~OfflineAddressBookSearchFields.All) != 0) {
            throw new ArgumentException("An address-book search needs at least one known field.", nameof(Fields));
        }
        if (!Enum.IsDefined(typeof(EmailSearchMatchMode), MatchMode)) {
            throw new ArgumentException("The match mode is unknown.", nameof(MatchMode));
        }
        if (ObjectType.HasValue && !Enum.IsDefined(typeof(OfflineAddressBookObjectType), ObjectType.Value)) {
            throw new ArgumentException("The object type is unknown.", nameof(ObjectType));
        }
        OfflineAddressBookSearchQuery copy = Clone();
        copy._terms = _terms
            .Where(term => !string.IsNullOrWhiteSpace(term))
            .Select(term => term.Trim())
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToList();
        if (copy._terms.Count == 0 || copy._terms.Count > 32) {
            throw new ArgumentException("Address-book search requires between 1 and 32 non-empty terms.", nameof(Terms));
        }
        if (copy._terms.Any(term => term.Length > 1024)) {
            throw new ArgumentException("An address-book search term cannot exceed 1,024 characters.", nameof(Terms));
        }
        if (string.IsNullOrWhiteSpace(AddressListId)) copy.AddressListId = null;
        copy.Signature = copy.CreateSignature();
        return copy;
    }

    private string CreateSignature() {
        var value = new StringBuilder("OfficeIMO.OAB.SearchQuery.v3");
        Append(value, _terms.Count.ToString(CultureInfo.InvariantCulture));
        foreach (string term in _terms) Append(value, term);
        Append(value, ((int)Fields).ToString(CultureInfo.InvariantCulture));
        Append(value, ((int)MatchMode).ToString(CultureInfo.InvariantCulture));
        Append(value, AddressListId ?? string.Empty);
        Append(value, ObjectType?.ToString() ?? string.Empty);
        Append(value, MaxSearchableCharactersPerEntry.ToString(CultureInfo.InvariantCulture));
        Append(value, SnippetCharacters.ToString(CultureInfo.InvariantCulture));
        Append(value, ContinueOnError.ToString());
        return EmailHashing.ComputeSha256HexLower(value.ToString());
    }

    private static void Append(StringBuilder builder, string value) => builder
        .Append('|').Append(value.Length.ToString(CultureInfo.InvariantCulture)).Append(':').Append(value);
}
