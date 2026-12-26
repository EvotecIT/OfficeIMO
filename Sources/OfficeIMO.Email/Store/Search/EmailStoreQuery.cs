namespace OfficeIMO.Email.Store;

/// <summary>What <see cref="EmailStore.Search"/> looks for, in which order and how much it reads. All conditions must match.</summary>
/// <remarks>
/// Without <see cref="Terms"/> only item summaries are read. With terms, the bodies, recipients or attachment names that
/// <see cref="TextFields"/> selects are read for each item that meets the other conditions.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class EmailStoreQuery {
    private int? _maxResults;
    private int? _maxItemsScanned;
    private long _maxDecodedPropertyBytesPerItem = 16L * 1024 * 1024;
    private int _maxSearchableCharactersPerItem = 2_000_000;
    private int _snippetCharacters = 240;
    private EmailStoreScope _scope = new EmailStoreScope();

    /// <summary>Folders and kinds of items to search. Defaults to the normal items of every folder.</summary>
    public EmailStoreScope Scope {
        get => _scope;
        set => _scope = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Outlook item kind, or null for every kind.</summary>
    public OutlookItemKind? ItemKind { get; set; }

    /// <summary>Text the subject must contain, ignoring case.</summary>
    public string? SubjectContains { get; set; }

    /// <summary>Text the name or address of the sender must contain, ignoring case.</summary>
    public string? SenderContains { get; set; }

    /// <summary>Earliest received time, or sent time for an item without one. Inclusive.</summary>
    public DateTimeOffset? Since { get; set; }

    /// <summary>Latest received time, or sent time for an item without one. Exclusive.</summary>
    public DateTimeOffset? Before { get; set; }

    /// <summary>Whether the item must have attachments, or must not have any.</summary>
    public bool? HasAttachments { get; set; }

    /// <summary>Whether the item must be read or unread.</summary>
    public bool? IsRead { get; set; }

    /// <summary>Condition built from <see cref="EmailStoreFields"/>, for anything the other properties cannot express.</summary>
    public EmailStoreFilter? Filter { get; set; }

    /// <summary>
    /// Up to 32 words or phrases to find in <see cref="TextFields"/>, ignoring case. Empty searches no text.
    /// <c>query.Terms(words)</c> adds a whole list.
    /// </summary>
    public IList<string> Terms { get; } = new List<string>();

    /// <summary>Fields in which <see cref="Terms"/> are looked up.</summary>
    public EmailStoreTextFields TextFields { get; set; } = EmailStoreTextFields.All;

    /// <summary>Whether every term or any term must occur.</summary>
    public EmailSearchMatchMode MatchMode { get; set; } = EmailSearchMatchMode.AllTerms;

    /// <summary>Maximum length of <see cref="EmailStoreSearchResult.Snippet"/>, at least 32.</summary>
    public int SnippetCharacters {
        get => _snippetCharacters;
        set { ArgumentOutOfRangeException.ThrowIfLessThan(value, 32); _snippetCharacters = value; }
    }

    /// <summary>Turns a body into the text that <see cref="Terms"/> are matched against. Null uses a built-in tag and RTF stripper.</summary>
    public IEmailStoreBodyTextProjector? BodyTextProjector { get; set; }

    /// <summary>Order of the results. Empty returns them in store order.</summary>
    /// <remarks>
    /// Ordering needs every match, so the first page reads all selected items up to <see cref="MaxItemsScanned"/>. Equal
    /// items are ordered by folder and item identifier.
    /// </remarks>
    public IList<EmailStoreSort> Sort { get; } = new List<EmailStoreSort>();

    /// <summary>Maximum matches returned by one call. 1,000 unless set, or 100 with <see cref="Terms"/> or <see cref="Sort"/>.</summary>
    public int MaxResults {
        get => _maxResults ?? (Terms.Count > 0 || Sort.Count > 0 ? 100 : 1_000);
        set { ArgumentOutOfRangeException.ThrowIfNegativeOrZero(value); _maxResults = value; }
    }

    /// <summary>Maximum items read by one call. 1,000,000 unless set, or 10,000 with <see cref="Terms"/>.</summary>
    public int MaxItemsScanned {
        get => _maxItemsScanned ?? (Terms.Count > 0 ? 10_000 : 1_000_000);
        set { ArgumentOutOfRangeException.ThrowIfNegativeOrZero(value); _maxItemsScanned = value; }
    }

    /// <summary>Maximum bytes decoded from one item to look up <see cref="Terms"/>. 16 MiB by default.</summary>
    public long MaxDecodedPropertyBytes {
        get => _maxDecodedPropertyBytesPerItem;
        set { ArgumentOutOfRangeException.ThrowIfNegativeOrZero(value); _maxDecodedPropertyBytesPerItem = value; }
    }

    /// <summary>Maximum characters of one item in which <see cref="Terms"/> are looked up. 2,000,000 by default; the rest is not searched.</summary>
    public int MaxSearchableCharactersPerItem {
        get => _maxSearchableCharactersPerItem;
        set { ArgumentOutOfRangeException.ThrowIfNegativeOrZero(value); _maxSearchableCharactersPerItem = value; }
    }

    /// <summary>Position from <see cref="EmailStoreSearchReport.NextCheckpoint"/> or <see cref="EmailStoreSearchResult.ResumeAfter"/> of an earlier call with the same query.</summary>
    public EmailStoreSearchCheckpoint? ContinueFrom { get; set; }

    /// <summary>
    /// Whether the report carries a <see cref="EmailStoreSearchReport.NextCheckpoint"/>. Off by default, because a checkpoint
    /// identifies the source by reading and hashing all of it, which takes far longer than most searches of a large store.
    /// </summary>
    /// <remarks>
    /// <para>A page that ends at a limit while this is off has the information
    /// <c>EMAIL_STORE_SEARCH_NOT_RESUMABLE</c> in <see cref="EmailStoreSearchReport.Diagnostics"/>. A query with
    /// <see cref="ContinueFrom"/> is always resumable.</para>
    /// <para>A resumable search with <see cref="Terms"/>, <see cref="Sort"/> or <see cref="ContinueFrom"/> also compares the
    /// source before and after, and throws if it changed.</para>
    /// </remarks>
    public bool Resumable { get; set; }

    /// <summary>
    /// Whether <see cref="EmailStore.Search"/> reports an item it cannot read and goes on. When false it throws, as
    /// <see cref="EmailStore.EnumerateMatches"/> always does because it has no report.
    /// </summary>
    public bool ContinueOnError { get; set; } = true;

    /// <summary>Checks the query as a search does before it reads anything, without needing a store.</summary>
    /// <exception cref="ArgumentException">The conditions contradict each other or a value is not usable. The message names it.</exception>
    public void Validate() => _ = new EmailStoreSearchPlan(this);

    /// <summary>Creates an independent copy.</summary>
    public EmailStoreQuery Clone() {
        var copy = new EmailStoreQuery {
            Scope = Scope.Clone(), ItemKind = ItemKind, SubjectContains = SubjectContains, SenderContains = SenderContains,
            Since = Since, Before = Before, HasAttachments = HasAttachments, IsRead = IsRead, Filter = Filter,
            TextFields = TextFields, MatchMode = MatchMode, SnippetCharacters = SnippetCharacters,
            BodyTextProjector = BodyTextProjector, MaxDecodedPropertyBytes = MaxDecodedPropertyBytes,
            MaxSearchableCharactersPerItem = MaxSearchableCharactersPerItem, ContinueFrom = ContinueFrom,
            Resumable = Resumable, ContinueOnError = ContinueOnError
        };
        copy._maxResults = _maxResults;
        copy._maxItemsScanned = _maxItemsScanned;
        foreach (string term in Terms) copy.Terms.Add(term);
        foreach (EmailStoreSort sort in Sort) copy.Sort.Add(sort);
        return copy;
    }
}
