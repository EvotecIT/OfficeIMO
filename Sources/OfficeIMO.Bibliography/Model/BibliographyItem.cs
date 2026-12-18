namespace OfficeIMO.Bibliography;

/// <summary>A format-neutral citation-data record.</summary>
[PowerForge.Fluent.Fluent]
public sealed class BibliographyItem {
    internal IDictionary<string, string> BibFieldNames { get; } = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
    internal IDictionary<string, string> EndNoteFieldNames { get; } = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
    internal IDictionary<string, string> TaggedFieldNames { get; } = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
    internal IDictionary<BibliographyContributor, string> TaggedContributorTags { get; } = new Dictionary<BibliographyContributor, string>();
    internal IDictionary<BibliographyDate, string> TaggedDateTags { get; } = new Dictionary<BibliographyDate, string>();
    internal IDictionary<BibliographyIdentifier, string> TaggedIdentifierTags { get; } = new Dictionary<BibliographyIdentifier, string>();
    internal ISet<string> TaggedScalarBindings { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
    internal BibliographyNativeField? NbibTypeBinding { get; set; }
    internal string? RisPageStart { get; set; }
    internal string? RisPageEnd { get; set; }
    internal bool BibMonthWasNumeric { get; set; }
    internal string? CslNumericKey { get; set; }
    internal string? CslNumericKeyRaw { get; set; }

    /// <summary>Stable citation key or source identifier.</summary>
    public string Key { get; set; } = string.Empty;
    /// <summary>Format-neutral item type.</summary>
    public BibliographyItemType Type { get; set; }
    /// <summary>Original native item type, when available.</summary>
    public string? NativeType { get; set; }
    /// <summary>Title.</summary>
    public string? Title { get; set; }
    /// <summary>Collection, journal, or containing work title.</summary>
    public string? ContainerTitle { get; set; }
    /// <summary>Collection title.</summary>
    public string? CollectionTitle { get; set; }
    /// <summary>Publisher.</summary>
    public string? Publisher { get; set; }
    /// <summary>Publisher place.</summary>
    public string? PublisherPlace { get; set; }
    /// <summary>Edition.</summary>
    public string? Edition { get; set; }
    /// <summary>Volume.</summary>
    public string? Volume { get; set; }
    /// <summary>Issue or number.</summary>
    public string? Issue { get; set; }
    /// <summary>Page range or article number.</summary>
    public string? Pages { get; set; }
    /// <summary>Abstract.</summary>
    public string? Abstract { get; set; }
    /// <summary>Language code or source language label.</summary>
    public string? Language { get; set; }
    /// <summary>Resource URL.</summary>
    public string? Url { get; set; }
    private readonly List<BibliographyContributor> _contributors = new List<BibliographyContributor>();
    private readonly List<BibliographyDate> _dates = new List<BibliographyDate>();
    private readonly List<BibliographyIdentifier> _identifiers = new List<BibliographyIdentifier>();
    private List<string> _keywords = new List<string>();
    private List<string> _notes = new List<string>();
    private readonly List<BibliographyNativeField> _nativeFields = new List<BibliographyNativeField>();

    /// <summary>Contributors in source order.</summary>
    public IReadOnlyList<BibliographyContributor> Contributors => _contributors;
    /// <summary>Dates in source order.</summary>
    public IReadOnlyList<BibliographyDate> Dates => _dates;
    /// <summary>Typed identifiers in source order.</summary>
    public IReadOnlyList<BibliographyIdentifier> Identifiers => _identifiers;
    /// <summary>Keywords in source order. Setting the property copies the values.</summary>
    public IReadOnlyList<string> Keywords {
        get => _keywords;
        set => _keywords = new List<string>(BibliographyChildList.CopyValues(value, nameof(value)));
    }
    /// <summary>Notes in source order. Setting the property copies the values.</summary>
    public IReadOnlyList<string> Notes {
        get => _notes;
        set => _notes = new List<string>(BibliographyChildList.CopyValues(value, nameof(value)));
    }
    /// <summary>Unknown or not-yet-typed native fields in source order.</summary>
    public IReadOnlyList<BibliographyNativeField> NativeFields => _nativeFields;

    internal List<string> KeywordList => _keywords;
    internal List<string> NoteList => _notes;
    internal List<BibliographyContributor> ContributorList => _contributors;
    internal List<BibliographyDate> DateList => _dates;
    internal List<BibliographyIdentifier> IdentifierList => _identifiers;
    internal List<BibliographyNativeField> NativeFieldList => _nativeFields;

    /// <summary>Adds a contributor at the end, or at <paramref name="index"/>.</summary>
    /// <param name="contributor">The contributor to add.</param>
    /// <param name="index">Zero-based position, or null to append.</param>
    /// <returns>The added contributor.</returns>
    [PowerForge.Fluent.FluentMutator("Contributor")]
    public BibliographyContributor AddContributor(BibliographyContributor contributor, int? index = null) => BibliographyChildList.Add(_contributors, contributor, index, nameof(contributor));
    /// <summary>Removes a contributor.</summary>
    /// <returns>True when the contributor was found and removed.</returns>
    public bool RemoveContributor(BibliographyContributor contributor) => BibliographyChildList.Remove(_contributors, contributor, nameof(contributor));

    /// <summary>Adds a date at the end, or at <paramref name="index"/>.</summary>
    /// <param name="date">The date to add.</param>
    /// <param name="index">Zero-based position, or null to append.</param>
    /// <returns>The added date.</returns>
    [PowerForge.Fluent.FluentMutator("Date")]
    public BibliographyDate AddDate(BibliographyDate date, int? index = null) => BibliographyChildList.Add(_dates, date, index, nameof(date));
    /// <summary>Removes a date.</summary>
    /// <returns>True when the date was found and removed.</returns>
    public bool RemoveDate(BibliographyDate date) => BibliographyChildList.Remove(_dates, date, nameof(date));

    /// <summary>Adds an identifier at the end, or at <paramref name="index"/>, keeping any other identifier with the same scheme.</summary>
    /// <param name="identifier">The identifier to add.</param>
    /// <param name="index">Zero-based position, or null to append.</param>
    /// <returns>The added identifier.</returns>
    [PowerForge.Fluent.FluentMutator("Identifier")]
    public BibliographyIdentifier AddIdentifier(BibliographyIdentifier identifier, int? index = null) => BibliographyChildList.Add(_identifiers, identifier, index, nameof(identifier));
    /// <summary>Removes an identifier.</summary>
    /// <returns>True when the identifier was found and removed.</returns>
    public bool RemoveIdentifier(BibliographyIdentifier identifier) => BibliographyChildList.Remove(_identifiers, identifier, nameof(identifier));

    /// <summary>Adds a native field at the end, or at <paramref name="index"/>.</summary>
    /// <param name="field">The native field to add.</param>
    /// <param name="index">Zero-based position, or null to append.</param>
    /// <returns>The added field.</returns>
    [PowerForge.Fluent.FluentMutator("NativeField")]
    public BibliographyNativeField AddNativeField(BibliographyNativeField field, int? index = null) => BibliographyChildList.Add(_nativeFields, field, index, nameof(field));
    /// <summary>Removes a native field.</summary>
    /// <returns>True when the field was found and removed.</returns>
    public bool RemoveNativeField(BibliographyNativeField field) => BibliographyChildList.Remove(_nativeFields, field, nameof(field));

    /// <summary>Gets the first identifier matching a scheme, ignoring case.</summary>
    public string? GetIdentifier(string scheme) {
        ArgumentNullException.ThrowIfNull(scheme);
        return Identifiers.FirstOrDefault(identifier => string.Equals(identifier.Scheme, scheme, StringComparison.OrdinalIgnoreCase))?.Value;
    }

    /// <summary>Sets or removes the first identifier matching a scheme.</summary>
    public void SetIdentifier(string scheme, string? value) {
        ArgumentException.ThrowIfNullOrWhiteSpace(scheme);
        string normalizedScheme = scheme.Trim();
        BibliographyIdentifier? existing = Identifiers.FirstOrDefault(identifier => string.Equals(identifier.Scheme, normalizedScheme, StringComparison.OrdinalIgnoreCase));
        if (string.IsNullOrWhiteSpace(value)) {
            if (existing != null) _identifiers.Remove(existing);
        } else if (existing == null) {
            _identifiers.Add(new BibliographyIdentifier(normalizedScheme, value!));
        } else {
            existing!.Value = value!;
        }
    }

    /// <summary>Gets the first date having the requested role.</summary>
    public BibliographyDate? GetDate(BibliographyDateRole role) => Dates.FirstOrDefault(date => date.Role == role);
}
