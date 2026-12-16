namespace OfficeIMO;

/// <summary>
/// The core document properties of a Word, Excel or PowerPoint file: title, author, dates and the other
/// values stored in the package's core properties part. Changes apply to the document they came from.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class OfficeDocumentProperties {
    private readonly IOfficeDocumentPropertyStore _store;

    internal OfficeDocumentProperties(IOfficeDocumentPropertyStore store) {
        _store = store ?? throw new ArgumentNullException(nameof(store));
    }

    /// <summary>Gets or sets the author of the document (<c>dc:creator</c>).</summary>
    public string? Author {
        get => _store.GetText(OfficeCoreProperty.Author);
        set => _store.SetText(OfficeCoreProperty.Author, value);
    }

    /// <summary>Gets or sets the title of the document.</summary>
    public string? Title {
        get => _store.GetText(OfficeCoreProperty.Title);
        set => _store.SetText(OfficeCoreProperty.Title, value);
    }

    /// <summary>Gets or sets the subject of the document.</summary>
    public string? Subject {
        get => _store.GetText(OfficeCoreProperty.Subject);
        set => _store.SetText(OfficeCoreProperty.Subject, value);
    }

    /// <summary>Gets or sets the description (comments) of the document.</summary>
    public string? Description {
        get => _store.GetText(OfficeCoreProperty.Description);
        set => _store.SetText(OfficeCoreProperty.Description, value);
    }

    /// <summary>Gets or sets a delimited set of keywords used to search and index the document.</summary>
    public string? Keywords {
        get => _store.GetText(OfficeCoreProperty.Keywords);
        set => _store.SetText(OfficeCoreProperty.Keywords, value);
    }

    /// <summary>Gets or sets the category of the document.</summary>
    public string? Category {
        get => _store.GetText(OfficeCoreProperty.Category);
        set => _store.SetText(OfficeCoreProperty.Category, value);
    }

    /// <summary>Gets or sets the user who last modified the document.</summary>
    public string? LastModifiedBy {
        get => _store.GetText(OfficeCoreProperty.LastModifiedBy);
        set => _store.SetText(OfficeCoreProperty.LastModifiedBy, value);
    }

    /// <summary>Gets or sets the revision number of the document.</summary>
    public string? Revision {
        get => _store.GetText(OfficeCoreProperty.Revision);
        set => _store.SetText(OfficeCoreProperty.Revision, value);
    }

    /// <summary>Gets or sets the version of the document.</summary>
    public string? Version {
        get => _store.GetText(OfficeCoreProperty.Version);
        set => _store.SetText(OfficeCoreProperty.Version, value);
    }

    /// <summary>Gets or sets when the document was created. The file stores the value in UTC.</summary>
    public DateTimeOffset? Created {
        get => ToOffset(_store.GetDate(OfficeCoreProperty.Created));
        set => _store.SetDate(OfficeCoreProperty.Created, ToUtc(value));
    }

    /// <summary>Gets or sets when the document was last modified. The file stores the value in UTC.</summary>
    public DateTimeOffset? Modified {
        get => ToOffset(_store.GetDate(OfficeCoreProperty.Modified));
        set => _store.SetDate(OfficeCoreProperty.Modified, ToUtc(value));
    }

    /// <summary>Gets or sets when the document was last printed. The file stores the value in UTC.</summary>
    public DateTimeOffset? LastPrinted {
        get => ToOffset(_store.GetDate(OfficeCoreProperty.LastPrinted));
        set => _store.SetDate(OfficeCoreProperty.LastPrinted, ToUtc(value));
    }

    /// <summary>Converts a stored package date to an offset; dates without a kind are UTC, as the package writes them.</summary>
    internal static DateTimeOffset? ToOffset(DateTime? value) {
        if (!value.HasValue) return null;
        DateTime date = value.Value;
        return date.Kind == DateTimeKind.Local
            ? new DateTimeOffset(date).ToUniversalTime()
            : new DateTimeOffset(DateTime.SpecifyKind(date, DateTimeKind.Utc));
    }

    internal static DateTime? ToUtc(DateTimeOffset? value) => value?.UtcDateTime;
}

/// <summary>The core properties every OOXML format stores in its core properties part.</summary>
internal enum OfficeCoreProperty {
    Author,
    Title,
    Subject,
    Description,
    Keywords,
    Category,
    LastModifiedBy,
    Revision,
    Version,
    Created,
    Modified,
    LastPrinted
}

/// <summary>Reads and writes a format's core properties for <see cref="OfficeDocumentProperties"/>.</summary>
internal interface IOfficeDocumentPropertyStore {
    string? GetText(OfficeCoreProperty property);
    void SetText(OfficeCoreProperty property, string? value);
    DateTime? GetDate(OfficeCoreProperty property);
    void SetDate(OfficeCoreProperty property, DateTime? value);
}
