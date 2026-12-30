using OfficeIMO.Html;

namespace OfficeIMO.Epub;

/// <summary>Metadata, chapter boundaries and resource policy for a reflowable manuscript import.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> defaults to <see cref="OfficeLossPolicy.Report"/>; <see cref="OfficeLossPolicy.Fail"/> refuses an
/// import whose report lists lost content. <see cref="OfficeOutputOptions.OnReport"/> receives the report of <c>ToEpub</c>. The import
/// reports no progress and formats no culture-dependent values, so <see cref="OfficeOutputOptions.Progress"/> and
/// <see cref="OfficeOutputOptions.Culture"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class EpubManuscriptOptions : OfficeOutputOptions {
    /// <summary>Overrides the source document title. A title is required when the source has none.</summary>
    public string? Title { get; set; }
    /// <summary>Overrides the source document language; otherwise its language or English is used.</summary>
    public string? Language { get; set; }
    /// <summary>Optional stable publication identity.</summary>
    public string? Identifier { get; set; }
    /// <summary>Optional primary creator.</summary>
    public string? Creator { get; set; }
    /// <summary>Proposes chapters at headings of this level or higher; document-local relationships keep connected content together. Zero keeps one chapter.</summary>
    public int ChapterHeadingLevel { get; set; } = 1;
    // Explicit source anchors let structured converters choose chapter starts independently of heading tags.
    internal IReadOnlyDictionary<string, string>? ChapterStarts { get; set; }
    /// <summary>Bounds retained package content independently of HTML input limits.</summary>
    public EpubPublicationLoadOptions RetentionLimits { get; set; } = new EpubPublicationLoadOptions();
    /// <summary>Adds a small responsive stylesheet for reflowable images, tables and prose.</summary>
    public bool IncludeDefaultStyles { get; set; } = true;
    /// <summary>Built-in CSS baseline used when IncludeDefaultStyles is true. Imported source styles follow it in cascade order.</summary>
    public EpubTypographyProfile TypographyProfile { get; set; } = EpubTypographyProfile.Basic;
    /// <summary>Optional application resolver. Import never opens files or contacts the network implicitly.</summary>
    public HtmlRenderResourceResolver? ResourceResolver { get; set; }
    /// <summary>Maximum encoded bytes accepted for one manuscript resource.</summary>
    public long MaxResourceBytes { get; set; } = 10L * 1024 * 1024;
    /// <summary>Maximum encoded resource bytes accepted for one manuscript.</summary>
    public long MaxTotalResourceBytes { get; set; } = 50L * 1024 * 1024;
    /// <summary>Maximum distinct resources accepted for one manuscript.</summary>
    public int MaxResourceCount { get; set; } = 2_000;
    /// <summary>
    /// How HTML produced from a Word, Markdown or HTML manuscript source is parsed: base URI, URL policies and limits.
    /// Null uses the HTML defaults; loading a manuscript file sets its base URI to the file and allows only local and data resources.
    /// A prepared <see cref="HtmlConversionDocument"/> is already parsed, so its conversion ignores this setting.
    /// </summary>
    public HtmlLoadOptions? HtmlLoad { get; set; }
    /// <summary>Maximum bytes read from a manuscript file or stream, at most 64 MiB.</summary>
    public long MaxInputBytes { get; set; } = MaxAllowedInputBytes;
    /// <summary>The largest manuscript source accepted, 64 MiB.</summary>
    public const long MaxAllowedInputBytes = 64L * 1024 * 1024;
    /// <summary>Copies these settings without checking them. The import checks them when it starts.</summary>
    public EpubManuscriptOptions Clone() => (EpubManuscriptOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new EpubManuscriptOptions {
        Title = Title, Language = Language, Identifier = Identifier, Creator = Creator, ChapterHeadingLevel = ChapterHeadingLevel, ChapterStarts = ChapterStarts,
        IncludeDefaultStyles = IncludeDefaultStyles, TypographyProfile = TypographyProfile, ResourceResolver = ResourceResolver, MaxResourceBytes = MaxResourceBytes,
        MaxTotalResourceBytes = MaxTotalResourceBytes, MaxResourceCount = MaxResourceCount,
        HtmlLoad = HtmlLoad?.Clone(), MaxInputBytes = MaxInputBytes,
        RetentionLimits = RetentionLimits == null ? null! : new EpubPublicationLoadOptions {
            OnReport = RetentionLimits.OnReport,
            MaxInputBytes = RetentionLimits.MaxInputBytes, MaxExpandedBytes = RetentionLimits.MaxExpandedBytes,
            MaxEntryBytes = RetentionLimits.MaxEntryBytes, MaxMetadataBytes = RetentionLimits.MaxMetadataBytes, MaxEntries = RetentionLimits.MaxEntries
        }
    };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("EPUB manuscript");
        if (Progress != null) throw new ArgumentException("EPUB manuscript import reports no progress, so Progress must stay null.", nameof(Progress));
        if (MaxInputBytes <= 0 || MaxInputBytes > MaxAllowedInputBytes)
            throw new ArgumentOutOfRangeException(nameof(MaxInputBytes), MaxInputBytes, "The manuscript input limit must be between 1 byte and 64 MiB.");
    }

    /// <summary>The checked copy one publishing operation works on.</summary>
    internal EpubManuscriptOptions Snapshot() {
        if (RetentionLimits == null) throw new InvalidOperationException("Retention limits are required.");
        EpubManuscriptOptions copy = Clone();
        copy.Validate();
        return copy;
    }
}
