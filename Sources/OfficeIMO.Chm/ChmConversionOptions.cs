namespace OfficeIMO.Chm;

/// <summary>Selection and aggregate budgets shared by CHM conversion adapters.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> defaults to <see cref="OfficeLossPolicy.Report"/>. <see cref="OfficeOutputOptions.MaxOutputBytes"/> limits the combined
/// HTML. A converter that holds these options applies its own output settings to them. The conversion
/// reports no progress and formats no culture-dependent values, so <see cref="OfficeOutputOptions.Progress"/> and
/// <see cref="OfficeOutputOptions.Culture"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class ChmConversionOptions : OfficeOutputOptions {
    /// <summary>Maximum aggregate parsed nodes across selected topics and nodes retained in a combined HTML book.</summary>
    public int MaxHtmlNodes { get; set; } = 1_000_000;
    /// <summary>Optional topic paths. Selected topics retain book order; unknown or non-topic paths are rejected.</summary>
    public IReadOnlyList<string>? TopicPaths { get; set; }
    /// <summary>Maximum topics in one export. The operation fails rather than truncating.</summary>
    public int MaxTopics { get; set; } = 20_000;
    /// <summary>Maximum decoded source HTML characters across selected topics.</summary>
    public int MaxTotalHtmlCharacters { get; set; } = 64 * 1024 * 1024;
    /// <summary>Embeds archive images as data URLs in the combined HTML book and Markdown; false keeps links the open <see cref="ChmDocument"/> resolves. PDF and EPUB read images from the archive.</summary>
    public bool EmbedImages { get; set; } = true;
    /// <summary>Maximum image bytes per embedded image.</summary>
    public int MaxEmbeddedImageBytes { get; set; } = 8 * 1024 * 1024;
    /// <summary>Maximum image bytes embedded in one HTML/Markdown projection, counting repeated references.</summary>
    public long MaxTotalEmbeddedImageBytes { get; set; } = 32L * 1024 * 1024;
    /// <summary>Creates an independent copy.</summary>
    public ChmConversionOptions Clone() => (ChmConversionOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new ChmConversionOptions {
            MaxHtmlNodes = MaxHtmlNodes,
            TopicPaths = TopicPaths == null ? null : Array.AsReadOnly(TopicPaths.ToArray()),
            MaxTopics = MaxTopics,
            MaxTotalHtmlCharacters = MaxTotalHtmlCharacters,
            EmbedImages = EmbedImages,
            MaxEmbeddedImageBytes = MaxEmbeddedImageBytes,
            MaxTotalEmbeddedImageBytes = MaxTotalEmbeddedImageBytes
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("CHM conversion");
        if (Progress != null) throw new ArgumentException("CHM conversion reports no progress, so Progress must stay null.", nameof(Progress));
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxHtmlNodes, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxTopics, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxTotalHtmlCharacters, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxEmbeddedImageBytes, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxTotalEmbeddedImageBytes, 1);
    }

    internal void CopyOutputSettingsTo(OfficeOutputOptions target) => CopyOutputOptionsTo(target);
}
