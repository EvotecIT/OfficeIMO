namespace OfficeIMO.Word.OpenDocument;

/// <summary>Controls Word to OpenDocument text (ODT) conversion.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> decides what happens to content the target format cannot hold, approximations included.
/// <see cref="OfficeOutputOptions.FileConflict"/> and <see cref="OfficeOutputOptions.MaxOutputBytes"/> apply when the call writes a file or
/// stream. The conversion formats no culture-dependent values and reports no progress, so <see cref="OfficeOutputOptions.Culture"/> and
/// <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class WordOdtExportOptions : OfficeOutputOptions {
    /// <summary>Copy embedded inline images when their bytes are available.</summary>
    public bool IncludeImages { get; set; } = true;
    /// <summary>Copy default headers and footers.</summary>
    public bool IncludeHeadersAndFooters { get; set; } = true;

    /// <summary>Creates an independent copy of these settings.</summary>
    public WordOdtExportOptions Clone() => (WordOdtExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new WordOdtExportOptions {
            IncludeImages = IncludeImages,
            IncludeHeadersAndFooters = IncludeHeadersAndFooters
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Word to ODT");
        if (Progress != null) throw new ArgumentException("Word to ODT conversion reports no progress, so Progress must stay null.", nameof(Progress));
    }

    internal static WordOdtExportOptions CreateEffective(WordOdtExportOptions? options) {
        WordOdtExportOptions effective = options?.Clone() ?? new WordOdtExportOptions();
        effective.Validate();
        return effective;
    }
}
