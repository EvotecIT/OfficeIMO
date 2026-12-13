namespace OfficeIMO.Markup.Word;

/// <summary>Controls conversion of an Office Markup document to a Word document.</summary>
/// <remarks>
/// The output file rules come from the save options, so <see cref="OfficeOutputOptions.FileConflict"/> and
/// <see cref="OfficeOutputOptions.MaxOutputBytes"/> keep their defaults here. The conversion reports no progress and formats no
/// culture-dependent values, so <see cref="OfficeOutputOptions.Progress"/> and <see cref="OfficeOutputOptions.Culture"/> must stay null.
/// </remarks>
public sealed class MarkupWordExportOptions : OfficeOutputOptions {
    /// <summary>Base directory used to resolve relative resource paths.</summary>
    public string? BaseDirectory { get; set; }
    /// <summary>Whether image paths outside <see cref="BaseDirectory"/> may be read.</summary>
    public bool AllowExternalImagePaths { get; set; }
    /// <summary>Whether base64 PNG and JPEG data URI images may be embedded.</summary>
    public bool AllowDataUriImages { get; set; } = true;
    /// <summary>Maximum decoded data URI image size, in bytes.</summary>
    public long MaximumDataUriImageBytes { get; set; } = 16L * 1024 * 1024;
    /// <summary>Whether unsupported blocks should be preserved as visible text.</summary>
    public bool IncludeUnsupportedBlocksAsText { get; set; } = true;
    /// <summary>Default rendered chart width in pixels.</summary>
    public int DefaultChartWidthPixels { get; set; } = 640;
    /// <summary>Default rendered chart height in pixels.</summary>
    public int DefaultChartHeightPixels { get; set; } = 360;

    /// <summary>Creates an independent copy of these settings.</summary>
    public MarkupWordExportOptions Clone() => (MarkupWordExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new MarkupWordExportOptions {
            BaseDirectory = BaseDirectory,
            AllowExternalImagePaths = AllowExternalImagePaths,
            AllowDataUriImages = AllowDataUriImages,
            MaximumDataUriImageBytes = MaximumDataUriImageBytes,
            IncludeUnsupportedBlocksAsText = IncludeUnsupportedBlocksAsText,
            DefaultChartWidthPixels = DefaultChartWidthPixels,
            DefaultChartHeightPixels = DefaultChartHeightPixels
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Markup to Word");
        if (Progress != null) throw new ArgumentException("Markup to Word reports no progress, so Progress must stay null.", nameof(Progress));
        if (FileConflict != OfficeFileConflictPolicy.Replace) throw new ArgumentException("Set FileConflict on the Word save options.", nameof(FileConflict));
        if (MaxOutputBytes != DefaultMaxOutputBytes) throw new ArgumentException("Set MaxOutputBytes on the Word save options.", nameof(MaxOutputBytes));
    }

    /// <summary>The validated copy one conversion works on.</summary>
    internal static MarkupWordExportOptions CreateEffective(MarkupWordExportOptions? options) {
        MarkupWordExportOptions effective = options?.Clone() ?? new MarkupWordExportOptions();
        effective.Validate();
        return effective;
    }
}
