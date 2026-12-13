using OfficeIMO.Markdown;
using OfficeIMO.PowerPoint;

namespace OfficeIMO.Workflows;

/// <summary>Boundaries that start a new slide in a Markdown outline.</summary>
public enum MarkdownSlideBreak {
    /// <summary>A thematic break or title-level heading starts a slide.</summary>
    ThematicBreakOrHeading,
    /// <summary>Only thematic breaks start slides.</summary>
    ThematicBreak,
    /// <summary>Only title-level headings start slides.</summary>
    Heading
}

/// <summary>Options for converting a Markdown outline to a PowerPoint presentation.</summary>
/// <remarks>
/// Diagrams keep their source text and are reported as a loss. The conversion formats no culture-dependent values and reports
/// no progress, so <see cref="OfficeOutputOptions.Culture"/> and <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class MarkdownPowerPointExportOptions : OfficeOutputOptions {
    private OfficeImageSourcePolicy _imageSources = new();
    private MarkdownLoadOptions _readerOptions = MarkdownLoadOptions.CreateOfficeIMOProfile();

    /// <summary>Shared visual identity for the new presentation.</summary>
    public OfficeTheme? Theme { get; set; }
    /// <summary>What starts a new slide; defaults to thematic breaks and title-level headings.</summary>
    public MarkdownSlideBreak SlideBreak { get; set; }
    /// <summary>Heading level used for slide titles, from one through six.</summary>
    public int TitleHeadingLevel { get; set; } = 1;
    /// <summary>Puts blockquotes in the speaker notes instead of on the slide.</summary>
    public bool BlockquotesAsNotes { get; set; } = true;
    /// <summary>Writes title, subtitle and author front matter on the opening slide.</summary>
    public bool IncludeFrontMatter { get; set; } = true;
    /// <summary>Optional slide size. Null keeps the default 10 by 5.625 inch slide.</summary>
    public PowerPointSlideSizePreset? SlideSize { get; set; }
    /// <summary>Base directory for relative images. File conversion supplies the source directory when omitted.</summary>
    public string? BaseDirectory { get; set; }
    /// <summary>
    /// Which images are read and how large they may be. Data URI images are embedded by default; local files and remote images
    /// need <see cref="OfficeImageSourcePolicy.IncludeLocalFiles"/> and <see cref="OfficeImageSourcePolicy.IncludeRemoteImages"/>.
    /// With no <see cref="OfficeImageSourcePolicy.AllowedDirectories"/>, <see cref="BaseDirectory"/> is the only allowed folder.
    /// </summary>
    public OfficeImageSourcePolicy ImageSources {
        get => _imageSources;
        set => _imageSources = value ?? throw new ArgumentNullException(nameof(value));
    }
    /// <summary>Markdown reader settings for calls that parse the source text. Defaults to the OfficeIMO reader profile.</summary>
    public MarkdownLoadOptions ReaderOptions {
        get => _readerOptions;
        set => _readerOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Creates an independent copy. Image callbacks are shared.</summary>
    public MarkdownPowerPointExportOptions Clone() => (MarkdownPowerPointExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new MarkdownPowerPointExportOptions {
            Theme = Theme, SlideBreak = SlideBreak, TitleHeadingLevel = TitleHeadingLevel, BlockquotesAsNotes = BlockquotesAsNotes,
            IncludeFrontMatter = IncludeFrontMatter, SlideSize = SlideSize, BaseDirectory = BaseDirectory,
            ImageSources = _imageSources.Clone(), ReaderOptions = _readerOptions.Clone()
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Markdown to PowerPoint");
        if (Progress != null) throw new ArgumentException("Markdown to PowerPoint reports no progress, so Progress must stay null.", nameof(Progress));
        if (TitleHeadingLevel < 1 || TitleHeadingLevel > 6) throw new ArgumentOutOfRangeException(nameof(TitleHeadingLevel));
        if (!Enum.IsDefined(typeof(MarkdownSlideBreak), SlideBreak)) throw new ArgumentOutOfRangeException(nameof(SlideBreak));
        if (SlideSize is { } size && !Enum.IsDefined(typeof(PowerPointSlideSizePreset), size)) throw new ArgumentOutOfRangeException(nameof(SlideSize));
        _imageSources.Validate();
    }

    /// <summary>The validated copy one conversion works on.</summary>
    internal static MarkdownPowerPointExportOptions CreateEffective(MarkdownPowerPointExportOptions? options) {
        MarkdownPowerPointExportOptions effective = options?.Clone() ?? new MarkdownPowerPointExportOptions();
        effective.Validate();
        return effective;
    }
}
