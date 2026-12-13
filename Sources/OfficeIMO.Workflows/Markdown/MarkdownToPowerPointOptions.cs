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

/// <summary>Controls native Markdown outline projection. Diagrams retain source text and report rendering loss.</summary>
[PowerForge.Fluent.Fluent]
public sealed class MarkdownToPowerPointOptions {
    private OfficeImageSourcePolicy _imageSources = new();

    /// <summary>Rejects reported mapping or native presentation loss.</summary>
    public bool FailOnLoss { get; set; }
    /// <summary>Shared visual identity applied during native presentation creation.</summary>
    public OfficeTheme? Theme { get; set; }
    /// <summary>Slide boundary policy; defaults to thematic breaks and title-level headings.</summary>
    public MarkdownSlideBreak SlideBreak { get; set; }
    /// <summary>Heading level used for slide titles, from one through six.</summary>
    public int TitleHeadingLevel { get; set; } = 1;
    /// <summary>Projects blockquotes into speaker notes instead of visible slide content.</summary>
    public bool BlockquotesAsNotes { get; set; } = true;
    /// <summary>Uses title, subtitle and author front matter on the opening slide.</summary>
    public bool RenderFrontMatter { get; set; } = true;
    /// <summary>Optional native slide dimensions; omission keeps the Markup renderer's default canvas.</summary>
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
    /// <summary>Markdown syntax, dialect, normalization and input limits used by source conversion routes.</summary>
    public MarkdownLoadOptions? ReaderOptions { get; set; }

    /// <summary>Copies the parser, directory and network settings without checking them. The conversion checks them when it starts.</summary>
    public MarkdownToPowerPointOptions Clone() {
        var copy = (MarkdownToPowerPointOptions)MemberwiseClone();
        copy.ReaderOptions = ReaderOptions?.Clone();
        copy._imageSources = _imageSources.Clone();
        return copy;
    }

    /// <summary>The checked copy one conversion works on.</summary>
    internal MarkdownToPowerPointOptions Snapshot() {
        if (TitleHeadingLevel < 1 || TitleHeadingLevel > 6) throw new ArgumentOutOfRangeException(nameof(TitleHeadingLevel));
        if (!Enum.IsDefined(typeof(MarkdownSlideBreak), SlideBreak)) throw new ArgumentOutOfRangeException(nameof(SlideBreak));
        _imageSources.Validate();
        return Clone();
    }
}
