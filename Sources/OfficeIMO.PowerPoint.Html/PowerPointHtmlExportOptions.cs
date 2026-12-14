using OfficeIMO.Drawing;
using OfficeIMO.Html;

namespace OfficeIMO.PowerPoint.Html;

/// <summary>
/// Options for exporting PowerPoint presentations to HTML.
/// </summary>
/// <remarks>
/// PowerPoint to HTML reports no progress, so <see cref="OfficeOutputOptions.Progress"/> must stay null, and formats no culture-dependent values,
/// so <see cref="OfficeOutputOptions.Culture"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class PowerPointHtmlExportOptions : OfficeOutputOptions {
    private OfficeHtmlDocumentOptions _documentOutput = new() { Language = "en", BodyClass = "officeimo-powerpoint-html" };

    /// <summary>What to write: the content of each slide, the default, or a positioned visual review of the slides.</summary>
    public PowerPointHtmlExportProfile ExportProfile { get; set; }

    /// <summary>The HTML document around the content: shell, title, language, stylesheet delivery, body class and line ending.</summary>
    public OfficeHtmlDocumentOptions DocumentOutput {
        get => _documentOutput;
        set => _documentOutput = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Built-in stylesheet written when <see cref="OfficeHtmlDocumentOptions.DefaultStyles"/> is on.</summary>
    public OfficeVisualThemeKind Style { get; set; } = OfficeVisualThemeKind.WordLike;

    /// <summary>Colors and fonts that replace the ones of <see cref="Style"/>. Null keeps the stylesheet's own.</summary>
    public OfficeTheme? Theme { get; set; }

    /// <summary>
    /// Whether the output starts with an <c>h1</c> showing the title. The document title is written either way.
    /// </summary>
    public OfficeHeadingMode Heading { get; set; }

    /// <summary>Whether each slide starts with an <c>h2</c> such as "Slide 1".</summary>
    public OfficeHeadingMode SlideHeadings { get; set; }

    /// <summary>
    /// When true, visual-review output lists each slide's render diagnostics as visible text below the slide.
    /// Set to false to leave them out of the HTML; they are still reported in the conversion report.
    /// </summary>
    public bool IncludeRenderDiagnostics { get; set; } = true;

    /// <summary>When true, hidden slides are included.</summary>
    public bool IncludeHiddenSlides { get; set; }

    /// <summary>When true, notes are included in the extraction proof block.</summary>
    public bool IncludeNotes { get; set; } = true;

    /// <summary>When true, tables are exported.</summary>
    public bool IncludeTables { get; set; } = true;

    /// <summary>When true, hidden shapes are included in semantic and positioned review output.</summary>
    public bool IncludeHiddenShapes { get; set; }

    /// <summary>When true, emits slide-aligned extraction markdown as proof text.</summary>
    public bool IncludeExtractionProof { get; set; } = true;

    /// <summary>When true, exposes masters, layouts, theme identity, and template assets as inert review metadata.</summary>
    public bool IncludeMasterInventory { get; set; } = true;

    /// <summary>When true, emits semantic SmartArt snapshots or diagnosed text fallbacks.</summary>
    public bool IncludeSmartArt { get; set; } = true;

    /// <summary>When true, emits media kind, poster-frame, and playback metadata without executing media.</summary>
    public bool IncludeMedia { get; set; } = true;

    /// <summary>When true, reports supported picture adjustments and diagnosed effect simplifications.</summary>
    public bool IncludeAdvancedEffects { get; set; } = true;

    /// <summary>
    /// Caller-supplied TrueType faces used to measure and embed slide text in visual-review snapshots,
    /// ahead of installed platform fonts. Null by default, which keeps platform font resolution.
    /// </summary>
    public OfficeFontFaceCollection? Fonts { get; set; }

    /// <summary>Creates an independent copy.</summary>
    public PowerPointHtmlExportOptions Clone() => (PowerPointHtmlExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new PowerPointHtmlExportOptions {
            ExportProfile = ExportProfile,
            DocumentOutput = DocumentOutput.Clone(),
            Style = Style,
            Theme = Theme,
            Heading = Heading,
            SlideHeadings = SlideHeadings,
            IncludeRenderDiagnostics = IncludeRenderDiagnostics,
            IncludeHiddenSlides = IncludeHiddenSlides,
            IncludeNotes = IncludeNotes,
            IncludeTables = IncludeTables,
            IncludeHiddenShapes = IncludeHiddenShapes,
            IncludeExtractionProof = IncludeExtractionProof,
            IncludeMasterInventory = IncludeMasterInventory,
            IncludeSmartArt = IncludeSmartArt,
            IncludeMedia = IncludeMedia,
            IncludeAdvancedEffects = IncludeAdvancedEffects,
            Fonts = Fonts?.Clone()
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("PowerPoint to HTML");
        if (Progress != null) throw new ArgumentException("PowerPoint to HTML reports no progress, so Progress must stay null.", nameof(Progress));
        if (!Enum.IsDefined(typeof(PowerPointHtmlExportProfile), ExportProfile)) throw new ArgumentOutOfRangeException(nameof(ExportProfile));
        if (!Enum.IsDefined(typeof(OfficeVisualThemeKind), Style)) throw new ArgumentOutOfRangeException(nameof(Style));
        if (!Enum.IsDefined(typeof(OfficeHeadingMode), Heading)) throw new ArgumentOutOfRangeException(nameof(Heading));
        if (!Enum.IsDefined(typeof(OfficeHeadingMode), SlideHeadings)) throw new ArgumentOutOfRangeException(nameof(SlideHeadings));
        DocumentOutput.Validate();
    }

    /// <summary>The validated copy an entry point works on. <paramref name="path"/> is the HTML file of a path save.</summary>
    internal static PowerPointHtmlExportOptions CreateEffective(PowerPointHtmlExportOptions? options, string? path = null) {
        PowerPointHtmlExportOptions effective = options?.Clone() ?? new PowerPointHtmlExportOptions();
        effective.Validate();
        OfficeHtmlStylesheetFile.Bind(effective.DocumentOutput, path, effective.FileConflict);
        return effective;
    }
}
