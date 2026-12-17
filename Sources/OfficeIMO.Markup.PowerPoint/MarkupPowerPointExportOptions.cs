using OfficeIMO.PowerPoint;

namespace OfficeIMO.Markup.PowerPoint;

/// <summary>Controls conversion of an Office Markup document to a PowerPoint presentation.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> defaults to <see cref="OfficeLossPolicy.Report"/>.
/// <see cref="OfficeOutputOptions.FileConflict"/> applies to saves with a path and <see cref="OfficeOutputOptions.MaxOutputBytes"/>
/// limits the written presentation. The conversion reports no progress and formats no culture-dependent values, so
/// <see cref="OfficeOutputOptions.Progress"/> and <see cref="OfficeOutputOptions.Culture"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class MarkupPowerPointExportOptions : OfficeOutputOptions {
    // Markup can expand into many peer shapes, so the default export does not run the quadratic pairwise collision scan.
    private PowerPointDeckPreflightOptions _preflightOptions = new PowerPointDeckPreflightOptions { DetectShapeCollisions = false };

    /// <summary>Shared visual identity for the new presentation and its default text styles. Explicit block styling is retained.</summary>
    public OfficeTheme? Theme { get; set; }

    /// <summary>Base directory used to resolve relative resource paths.</summary>
    public string? BaseDirectory { get; set; }
    /// <summary>Slide width.</summary>
    public OfficeLength SlideWidth { get; set; } = OfficeLength.Inches(10.0);
    /// <summary>Slide height.</summary>
    public OfficeLength SlideHeight { get; set; } = OfficeLength.Inches(5.625);
    /// <summary>Whether unsupported blocks should be preserved as visible text.</summary>
    public bool IncludeUnsupportedBlocksAsText { get; set; } = true;
    /// <summary>Whether image paths outside <see cref="BaseDirectory"/> may be read.</summary>
    public bool IncludeImagesOutsideBaseDirectory { get; set; }
    /// <summary>Whether base64 PNG and JPEG data URI images may be embedded.</summary>
    public bool IncludeDataUriImages { get; set; } = true;
    /// <summary>Maximum decoded data URI image size in bytes. Defaults to 16 MiB.</summary>
    public long MaxDataUriImageBytes { get; set; } = 16L * 1024 * 1024;
    /// <summary>Whether Mermaid diagram blocks become images when a renderer is available.</summary>
    public bool MermaidDiagramsAsImages { get; set; } = true;
    /// <summary>Optional Mermaid renderer executable path.</summary>
    public string? MermaidRendererPath { get; set; }
    /// <summary>Optional directory for temporary rendering artifacts.</summary>
    public string? TemporaryDirectory { get; set; }
    /// <summary>Maximum Mermaid renderer execution time in milliseconds.</summary>
    public int MermaidRenderTimeoutMilliseconds { get; set; } = 30000;
    /// <summary>
    /// Deck preflight rules applied after conversion. By default the bounded checks run without pairwise
    /// shape-collision detection; set <see cref="PowerPointDeckPreflightOptions.DetectShapeCollisions"/> to include it.
    /// </summary>
    public PowerPointDeckPreflightOptions PreflightOptions {
        get => _preflightOptions;
        set => _preflightOptions = value ?? throw new ArgumentNullException(nameof(value));
    }
    /// <summary>Whether preflight findings should fail the conversion.</summary>
    public bool FailOnPreflightFindings { get; set; }

    /// <summary>Creates an independent copy of these settings.</summary>
    public MarkupPowerPointExportOptions Clone() => (MarkupPowerPointExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new MarkupPowerPointExportOptions {
            Theme = Theme,
            BaseDirectory = BaseDirectory,
            SlideWidth = SlideWidth,
            SlideHeight = SlideHeight,
            IncludeUnsupportedBlocksAsText = IncludeUnsupportedBlocksAsText,
            IncludeImagesOutsideBaseDirectory = IncludeImagesOutsideBaseDirectory,
            IncludeDataUriImages = IncludeDataUriImages,
            MaxDataUriImageBytes = MaxDataUriImageBytes,
            MermaidDiagramsAsImages = MermaidDiagramsAsImages,
            MermaidRendererPath = MermaidRendererPath,
            TemporaryDirectory = TemporaryDirectory,
            MermaidRenderTimeoutMilliseconds = MermaidRenderTimeoutMilliseconds,
            FailOnPreflightFindings = FailOnPreflightFindings,
            PreflightOptions = PreflightOptions.Clone()
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Markup to PowerPoint");
        if (Progress != null) throw new ArgumentException("Markup to PowerPoint reports no progress, so Progress must stay null.", nameof(Progress));
        ArgumentOutOfRangeException.ThrowIfNegative(MaxDataUriImageBytes);
    }

    /// <summary>The validated copy one conversion works on.</summary>
    internal static MarkupPowerPointExportOptions CreateEffective(MarkupPowerPointExportOptions? options) {
        MarkupPowerPointExportOptions effective = options?.Clone() ?? new MarkupPowerPointExportOptions();
        effective.Validate();
        return effective;
    }
}
