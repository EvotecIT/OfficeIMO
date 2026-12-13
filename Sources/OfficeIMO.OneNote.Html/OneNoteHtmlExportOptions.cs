using OfficeIMO.Markdown;
using OfficeIMO.OneNote.Markdown;

namespace OfficeIMO.OneNote.Html;

/// <summary>Selects the HTML content contract.</summary>
public enum OneNoteHtmlProjectionMode {
    /// <summary>Writes reading-order headings, paragraphs, lists, tables, links and images through the shared Markdown model.</summary>
    SemanticDocument = 0,
    /// <summary>Draws each OneNote page as one SVG canvas, with the ink, pictures and text where the page has them.</summary>
    VisualPages = 1
}

/// <summary>Controls OneNote-to-HTML conversion.</summary>
/// <remarks>
/// <see cref="Mode"/> chooses the content contract. <see cref="ProjectionOptions"/> configures
/// <see cref="OneNoteHtmlProjectionMode.SemanticDocument"/>; <see cref="PageRendering"/> and <see cref="IncludeAccessibleText"/>
/// configure <see cref="OneNoteHtmlProjectionMode.VisualPages"/>. The HTML page around either is
/// <see cref="MarkdownHtmlExportOptions.DocumentOutput"/> of <see cref="HtmlOptions"/>.
/// The conversion formats no culture-dependent values and reports no progress, so <see cref="OfficeOutputOptions.Culture"/>
/// and <see cref="OfficeOutputOptions.Progress"/> must stay null. The loss policy, file conflict and output
/// limit of these options apply to the whole conversion and replace the ones on the nested options.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class OneNoteHtmlExportOptions : OfficeOutputOptions {
    private OneNoteMarkdownExportOptions _projectionOptions = new OneNoteMarkdownExportOptions { ImageExportMode = OfficeImageExportMode.Embedded };
    private MarkdownHtmlExportOptions _htmlOptions = new MarkdownHtmlExportOptions { DocumentOutput = { Shell = OfficeHtmlShell.Document } };
    private OneNotePageRenderingOptions _pageRendering = new OneNotePageRenderingOptions();

    /// <summary>HTML content contract. Defaults to <see cref="OneNoteHtmlProjectionMode.SemanticDocument"/>.</summary>
    public OneNoteHtmlProjectionMode Mode { get; set; } = OneNoteHtmlProjectionMode.SemanticDocument;

    /// <summary>
    /// Which pages are converted and how images and links are written. New options embed images and ink as <c>data:</c> URIs, so the
    /// HTML is self-contained; set <see cref="OneNoteMarkdownExportOptions.ImageExportMode"/> to
    /// <see cref="OfficeImageExportMode.Placeholder"/> for readable placeholders. Change these settings in place to keep the others;
    /// an object assigned here replaces them all.
    /// </summary>
    public OneNoteMarkdownExportOptions ProjectionOptions {
        get => _projectionOptions;
        set => _projectionOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>
    /// How the HTML is written. New options write a complete page. Links with the <c>onenote:</c> scheme are always kept.
    /// Change these settings in place to keep the others; an object assigned here replaces them all.
    /// <see cref="OneNoteHtmlProjectionMode.VisualPages"/> uses only <see cref="MarkdownHtmlExportOptions.DocumentOutput"/>; without
    /// a title it takes the notebook or section name.
    /// </summary>
    public MarkdownHtmlExportOptions HtmlOptions {
        get => _htmlOptions;
        set => _htmlOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Page rendering options shared with image and PDF export, used only by <see cref="OneNoteHtmlProjectionMode.VisualPages"/>.</summary>
    public OneNotePageRenderingOptions PageRendering {
        get => _pageRendering;
        set => _pageRendering = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Whether <see cref="OneNoteHtmlProjectionMode.VisualPages"/> includes the encoded page text for assistive technology and indexing.</summary>
    public bool IncludeAccessibleText { get; set; } = true;

    /// <summary>Creates an independent copy. Callbacks and render extensions are shared.</summary>
    public OneNoteHtmlExportOptions Clone() => (OneNoteHtmlExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new OneNoteHtmlExportOptions {
            Mode = Mode,
            ProjectionOptions = _projectionOptions.Clone(),
            HtmlOptions = _htmlOptions.Clone(),
            PageRendering = _pageRendering.Clone(),
            IncludeAccessibleText = IncludeAccessibleText
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("HTML");
        if (Progress != null) throw new ArgumentException("OneNote to HTML reports no progress, so Progress must stay null.", nameof(Progress));
        if (!Enum.IsDefined(typeof(OneNoteHtmlProjectionMode), Mode)) throw new ArgumentOutOfRangeException(nameof(Mode), Mode, "Unsupported OneNote HTML mode.");
        _projectionOptions.Validate();
        _htmlOptions.Validate();
        _pageRendering.Validate();
    }

    /// <summary>The validated copy an entry point works on. <paramref name="path"/> is the HTML file of a path save.</summary>
    internal static OneNoteHtmlExportOptions CreateEffective(OneNoteHtmlExportOptions? options, string? path = null) {
        OneNoteHtmlExportOptions effective = options?.Clone() ?? new OneNoteHtmlExportOptions();
        effective.CopyOutputOptionsTo(effective._projectionOptions);
        effective.CopyOutputOptionsTo(effective._htmlOptions);
        effective.Validate();
        // The loss policy applies to the findings of every stage together.
        effective._projectionOptions.LossPolicy = OfficeLossPolicy.Report;
        effective._htmlOptions.LossPolicy = OfficeLossPolicy.Report;
        // Links to other pages, sections and paragraphs use the onenote: scheme; keep them so a host can map them.
        IList<string> schemes = effective._htmlOptions.AdditionalAllowedLinkSchemes;
        if (!schemes.Contains(OneNoteLinkScheme, StringComparer.OrdinalIgnoreCase)) schemes.Add(OneNoteLinkScheme);
        OfficeHtmlStylesheetFile.Bind(effective._htmlOptions.DocumentOutput, path, effective.FileConflict);
        return effective;
    }

    internal const string OneNoteLinkScheme = "onenote";
}
