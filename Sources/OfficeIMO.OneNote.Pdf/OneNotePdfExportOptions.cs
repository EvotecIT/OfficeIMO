using OfficeIMO.Markdown.Pdf;
using OfficeIMO.OneNote.Markdown;

namespace OfficeIMO.OneNote.Pdf;

/// <summary>Selects the PDF content contract.</summary>
public enum OneNotePdfProjectionMode {
    /// <summary>Projects OneNote into reading-order headings, paragraphs, lists, tables, links, and explicit asset placeholders.</summary>
    SemanticDocument = 0,
    /// <summary>Draws each OneNote page as one PDF page of the same size, with the ink, pictures and text where the page has them.</summary>
    VisualPages = 1
}

/// <summary>Controls OneNote-to-PDF conversion.</summary>
/// <remarks>
/// <see cref="Mode"/> chooses the content contract. <see cref="ProjectionOptions"/> configures
/// <see cref="OneNotePdfProjectionMode.SemanticDocument"/> and <see cref="PageRendering"/> configures
/// <see cref="OneNotePdfProjectionMode.VisualPages"/>. PDF writer settings for both modes, such as metadata, encryption and
/// compliance, are on <see cref="MarkdownPdfExportOptions.PdfOptions"/> of <see cref="MarkdownOptions"/>.
/// <see cref="OfficeOutputOptions.LossPolicy"/> and the other shared settings on this object apply to the whole call.
/// The route reports no progress and formats no culture-dependent values, so <see cref="OfficeOutputOptions.Progress"/>
/// and <see cref="OfficeOutputOptions.Culture"/> must stay null.
/// </remarks>
public sealed class OneNotePdfExportOptions : OfficeOutputOptions {
    private OneNoteMarkdownExportOptions _projectionOptions = new OneNoteMarkdownExportOptions { ImageExportMode = OfficeImageExportMode.Embedded };
    private MarkdownPdfExportOptions _markdownOptions = new MarkdownPdfExportOptions();
    private OneNotePageRenderingOptions _pageRendering = new OneNotePageRenderingOptions();

    /// <summary>PDF content contract. Defaults to <see cref="OneNotePdfProjectionMode.SemanticDocument"/>.</summary>
    public OneNotePdfProjectionMode Mode { get; set; } = OneNotePdfProjectionMode.SemanticDocument;

    /// <summary>
    /// OneNote hierarchy, related-page, and binary-asset projection settings. By default pictures and ink drawings
    /// are embedded so the PDF carries them; other attachments stay as named placeholders.
    /// </summary>
    public OneNoteMarkdownExportOptions ProjectionOptions {
        get => _projectionOptions;
        set => _projectionOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>
    /// Markdown-to-PDF layout, resource, font, metadata and compliance settings. The shared settings of this
    /// <see cref="OneNotePdfExportOptions"/> (loss policy, file conflict, culture, progress and output byte limit) replace
    /// the ones on this nested object for the call. <see cref="OneNotePdfProjectionMode.VisualPages"/> uses only
    /// <see cref="MarkdownPdfExportOptions.PdfOptions"/>; its pages keep the OneNote page size, are neutral unless a PDF theme is
    /// set, and have no running header or footer.
    /// </summary>
    public MarkdownPdfExportOptions MarkdownOptions {
        get => _markdownOptions;
        set => _markdownOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>
    /// Page rendering options shared with image and HTML export, used only by <see cref="OneNotePdfProjectionMode.VisualPages"/>.
    /// The shared settings of this <see cref="OneNotePdfExportOptions"/> replace the ones on this nested object for the call.
    /// </summary>
    public OneNotePageRenderingOptions PageRendering {
        get => _pageRendering;
        set => _pageRendering = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Creates an independent copy of these settings.</summary>
    public OneNotePdfExportOptions Clone() => (OneNotePdfExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new OneNotePdfExportOptions {
            Mode = Mode,
            ProjectionOptions = _projectionOptions.Clone(),
            MarkdownOptions = _markdownOptions.Clone(),
            PageRendering = _pageRendering.Clone()
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("OneNote PDF");
        if (Progress != null) throw new ArgumentException("OneNote to PDF reports no progress, so Progress must stay null.", nameof(Progress));
        if (!Enum.IsDefined(typeof(OneNotePdfProjectionMode), Mode)) throw new ArgumentOutOfRangeException(nameof(Mode), Mode, "Unsupported OneNote PDF mode.");
        _markdownOptions.Validate();
        _pageRendering.Validate();
    }

    /// <summary>The validated copy an entry point works on; the nested options take this object's shared settings.</summary>
    internal static OneNotePdfExportOptions CreateEffective(OneNotePdfExportOptions? options) {
        OneNotePdfExportOptions effective = (options ?? new OneNotePdfExportOptions()).Clone();
        effective.CopyOutputOptionsTo(effective._markdownOptions);
        effective.CopyOutputOptionsTo(effective._pageRendering);
        effective.Validate();
        return effective;
    }
}
