using OfficeIMO.Markdown.Pdf;
using OfficeIMO.OneNote.Markdown;

namespace OfficeIMO.OneNote.Pdf;

/// <summary>Supported OneNote-to-PDF projection.</summary>
public enum OneNotePdfProjectionMode {
    /// <summary>Projects OneNote into reading-order headings, paragraphs, lists, tables, links, and explicit asset placeholders.</summary>
    SemanticDocument = 0
}

/// <summary>Controls explicit semantic OneNote-to-PDF projection.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> and the other shared settings on this object apply to the whole call.
/// The route reports no progress and formats no culture-dependent values, so <see cref="OfficeOutputOptions.Progress"/>
/// and <see cref="OfficeOutputOptions.Culture"/> must stay null.
/// </remarks>
public sealed class OneNotePdfExportOptions : OfficeOutputOptions {
    private OneNoteMarkdownExportOptions _projectionOptions = new OneNoteMarkdownExportOptions { ImageExportMode = OfficeImageExportMode.Embedded };
    private MarkdownPdfExportOptions _markdownOptions = new MarkdownPdfExportOptions();

    /// <summary>Projection mode. OfficeIMO currently supports only the explicit semantic-document contract.</summary>
    public OneNotePdfProjectionMode ProjectionMode { get; set; } = OneNotePdfProjectionMode.SemanticDocument;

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
    /// the ones on this nested object for the call.
    /// </summary>
    public MarkdownPdfExportOptions MarkdownOptions {
        get => _markdownOptions;
        set => _markdownOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Creates an independent copy of these settings.</summary>
    public OneNotePdfExportOptions Clone() => (OneNotePdfExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new OneNotePdfExportOptions {
            ProjectionMode = ProjectionMode,
            ProjectionOptions = _projectionOptions.Clone(),
            MarkdownOptions = _markdownOptions.Clone()
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("OneNote PDF");
        if (Progress != null) throw new ArgumentException("OneNote to PDF reports no progress, so Progress must stay null.", nameof(Progress));
        if (ProjectionMode != OneNotePdfProjectionMode.SemanticDocument) {
            throw new ArgumentOutOfRangeException(nameof(ProjectionMode), ProjectionMode, "Unsupported OneNote PDF projection mode.");
        }
        _markdownOptions.Validate();
    }

    /// <summary>The validated copy an entry point works on; the nested Markdown options take this object's shared settings.</summary>
    internal static OneNotePdfExportOptions CreateEffective(OneNotePdfExportOptions? options) {
        OneNotePdfExportOptions effective = (options ?? new OneNotePdfExportOptions()).Clone();
        effective.CopyOutputOptionsTo(effective._markdownOptions);
        effective.Validate();
        return effective;
    }
}
