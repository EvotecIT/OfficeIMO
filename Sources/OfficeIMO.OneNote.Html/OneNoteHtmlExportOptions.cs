using OfficeIMO.Markdown;
using OfficeIMO.OneNote.Markdown;

namespace OfficeIMO.OneNote.Html;

/// <summary>Controls semantic OneNote-to-HTML conversion through the shared Markdown model.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OneNoteHtmlExportOptions {
    /// <summary>OneNote-to-Markdown projection settings. Null uses the defaults.</summary>
    public OneNoteMarkdownExportOptions? ProjectionOptions { get; set; }

    /// <summary>Markdown-to-HTML rendering settings. Null uses the defaults.</summary>
    public MarkdownHtmlExportOptions? HtmlOptions { get; set; }

    /// <summary>
    /// Embeds images and ink that the projection's asset resolver does not place as <c>data:</c> URIs, so the
    /// HTML is self-contained. Defaults to true; set false to emit readable placeholders instead.
    /// Embedding stays on while <see cref="OneNoteMarkdownExportOptions.ImageExportMode"/> in <see cref="ProjectionOptions"/> embeds images.
    /// </summary>
    public bool EmbedImages { get; set; } = true;

    /// <summary>Produces an embeddable fragment instead of a standalone HTML5 document.</summary>
    public bool Fragment { get; set; }

    /// <summary>Throws <see cref="OfficeConversionException"/> when the conversion reports loss.</summary>
    public bool FailOnLoss { get; set; }

    /// <summary>Creates an independent copy of these settings.</summary>
    public OneNoteHtmlExportOptions Clone() => new OneNoteHtmlExportOptions {
        ProjectionOptions = ProjectionOptions?.Clone(),
        HtmlOptions = HtmlOptions?.CloneForRender(),
        EmbedImages = EmbedImages,
        Fragment = Fragment,
        FailOnLoss = FailOnLoss
    };
}
