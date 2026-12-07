using OfficeIMO.Pdf;

namespace OfficeIMO.Workflows;

[PowerForge.Fluent.Fluent]
public sealed partial class OfficeWorkflowRouteSettings {
    /// <summary>Native logical Markdown projection settings for PDF input.</summary>
    public PdfLogicalMarkdownOptions? PdfMarkdown { get; set; }

    private static PdfLogicalMarkdownOptions? ClonePdfMarkdownOptions(PdfLogicalMarkdownOptions? options) => options == null
        ? null
        : new PdfLogicalMarkdownOptions {
            IncludePageSeparators = options.IncludePageSeparators,
            IncludeImagePlaceholders = options.IncludeImagePlaceholders,
            ImageExportMode = options.ImageExportMode,
            ImageDirectory = options.ImageDirectory,
            MaxEmbeddedImageBytes = options.MaxEmbeddedImageBytes,
            IncludeLinkAnnotations = options.IncludeLinkAnnotations,
            IncludeInlineEmphasis = options.IncludeInlineEmphasis,
            LinkStyle = options.LinkStyle,
            IncludeFormWidgets = options.IncludeFormWidgets,
            IncludeMarkupAnnotations = options.IncludeMarkupAnnotations,
            AlignNumericTableColumns = options.AlignNumericTableColumns,
            PageSeparator = options.PageSeparator
        };
}
