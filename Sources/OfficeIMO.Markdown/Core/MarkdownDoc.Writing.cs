using OfficeIMO.Core.Internal;

namespace OfficeIMO.Markdown;

public partial class MarkdownDocument {
    /// <summary>Renders the document to Markdown text.</summary>
    public string ToMarkdown() => ToMarkdown(options: null);

    /// <summary>Renders Markdown using optional writer extensions or portability fallbacks.</summary>
    public string ToMarkdown(MarkdownSaveOptions? options) => ToMarkdown(options, CancellationToken.None);

    /// <summary>Renders Markdown with cooperative cancellation between blocks, inline nodes and writer extensions.</summary>
    public string ToMarkdown(MarkdownSaveOptions? options, CancellationToken cancellationToken) =>
        options?.OnReport == null
            ? WriteMarkdown(options, cancellationToken)
            : OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => {
                // Text leaves out only what the options ask for, so it reports that instead of refusing it the way a save does.
                report = AssessNativeSave(options);
                return WriteMarkdown(options, cancellationToken);
            });

    internal string WriteMarkdown(MarkdownSaveOptions? options, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        // Writer extensions receive the options, so they work on a copy.
        options = options?.Clone() ?? MarkdownSaveOptions.CreateOfficeIMOProfile();
        options.Validate();
        var (blocks, headingCatalog) = GetBlocksAndHeadingSlugs(cancellationToken: cancellationToken);
        var context = new MarkdownWriteContext(this, blocks, options, headingCatalog, cancellationToken);
        using var _ctx = MarkdownRenderContext.Push(context);
        var sb = MarkdownStringBuilderCache.AcquireDocument();
        var renderedFrontMatter = RenderFrontMatter(_frontMatter, options);
        cancellationToken.ThrowIfCancellationRequested();
        if (!string.IsNullOrEmpty(renderedFrontMatter)) {
            sb.AppendLine(renderedFrontMatter);
            sb.AppendLine();
        }
        if (AppendParseOwnedAbbreviationDefinitions(sb, _parseResult, ParseOwnedAbbreviationDefinitions, options) && blocks.Count > 0) sb.AppendLine();
        for (int i = 0; i < blocks.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            string rendered = MarkdownBlockRenderDispatcher.RenderMarkdown(blocks[i], context);
            if (!string.IsNullOrEmpty(rendered)) sb.AppendLine(rendered);
            if (i < blocks.Count - 1) sb.AppendLine();
        }
        string markdown = MarkdownStringBuilderCache.GetDocumentStringAndRelease(sb);
        if (options.NewLine != null) markdown = NormalizeLineEndings(markdown, options.NewLine);
        cancellationToken.ThrowIfCancellationRequested();
        return OfficeOutputBytes.Check(markdown, options.Encoding, options);
    }
}
