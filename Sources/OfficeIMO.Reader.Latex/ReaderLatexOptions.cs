namespace OfficeIMO.Reader.Latex;

/// <summary>Options for adapting native LaTeX documents to Reader chunks.</summary>
[PowerForge.Fluent.Fluent]
public sealed class ReaderLatexOptions {
    /// <summary>Emits semantic block chunks instead of whole-document chunks.</summary>
    public bool ChunkByBlock { get; set; } = true;
    /// <summary>Includes parser and conversion diagnostics.</summary>
    public bool IncludeDiagnostics { get; set; } = true;
    /// <summary>Native parse options.</summary>
    public LatexLoadOptions LoadOptions { get; set; } = new LatexLoadOptions();
    /// <summary>Markdown projection options.</summary>
    public LatexMarkdownExportOptions MarkdownOptions { get; set; } = new LatexMarkdownExportOptions();
}

internal static class ReaderLatexOptionsCloner {
    internal static ReaderLatexOptions Clone(ReaderLatexOptions? options) {
        ReaderLatexOptions source = options ?? new ReaderLatexOptions();
        LatexLoadOptions parse = source.LoadOptions ?? new LatexLoadOptions();
        LatexMarkdownExportOptions markdown = source.MarkdownOptions?.Clone() ?? new LatexMarkdownExportOptions();
        // The reader returns conversion losses as chunk warnings, so a loss never stops the read.
        markdown.LossPolicy = OfficeLossPolicy.Report;
        return new ReaderLatexOptions {
            ChunkByBlock = source.ChunkByBlock,
            IncludeDiagnostics = source.IncludeDiagnostics,
            LoadOptions = parse.Clone(),
            MarkdownOptions = markdown
        };
    }
}
