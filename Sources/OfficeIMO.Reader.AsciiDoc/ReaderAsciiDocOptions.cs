namespace OfficeIMO.Reader.AsciiDoc;

/// <summary>Options for adapting native AsciiDoc documents to Reader chunks.</summary>
[PowerForge.Fluent.Fluent]
public sealed class ReaderAsciiDocOptions {
    /// <summary>Emits one logical chunk per supported source block. Defaults to true.</summary>
    public bool ChunkByBlock { get; set; } = true;

    /// <summary>Includes source comments as chunks. Defaults to false.</summary>
    public bool IncludeComments { get; set; }

    /// <summary>Includes document attribute entries as chunks. Defaults to false.</summary>
    public bool IncludeAttributes { get; set; }

    /// <summary>Includes parser and conversion diagnostics as chunk warnings. Defaults to true.</summary>
    public bool IncludeDiagnostics { get; set; } = true;

    /// <summary>Native parser options.</summary>
    public AsciiDocLoadOptions LoadOptions { get; set; } = new AsciiDocLoadOptions();

    /// <summary>Markdown projection options.</summary>
    public AsciiDocMarkdownExportOptions MarkdownOptions { get; set; } = new AsciiDocMarkdownExportOptions();
}

internal static class ReaderAsciiDocOptionsCloner {
    internal static ReaderAsciiDocOptions Clone(ReaderAsciiDocOptions? options) {
        ReaderAsciiDocOptions source = options ?? new ReaderAsciiDocOptions();
        AsciiDocLoadOptions parse = source.LoadOptions ?? new AsciiDocLoadOptions();
        AsciiDocMarkdownExportOptions markdown = source.MarkdownOptions?.Clone() ?? new AsciiDocMarkdownExportOptions();
        // The reader returns conversion losses as chunk warnings, so a loss never stops the read.
        markdown.LossPolicy = OfficeLossPolicy.Report;
        return new ReaderAsciiDocOptions {
            ChunkByBlock = source.ChunkByBlock,
            IncludeComments = source.IncludeComments,
            IncludeAttributes = source.IncludeAttributes,
            IncludeDiagnostics = source.IncludeDiagnostics,
            LoadOptions = new AsciiDocLoadOptions {
                Profile = parse.Profile,
                MaxInputCharacters = parse.MaxInputCharacters,
                MaxInputBytes = parse.MaxInputBytes,
                MaxBlockCount = parse.MaxBlockCount,
                MaxInlineNestingDepth = parse.MaxInlineNestingDepth,
                MaxInlineNodeCount = parse.MaxInlineNodeCount,
                MaxTableCellCount = parse.MaxTableCellCount,
                MaxTableColumnCount = parse.MaxTableColumnCount,
                MaxTableSpan = parse.MaxTableSpan
            },
            MarkdownOptions = markdown
        };
    }
}
