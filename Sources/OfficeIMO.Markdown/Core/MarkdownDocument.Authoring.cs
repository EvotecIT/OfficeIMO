namespace OfficeIMO.Markdown;

public partial class MarkdownDocument {
    /// <summary>Appends a paragraph containing plain text and returns it.</summary>
    public ParagraphBlock AddParagraph(string text) => Add(new ParagraphBlock(new InlineSequence().Text(text)));

    /// <summary>Appends a paragraph composed with <see cref="InlineSequence"/> and returns it.</summary>
    public ParagraphBlock AddParagraph(Action<InlineSequence> build) {
        ArgumentNullException.ThrowIfNull(build);
        InlineSequence builder = new InlineSequence();
        build(builder);
        return Add(new ParagraphBlock(builder));
    }

    /// <summary>Appends an ATX heading and returns it.</summary>
    /// <param name="text">Heading text.</param>
    /// <param name="level">Heading level from 1 to 6.</param>
    public HeadingBlock AddHeading(string text, int level = 1) {
        if (level < 1 || level > 6) throw new ArgumentOutOfRangeException(nameof(level), level, "Markdown heading levels are 1 to 6.");
        return Add(new HeadingBlock(level, text));
    }

    /// <summary>Appends a bulleted list composed with <see cref="MarkdownUnorderedListBuilder"/> and returns it.</summary>
    public UnorderedListBlock AddList(Action<MarkdownUnorderedListBuilder> build) {
        ArgumentNullException.ThrowIfNull(build);
        MarkdownUnorderedListBuilder builder = new MarkdownUnorderedListBuilder();
        build(builder);
        return Add(builder.Build());
    }

    /// <summary>Appends a bulleted list with one item per value, formatted with <c>ToString()</c>.</summary>
    public UnorderedListBlock AddList<T>(IEnumerable<T> items) {
        ArgumentNullException.ThrowIfNull(items);
        return AddList(builder => builder.Items(items, null));
    }

    /// <summary>Appends a numbered list composed with <see cref="MarkdownOrderedListBuilder"/> and returns it.</summary>
    public OrderedListBlock AddNumberedList(Action<MarkdownOrderedListBuilder> build) {
        ArgumentNullException.ThrowIfNull(build);
        MarkdownOrderedListBuilder builder = new MarkdownOrderedListBuilder();
        build(builder);
        return Add(builder.Build());
    }

    /// <summary>Appends a numbered list with one item per value, formatted with <c>ToString()</c>.</summary>
    /// <param name="items">Item values.</param>
    /// <param name="start">First item number.</param>
    public OrderedListBlock AddNumberedList<T>(IEnumerable<T> items, int start = 1) {
        ArgumentNullException.ThrowIfNull(items);
        return AddNumberedList(builder => builder.StartAt(start).Items(items, null));
    }

    /// <summary>Appends a term/definition list composed with <see cref="MarkdownDefinitionListBuilder"/> and returns it.</summary>
    public DefinitionListBlock AddDefinitionList(Action<MarkdownDefinitionListBuilder> build) {
        ArgumentNullException.ThrowIfNull(build);
        MarkdownDefinitionListBuilder builder = new MarkdownDefinitionListBuilder();
        build(builder);
        return Add(builder.Build());
    }

    /// <summary>Appends an image and returns it.</summary>
    /// <param name="path">Image path or URL.</param>
    /// <param name="altText">Alternative text.</param>
    /// <param name="title">Optional image title.</param>
    /// <param name="width">Optional display width.</param>
    /// <param name="height">Optional display height.</param>
    public ImageBlock AddImage(string path, string? altText = null, string? title = null, OfficeLength? width = null, OfficeLength? height = null)
        => Add(new ImageBlock(path, altText, title, width, height));

    /// <summary>Appends a table composed with <see cref="MarkdownTableBuilder"/> and returns it.</summary>
    /// <remarks>Column alignment, including the numeric/date heuristics, is set on the builder.</remarks>
    public TableBlock AddTable(Action<MarkdownTableBuilder> build) {
        ArgumentNullException.ThrowIfNull(build);
        MarkdownTableBuilder builder = new MarkdownTableBuilder();
        build(builder);
        return Add(builder.Build());
    }

    /// <summary>Appends a block quote with a single line of text and returns it.</summary>
    public QuoteBlock AddQuote(string text) => Add(new QuoteBlock(new[] { text ?? string.Empty }));

    /// <summary>Appends a block quote composed with <see cref="MarkdownQuoteBuilder"/> and returns it.</summary>
    public QuoteBlock AddQuote(Action<MarkdownQuoteBuilder> build) {
        ArgumentNullException.ThrowIfNull(build);
        MarkdownQuoteBuilder builder = new MarkdownQuoteBuilder();
        build(builder);
        return Add(builder.Build());
    }

    /// <summary>Appends a collapsible details block and returns it.</summary>
    /// <param name="summary">Summary text shown when the block is collapsed.</param>
    /// <param name="buildBody">Builds the body content.</param>
    /// <param name="open">Whether the block starts expanded.</param>
    public DetailsBlock AddDetails(string summary, Action<MarkdownDocument> buildBody, bool open = false) {
        ArgumentNullException.ThrowIfNull(buildBody);
        var body = MarkdownDocument.Create();
        buildBody(body);
        return Add(new DetailsBlock(new SummaryBlock(summary), body.Blocks, open));
    }

    /// <summary>Appends a horizontal rule and returns it.</summary>
    public HorizontalRuleBlock AddHorizontalRule() => Add(new HorizontalRuleBlock());

    /// <summary>Appends a callout (admonition) with a plain-text body and returns it.</summary>
    public CalloutBlock AddCallout(string kind, string title, string body) => Add(new CalloutBlock(kind, title, body));

    /// <summary>Appends a callout (admonition) with Markdown body content and returns it.</summary>
    public CalloutBlock AddCallout(string kind, string title, Action<MarkdownDocument> buildBody) {
        ArgumentNullException.ThrowIfNull(buildBody);
        var body = MarkdownDocument.Create();
        buildBody(body);
        return Add(new CalloutBlock(kind, title, body.Blocks));
    }

    /// <summary>Appends a fenced code block and returns it.</summary>
    /// <param name="language">Info-string language, or empty for none.</param>
    /// <param name="content">Code text.</param>
    public CodeBlock AddCode(string language, string content) => Add(new CodeBlock(language, content));
}
