# OfficeIMO.Markdown Extension Authoring

This guide captures the current public extension surface for `OfficeIMO.Markdown` after the recent parser, AST, and renderer seam work.

Runnable sample:

- `Sources/OfficeIMO.Examples/Markdown/Markdown07_Custom_Extensions.cs`
- `Sources/OfficeIMO.Examples/Markdown/Markdown08_Custom_Block_Parsers.cs`
- `Sources/OfficeIMO.Examples/Markdown/Markdown09_Custom_Markdown_Write_Overrides.cs`

## What You Can Extend Today

The package now has public seams for:

- block parser registration with `MarkdownBlockParserExtension`
- fenced block registration with `MarkdownFencedBlockExtension`
- inline parser registration with `MarkdownInlineParserExtension`
- post-parse inline AST transforms with `MarkdownInlineTransformExtension`
- post-parse semantic transforms with `IMarkdownDocumentTransform`
- syntax-tree participation with:
  - `ISyntaxMarkdownInline`
  - `ISyntaxMarkdownBlock`
  - `ISyntaxMarkdownBlockWithContext`
- nested block traversal with:
  - `IChildMarkdownBlockContainer`
- HTML rendering with:
  - `IMarkdownBlock.RenderHtml()`
  - `IContextualHtmlMarkdownBlock`
  - `IContextualHtmlMarkdownInline`
  - `MarkdownHtmlExportOptions.BlockRenderExtensions`
  - `MarkdownHtmlExportOptions.InlineRenderExtensions`
  - `MarkdownHtmlExportOptions.SyntaxBlockRenderExtensions`
  - `MarkdownHtmlExportOptions.SyntaxInlineRenderExtensions`
- Markdown rendering with:
  - `MarkdownBlockMarkdownRenderExtension`
  - `MarkdownInlineMarkdownRenderExtension`
  - `MarkdownSyntaxBlockMarkdownRenderExtension`
  - `MarkdownSyntaxInlineMarkdownRenderExtension`
  - `MarkdownWriteContext`
- markdown/html inline participation with:
  - `IRenderableMarkdownInline`
  - `IPlainTextMarkdownInline`
  - `IInlineContainerMarkdownInline`

That means an external extension can now:

- parse custom blocks or inline tokens
- emit typed semantic objects into `MarkdownDocument`
- participate in `ParseWithSyntaxTree(...)`
- expose named AST nodes through `MarkdownSyntaxNode.CustomKind`
- render with normal HTML options/body context

## Recommended Mental Model

Use the public layers like this:

1. Parsing
   Register block, fenced-block, or inline parsers on `MarkdownLoadOptions`.
2. Semantic model
   Return real block/inline objects instead of string placeholders.
3. Inline normalization
   Register `MarkdownInlineTransformExtension` only when a parsed inline AST needs a post-parse normalization pass that is separate from token recognition.
4. Syntax tree
   Implement `ISyntaxMarkdownInline` or `ISyntaxMarkdownBlockWithContext` when you want more than the default `Unknown` node fallback.
5. Rendering
   Implement `IMarkdownBlock.RenderHtml()` for simple self-contained output.
   Implement `IContextualHtmlMarkdownBlock` when rendering depends on `MarkdownHtmlExportOptions` or surrounding blocks.
   Register `MarkdownBlockHtmlRenderExtension` or `MarkdownInlineHtmlRenderExtension` when a package or host needs to override HTML for a semantic type without changing that type.

## Inline Extension Pattern

This is the minimum useful pattern for a custom inline:

```csharp
using OfficeIMO.Markdown;
using System.Text;

public sealed class DoubleBraceInline :
    MarkdownInline,
    IRenderableMarkdownInline,
    IContextualHtmlMarkdownInline,
    IPlainTextMarkdownInline,
    IInlineContainerMarkdownInline,
    ISyntaxMarkdownInline {
    public DoubleBraceInline(InlineSequence inlines) {
        Inlines = inlines ?? new InlineSequence();
    }

    public InlineSequence Inlines { get; }

    public string RenderMarkdown() => "{{" + ((IRenderableMarkdownInline)Inlines).RenderMarkdown() + "}}";

    public string RenderHtml() =>
        "<span data-inline=\"double-brace\">" + ((IRenderableMarkdownInline)Inlines).RenderHtml() + "</span>";

    string IContextualHtmlMarkdownInline.RenderHtml(MarkdownHtmlExportOptions options) =>
        "<span data-inline=\"double-brace\" data-title=\""
        + System.Net.WebUtility.HtmlEncode(options.DocumentOutput.Title)
        + "\">"
        + ((IRenderableMarkdownInline)Inlines).RenderHtml()
        + "</span>";

    public void AppendPlainText(StringBuilder sb) =>
        ((IPlainTextMarkdownInline)Inlines).AppendPlainText(sb);

    InlineSequence? IInlineContainerMarkdownInline.NestedInlines => Inlines;

    public MarkdownSyntaxNode BuildSyntaxNode(MarkdownInlineSyntaxBuilderContext context, MarkdownSourceSpan? span) {
        var children = context.BuildChildren(Inlines);
        return new MarkdownSyntaxNode(
            MarkdownSyntaxKind.Unknown,
            span ?? context.GetAggregateSpan(children),
            literal: RenderMarkdown(),
            children: children,
            associatedObject: this,
            customKind: "double-brace");
    }
}

public static class DoubleBraceExtension {
    public static void Add(MarkdownLoadOptions options) {
        options.InlineParserExtensions.Add(new MarkdownInlineParserExtension(
            "DoubleBrace",
            TryParse));
    }

    private static bool TryParse(MarkdownInlineParserContext context, out MarkdownInlineParseResult result) {
        result = default;
        if (context.CurrentChar != '{'
            || context.Position + 1 >= context.Text.Length
            || context.Text[context.Position + 1] != '{') {
            return false;
        }

        var closing = context.Text.IndexOf("}}", context.Position + 2, StringComparison.Ordinal);
        if (closing < 0) {
            return false;
        }

        var innerLength = closing - (context.Position + 2);
        var nested = context.ParseNestedInlines(2, innerLength);
        result = new MarkdownInlineParseResult(
            new DoubleBraceInline(nested),
            closing + 2 - context.Position);
        return true;
    }
}
```

Inline parser registrations are evaluated in order at each parser position. Return `false` quickly when the current position is not yours; the first extension that returns `true` consumes that slice, later registrations do not get to claim the same marker, and disabled registrations are skipped before core inline parsing continues.

Post-parse inline transform registrations run after the core inline parser and built-in input normalization. They receive an `InlineSequence` and a `MarkdownInlineTransformContext`, can mutate the sequence with `InlineSequence.ReplaceItems(...)`, or can return a replacement `InlineSequence`. Returning `null` is a no-op. Transforms also visit nested inline containers; `MarkdownInlineTransformContext.IsNestedSequence` lets a transform distinguish root paragraph/heading/table-cell sequences from nested label or custom-inline sequences. Source spans stay attached to reused inline node instances; replacement nodes are intentionally spanless unless they came from the parser.

Why each interface matters:

- `IRenderableMarkdownInline`
  lets the node participate in markdown and HTML output
- `IContextualHtmlMarkdownInline`
  lets HTML output react to the active `MarkdownHtmlExportOptions` during real document rendering
- `IPlainTextMarkdownInline`
  keeps plain-text extraction, heading text, and compatibility views working
- `IInlineContainerMarkdownInline`
  lets the object binder and syntax builder descend into nested children
- `ISyntaxMarkdownInline`
  lets the extension publish a stable AST node instead of a generic fallback

## Block Extension Pattern

For fenced blocks, prefer returning a custom block object from `MarkdownFencedBlockExtension`.

```csharp
using OfficeIMO.Markdown;

var options = new MarkdownLoadOptions();
options.FencedBlockExtensions.Add(new MarkdownFencedBlockExtension(
    "Vendor charts",
    new[] { "vendor-chart" },
    context => new VendorChartBlock(context.Language, context.Content)));

public sealed class VendorChartBlock :
    MarkdownBlock,
    IMarkdownBlock,
    ISyntaxMarkdownBlockWithContext,
    IContextualHtmlMarkdownBlock {
    public VendorChartBlock(string language, string payload) {
        Language = language ?? string.Empty;
        Payload = payload ?? string.Empty;
    }

    public string Language { get; }
    public string Payload { get; }

    string IMarkdownBlock.RenderMarkdown() => $"```{Language}\n{Payload}\n```";

    string IMarkdownBlock.RenderHtml() =>
        $"<pre><code class=\"language-{System.Net.WebUtility.HtmlEncode(Language)}\">{System.Net.WebUtility.HtmlEncode(Payload)}</code></pre>";

    string IContextualHtmlMarkdownBlock.RenderHtml(MarkdownBodyRenderContext context) =>
        $"<div data-vendor-chart=\"true\" data-title=\"{System.Net.WebUtility.HtmlEncode(context.Options.DocumentOutput.Title)}\">{System.Net.WebUtility.HtmlEncode(Payload)}</div>";

    public MarkdownSyntaxNode BuildSyntaxNode(MarkdownBlockSyntaxBuilderContext context, MarkdownSourceSpan? span) {
        var payloadNode = context.BuildInlineContainerNode(
            MarkdownSyntaxKind.Paragraph,
            new InlineSequence().Text(Payload),
            literal: Payload);

        var children = new[] {
            new MarkdownSyntaxNode(MarkdownSyntaxKind.CodeFenceInfo, literal: Language),
            payloadNode
        };

        return new MarkdownSyntaxNode(
            MarkdownSyntaxKind.Unknown,
            span ?? context.GetAggregateSpan(children),
            literal: context.NormalizeLiteralLineEndings(((IMarkdownBlock)this).RenderMarkdown()),
            children: children,
            associatedObject: this,
            customKind: "vendor-chart");
    }
}
```

Use:

- `ISyntaxMarkdownBlock`
  when the syntax node is simple and self-contained
- `ISyntaxMarkdownBlockWithContext`
  when you want helper methods for child blocks, owned child-container syntax, inline children, explicit inline-container associated objects, aggregate spans, or literal normalization
- `IContextualHtmlMarkdownBlock`
  when output depends on `MarkdownHtmlExportOptions`, heading catalog behavior, or surrounding blocks

`MarkdownBodyRenderContext` now also exposes public helper methods for extension authors:

- `GetBlockIndex(...)`
  find the current top-level block position
- `GetHeadingAnchor(...)`
  resolve the active anchor slug for a heading block
- `GetPrecedingHeadingAnchor(...)`
  resolve the title heading anchor for section-scoped rendering
- `BuildTocEntries(...)`
  generate TOC-style heading entries without depending on internal catalog types
- `RenderBlock(...)`
  render nested child blocks through the active HTML override dispatcher instead of bypassing syntax-kind or type-targeted render extensions

`MarkdownHtmlExportOptions.BlockRenderExtensions` also supports context-aware override registrations now. When you need an external override to win before the block's own `IContextualHtmlMarkdownBlock` implementation, register a `MarkdownBlockHtmlRenderExtension` with `MarkdownBlockHtmlRenderExtension.CreateContextual(...)`.

Parsed results expose final-tree lookup helpers such as `FindFinalAssociatedObjectAtPosition<T>(...)`, `FindFinalAssociatedObjectContainingSpan<T>(...)`, and `FindFinalAssociatedObjectOverlappingSpan<T>(...)`. Use these when editor or renderer extensions need to resolve a caret or source span back to the nearest live semantic object after document transforms.

`MarkdownHtmlExportOptions.InlineRenderExtensions` provides the matching seam for inline HTML output. Register a `MarkdownInlineHtmlRenderExtension` for the inline type you want to override. Later registrations win when several extensions match the same inline object, and returning `null` from the delegate falls back to the inline's own contextual/default HTML rendering. Use `MarkdownInlineHtmlRenderExtension.CreateContextual(...)` when the inline renderer needs the active `MarkdownHtmlExportOptions`, top-level body context helpers, or source-span-aware semantic object tree.

When an extension needs to target the parsed syntax shape instead of the semantic CLR type, use the syntax-kind override lists:

- `MarkdownHtmlExportOptions.SyntaxBlockRenderExtensions`
- `MarkdownHtmlExportOptions.SyntaxInlineRenderExtensions`
- `MarkdownSaveOptions.SyntaxBlockRenderExtensions`
- `MarkdownSaveOptions.SyntaxInlineRenderExtensions`

Register `MarkdownSyntaxBlockHtmlRenderExtension`, `MarkdownSyntaxInlineHtmlRenderExtension`, `MarkdownSyntaxBlockMarkdownRenderExtension`, or `MarkdownSyntaxInlineMarkdownRenderExtension` with the `MarkdownSyntaxKind` to handle. Later registrations win, returning `null` falls back to the next extension/default renderer, and syntax-kind overrides run before type-targeted overrides. The callback receives the matched final `MarkdownSyntaxNode`, so extension authors can inspect `SourceSpan`, `CustomKind`, parent/child syntax shape, and source slices through the render context.

Render and write contexts expose `TryCreateSourceSlice(...)` and `TryCreateOriginalSourceSlice(...)` overloads for semantic objects, final syntax nodes, and raw `MarkdownSourceSpan` values. Use the span overloads when a block or inline exposes token-level spans such as callout opening marker/kind/closing marker/title tokens or link target/title syntax children.

`MarkdownSaveOptions.BlockRenderExtensions` now has the same pattern through `MarkdownBlockMarkdownRenderExtension.CreateContextual(...)`, with `MarkdownWriteContext` exposing:

- `GetBlockIndex(...)`
- `GetHeadingAnchor(...)`
- `GetPrecedingHeadingAnchor(...)`
- `BuildTocEntries(...)`
- `RenderBlock(...)`

See `Sources/OfficeIMO.Examples/Markdown/Markdown09_Custom_Markdown_Write_Overrides.cs` for a runnable example that writes both default markdown and a customized markdown profile using a contextual TOC override plus a legacy-compatible callout override.

`MarkdownSaveOptions.InlineRenderExtensions` provides the matching seam for inline Markdown output. Register a `MarkdownInlineMarkdownRenderExtension` for the inline type you want to override during `MarkdownDocument.ToMarkdown(...)`. Later registrations win when several extensions match the same inline object, and returning `null` from the delegate falls back to the inline's own `IRenderableMarkdownInline.RenderMarkdown()` implementation. Use `MarkdownInlineMarkdownRenderExtension.CreateContextual(...)` when serialization needs the active `MarkdownSaveOptions`, top-level document context helpers, or parsed source spans from the semantic object tree.

## Delegate Block Parser Pattern

For non-fenced syntax, the public block parser API now has the same delegate-style ergonomics as inline parsing.

Block parser extensions run at their selected placement in registration order. The first parser that returns `true` consumes the block; later parsers at the same placement are not invoked for that block. Use `isEnabled` to opt out cleanly so parsing continues through later extension or core parsers.

```csharp
var options = MarkdownLoadOptions.CreatePortableProfile();
options.BlockParserExtensions.Add(new MarkdownBlockParserExtension(
    "Panel blocks",
    MarkdownBlockParserPlacement.BeforeParagraphs,
    TryParsePanel));

static bool TryParsePanel(MarkdownBlockParserContext context, out MarkdownBlockParseResult result) {
    result = default;
    if (!context.CurrentLine.TrimStart().StartsWith(":::panel ", StringComparison.Ordinal)) {
        return false;
    }

    var title = context.CurrentLine.Trim().Substring(":::panel".Length).Trim();
    var titleStartColumn = context.CurrentLine.IndexOf(title, StringComparison.Ordinal) + 1;
    var titleSourceSpan = context.CreateSourceSpan(
        relativeStartLine: 0,
        startColumn: titleStartColumn,
        relativeEndLine: 0,
        endColumn: titleStartColumn + title.Length - 1);
    var titleInlines = context.ParseInlineText(0, titleStartColumn, title.Length);
    var closingOffset = -1;
    for (var offset = 1; context.TryGetLine(offset, out var line); offset++) {
        if (string.Equals(line.Trim(), ":::", StringComparison.Ordinal)) {
            closingOffset = offset;
            break;
        }
    }

    if (closingOffset < 0) {
        return false;
    }

    var childBlocks = closingOffset > 1
        ? context.ParseNestedBlocks(1, closingOffset - 1)
        : Array.Empty<IMarkdownBlock>();
    var blockSourceSpan = context.CreateLineSpan(0, closingOffset + 1);
    result = new MarkdownBlockParseResult(
        new PanelBlock(title, titleInlines, childBlocks, blockSourceSpan, titleSourceSpan),
        closingOffset + 1);
    return true;
}
```

Key pieces:

- `MarkdownBlockParserContext`
  exposes the current line, surrounding source lines, reader options, shared reader state, and the in-progress document
- `ParseNestedBlocks(...)`
  lets custom block syntax reuse the core parser for nested markdown while preserving source spans
- `CreateLineSpan(...)` and `CreateSourceSpan(...)`
  let custom parsers assign block-level and token-level source spans without manually calculating absolute line offsets
- `ParseInlineText(...)`
  parses a source-line slice into an `InlineSequence` while preserving source spans for inline syntax inside custom block metadata such as titles
- `MarkdownBlockParseResult`
  returns the blocks produced by the parser plus the number of consumed source lines
- `IChildMarkdownBlockContainer`
  lets external custom blocks expose nested child blocks so traversal, rewriters, source-span binding, and syntax-tree generation can descend into them

## Source Spans and AST Notes

- Inline source spans are assigned by the reader when your inline parser returns a node through `MarkdownInlineParseResult`.
- Block source spans are assigned when the block is part of the parsed document and its syntax node `AssociatedObject` points back to the block.
- Custom block parsers can use `MarkdownBlockParserContext.CreateLineSpan(...)`, `CreateSourceSpan(...)`, and `ParseInlineText(...)` when they need source-aware child syntax such as a custom title, label, or summary token.
- Use `customKind` on `MarkdownSyntaxNode` for extension-specific AST identity without forcing enum changes in `MarkdownSyntaxKind`.

Recommended practice:

- keep `Kind = MarkdownSyntaxKind.Unknown` for extension-owned nodes unless the node truly matches an existing core syntax kind
- use a stable `CustomKind` string such as `vendor-chart`, `double-brace`, or `my-company.alert`

## Choosing Between Extension Types

- Use `MarkdownBlockParserExtension` when the syntax is block-structured and does not naturally fit fenced code.
- Use `MarkdownFencedBlockExtension` when a fenced language token is the right contract boundary.
- Use `MarkdownInlineParserExtension` for local token syntax inside paragraphs/headings/list items.
- Use `MarkdownInlineTransformExtension` for inline AST normalization that should run after token recognition and before document transforms.
- Use `IMarkdownDocumentTransform` for AST upgrades that should happen after parsing, not during token recognition.

## Current Limits

The extension surface is much stronger than before, but a few things are still intentionally limited:

- `MarkdownSyntaxKind` remains a fixed enum, so extension node identity should flow through `CustomKind`
- block and inline syntax-kind render overrides use the final syntax node for the semantic object being rendered; built-in nested containers route child blocks through the active dispatcher, and custom contextual containers should call `RenderBlock(...)` on the render/write context for the same behavior
- full lossless token/trivia extension points are not available yet; syntax-kind renderers can read captured source slices when token/source spans are present and original trivia was preserved

## Suggested Pattern For Real Packages

For a production extension package, keep code organized like this:

- `Reader`
  registration helpers and parser delegates
- `Blocks` / `Inlines`
  semantic nodes
- `Rendering`
  HTML helper methods or shared rendering utilities
- `Docs`
  one small README that shows registration and expected AST shape

The important part is to keep your semantic node type as the center. Parsing, AST shape, and rendering should all flow from that one type instead of from disconnected string-processing helpers.
