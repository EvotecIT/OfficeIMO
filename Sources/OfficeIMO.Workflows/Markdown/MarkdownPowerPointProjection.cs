using OfficeIMO.Markdown;
using OfficeIMO.Markup;
using OfficeIMO.Markup.PowerPoint;
using OfficeIMO.Core.Internal;
using OfficeIMO.Html;
using OfficeIMO.Markdown.Html;
using System.Globalization;

namespace OfficeIMO.Workflows;

internal static partial class MarkdownPowerPointProjection {
    internal static OfficeMarkupDocument Build(MarkdownDocument source, MarkdownPowerPointExportOptions options,
        List<OfficeDiagnostic> findings, CancellationToken token) {
        var target = new OfficeMarkupDocument(OfficeMarkupProfile.Presentation);
        var current = new OfficeMarkupSlideBlock();
        bool HasContent() => current.Title != null || current.Blocks.Count > 0 || !string.IsNullOrEmpty(current.Notes);
        void Finish() { if (HasContent()) target.AddBlock(current); current = new OfficeMarkupSlideBlock(); }
        if (options.IncludeFrontMatter) {
            string? title = MarkdownFrontMatterText.Get(source, "title");
            string? subtitle = MarkdownFrontMatterText.Get(source, "subtitle");
            string? author = MarkdownFrontMatterText.Get(source, "author");
            var designValues = new Dictionary<string, object?>(StringComparer.Ordinal);
            if (title is { Length: > 0 }) { current.Title = title; designValues["title"] = title; }
            if (subtitle is { Length: > 0 }) current.AddBlock(new OfficeMarkupParagraphBlock(subtitle));
            if (author is { Length: > 0 }) { current.AddBlock(new OfficeMarkupParagraphBlock(author)); designValues["author"] = author; }
            if (designValues.Count > 0) target.FrontMatter = FrontMatterBlock.FromObject(designValues);
        }
        foreach (IMarkdownBlock block in source.Blocks) {
            token.ThrowIfCancellationRequested();
            if (block is FrontMatterBlock) continue;
            if (block is HorizontalRuleBlock && options.SlideBreak != MarkdownSlideBreak.Heading) { Finish(); continue; }
            if (block is HeadingBlock heading && heading.Level == options.TitleHeadingLevel) {
                if (options.SlideBreak != MarkdownSlideBreak.ThematicBreak && HasContent()) Finish();
                if (current.Title == null) {
                    InspectInlines(heading, null, findings, token, slideTitle: true);
                    current.Title = heading.Text;
                    continue;
                }
            }
            if (block is QuoteBlock quote && options.BlockquotesAsNotes) {
                InspectInlines(quote, null, findings, token, notes: true);
                string notes = quote.ChildBlocks.Count > 0 ? string.Join("\n\n", quote.ChildBlocks.Select(child => child.RenderMarkdown()))
                    : string.Join("\n", quote.Lines);
                current.Notes = string.IsNullOrEmpty(current.Notes) ? notes : current.Notes + "\n\n" + notes;
                continue;
            }
            MarkdownLoadOptions reading = options.ReaderOptions.Clone();
            var diagnostics = new List<OfficeMarkupDiagnostic>();
            MapVisibleBlocks(new[] { block }, current.BlockList, diagnostics, reading, findings, token);
            findings.AddRange(new OfficeMarkupConversionReport(diagnostics).Diagnostics);
        }
        Finish();
        return target;
    }

    private static void MapVisibleBlocks(IEnumerable<IMarkdownBlock> blocks, IList<OfficeMarkupBlock> target,
        IList<OfficeMarkupDiagnostic> diagnostics, MarkdownLoadOptions reading, List<OfficeDiagnostic> findings, CancellationToken token) {
        foreach (IMarkdownBlock block in blocks) {
            token.ThrowIfCancellationRequested();
            if (ExpandToSlideBlocks(block, findings) is { } content) {
                MapVisibleBlocks(content, target, diagnostics, reading, findings, token);
            } else {
                int start = target.Count;
                OfficeMarkupParser.MapMarkdownBlocks(new[] { block }, target, OfficeMarkupProfile.Presentation, diagnostics, reading,
                    nested => ExpandToSlideBlocks(nested, findings));
                if (block is MarkdownObject source && target.Count > start) InspectInlines(source, target[start], findings, token);
            }
        }
    }

    private static readonly HashSet<string> InvisibleTags = new(StringComparer.OrdinalIgnoreCase) { "!--", "script", "style", "template", "link", "meta" };
    private static readonly HashSet<string> EmbeddedTags = new(StringComparer.OrdinalIgnoreCase) { "video", "audio", "iframe", "object", "embed", "canvas" };
    private static readonly System.Text.RegularExpressions.Regex HiddenStyle = new("(^|;)\\s*display\\s*:\\s*none\\b",
        System.Text.RegularExpressions.RegexOptions.IgnoreCase | System.Text.RegularExpressions.RegexOptions.CultureInvariant);

    /// <summary>The headings, paragraphs, lists and tables that show the words of a block slides have no equivalent for.</summary>
    private static IReadOnlyList<IMarkdownBlock>? ExpandToSlideBlocks(IMarkdownBlock block, List<OfficeDiagnostic> findings) {
        switch (block) {
            case QuoteBlock quote:
                return quote.ChildBlocks.Count > 0 ? quote.ChildBlocks : [Paragraph(string.Join("\n", quote.Lines))];
            case CalloutBlock callout:
                // A title with links or other formatting keeps it, so that what slides cannot show is still reported.
                return [new ParagraphBlock(callout.TitleInlines.Nodes.Any(node => node is not MarkdownTextRun) ? callout.TitleInlines
                    : new InlineSequence().Bold(callout.Title.Length > 0 ? callout.Title
                        : CultureInfo.InvariantCulture.TextInfo.ToTitleCase(callout.Kind.ToLowerInvariant()))), .. callout.ChildBlocks];
            case FootnoteDefinitionBlock note:
                return [Paragraph(note.Label + "."), .. note.ChildBlocks];
            case CustomContainerBlock container:
                return container.ChildBlocks;
            case DetailsBlock details:
                return details.Summary == null ? details.ChildBlocks : [new ParagraphBlock(details.Summary.Inlines), .. details.ChildBlocks];
            case DefinitionListBlock definitions:
                return definitions.Groups.SelectMany(group => group.Terms.Select(term => (IMarkdownBlock)new ParagraphBlock(term))
                    .Concat(group.Definitions.SelectMany(definition => definition.ChildBlocks))).ToArray();
            case MathBlock math:
                return [Paragraph(math.Content)];
            case HtmlCommentBlock:
                return [];
            case HtmlRawBlock html:
                return ExpandHtml(html.Html, MarkdownHtmlUnknownTagHandling.Preserve, findings);
            default:
                return null;
        }

        static ParagraphBlock Paragraph(string text) => new(new InlineSequence().Text(text));
    }

    private static IReadOnlyList<IMarkdownBlock> ExpandHtml(string html, MarkdownHtmlUnknownTagHandling unknown, List<OfficeDiagnostic> findings) {
        HtmlConversionDocument visible = HtmlConversionDocument.Parse(html).Edit(document => {
            foreach (OfficeIMO.Html.Dom.HtmlElement hidden in document.QuerySelectorAll("[hidden], [popover], dialog:not([open]), [style*='display']")) {
                if (!hidden.HasAttribute("style") || hidden.HasAttribute("hidden") || HiddenStyle.IsMatch(hidden.GetAttribute("style")!)) hidden.Remove();
            }
        });
        var blocks = new List<IMarkdownBlock>();
        foreach (IMarkdownBlock block in visible.ToMarkdown(new HtmlMarkdownExportOptions {
            UnknownBlockHandling = unknown, OnReport = report => findings.AddRange(report.Diagnostics)
        }).Blocks) {
            if (block is not HtmlRawBlock left) {
                blocks.Add(block);
                continue;
            }
            string markup = left.Html.Trim();
            string tag = new(markup.Skip(1).TakeWhile(character => char.IsLetterOrDigit(character) || character is '-' or '!').ToArray());
            // Comments, scripts and the like never show anything.
            if (InvisibleTags.Contains(tag)) continue;
            // An element Markdown has no form for, such as a custom one, still shows the words inside it.
            if (unknown == MarkdownHtmlUnknownTagHandling.Preserve && !EmbeddedTags.Contains(tag)) {
                blocks.AddRange(ExpandHtml(markup, MarkdownHtmlUnknownTagHandling.Bypass, findings));
                continue;
            }
            findings.Add(new OfficeDiagnostic(OfficeDiagnosticCodes.SimplifiedBlock, OfficeDiagnosticSeverity.Warning,
                "HTML content that slides cannot hold, such as a video or an embedded page, is omitted.",
                markup.Length > 80 ? markup.Substring(0, 80) : markup, "Markdown", OfficeConversionLossKind.Omission));
        }
        return blocks;
    }

    // Markup text blocks have one style, not an inline-run model. Keep common formatting
    // on that style and diagnose semantics that the native plain-text projection discards.
    private static void InspectInlines(MarkdownObject source, OfficeMarkupBlock? target, List<OfficeDiagnostic> findings,
        CancellationToken token, bool notes = false, bool slideTitle = false) {
        var inspection = new InlineProjectionVisitor(findings, token, notes, source.GetType().Name);
        inspection.Visit(source);
        IDictionary<string, string>? attributes = target switch {
            OfficeMarkupParagraphBlock or OfficeMarkupHeadingBlock => target.AttributeMap,
            OfficeMarkupListBlock list when OfficeMarkupListTraversal.IsTextOnly(list) => list.AttributeMap,
            _ => null
        };
        InlineStyle preserved = attributes != null ? inspection.CommonStyle
            : slideTitle ? inspection.CommonStyle & InlineStyle.Bold : InlineStyle.None;
        if (attributes != null) {
            if (preserved.HasFlag(InlineStyle.Bold)) attributes["bold"] = "true";
            if (preserved.HasFlag(InlineStyle.Italic)) attributes["italic"] = "true";
            if (preserved.HasFlag(InlineStyle.Underline)) attributes["underline"] = "true";
            if (preserved.HasFlag(InlineStyle.Strikethrough)) attributes["strikethrough"] = "true";
            if (preserved.HasFlag(InlineStyle.Highlight)) attributes["highlight"] = "#FFFF00";
            if (preserved.HasFlag(InlineStyle.Superscript)) attributes["baseline"] = "superscript";
            if (preserved.HasFlag(InlineStyle.Subscript)) attributes["baseline"] = "subscript";
        }
        inspection.ReportStyleLoss(preserved);
    }

    [Flags]
    private enum InlineStyle { None = 0, Bold = 1, Italic = 2, Underline = 4, Strikethrough = 8, Highlight = 16, Superscript = 32, Subscript = 64 }

    private sealed class InlineProjectionVisitor(List<OfficeDiagnostic> findings, CancellationToken token, bool notes, string context) : MarkdownVisitor {
        private readonly List<(MarkdownInline Node, InlineStyle Style)> _styles = new();
        private InlineStyle _active;
        private bool _hasText;
        internal InlineStyle CommonStyle { get; private set; }

        protected override void VisitInline(MarkdownInline inline) {
            token.ThrowIfCancellationRequested();
            InlineStyle previous = _active;
            InlineStyle own = StyleOf(inline);
            if ((own & (InlineStyle.Superscript | InlineStyle.Subscript)) != 0)
                _active &= ~(InlineStyle.Superscript | InlineStyle.Subscript);
            _active |= own;
            if (own != InlineStyle.None) _styles.Add((inline, own));
            switch (inline) {
                case LinkInline link: ReportLink(link.Url); break;
                case ImageInline image: ReportImage(image.Src); break;
                case ImageLinkInline image: ReportImage(image.ImageUrl); ReportLink(image.Hyperlink); break;
                case CodeSpanInline: ReportSimplification(inline, "Inline code typography"); break;
                case HtmlRawInline: ReportSimplification(inline, "Raw inline HTML presentation"); break;
                case HtmlTagSequenceInline tag when own == InlineStyle.None:
                    ReportSimplification(inline, $"Inline HTML '{tag.TagName}' presentation"); break;
            }
            if (inline.ChildObjects.Count == 0 && inline is IPlainTextMarkdownInline text) {
                var plain = new System.Text.StringBuilder();
                text.AppendPlainText(plain);
                if (!string.IsNullOrWhiteSpace(plain.ToString())) {
                    CommonStyle = _hasText ? CommonStyle & _active : _active;
                    _hasText = true;
                }
            }
            base.VisitInline(inline);
            _active = previous;
        }

        internal void ReportStyleLoss(InlineStyle preserved) {
            foreach (var (node, style) in _styles) {
                InlineStyle lost = style & ~preserved;
                if (lost != InlineStyle.None) ReportSimplification(node, $"Inline {lost} formatting");
            }
        }

        private void ReportLink(string target) => findings.Add(new OfficeDiagnostic(
            notes ? OfficeDiagnosticCodes.SimplifiedBlock : OfficeDiagnosticCodes.ShapeHyperlinkOmitted,
            OfficeDiagnosticSeverity.Warning,
            notes ? $"Hyperlink '{target}' is retained as Markdown source in speaker notes, without an interactive link."
                : $"The hyperlink target '{target}' is omitted from {context}; its visible label is retained.",
            target, "Markdown", notes ? OfficeConversionLossKind.Approximation : OfficeConversionLossKind.Omission));

        private void ReportImage(string source) => findings.Add(new OfficeDiagnostic(
            OfficeDiagnosticCodes.SimplifiedBlock, OfficeDiagnosticSeverity.Warning,
            notes ? "Inline image markup is retained in speaker notes without rendering the image."
                : $"Inline image content is omitted from {context}; its alternate text is retained.",
            source, "Markdown", notes ? OfficeConversionLossKind.Approximation : OfficeConversionLossKind.Omission));

        private void ReportSimplification(MarkdownInline node, string feature) => findings.Add(new OfficeDiagnostic(
            OfficeDiagnosticCodes.SimplifiedBlock, OfficeDiagnosticSeverity.Warning,
            notes ? $"{feature} is retained as Markdown source in speaker notes instead of rendered inline formatting."
                : $"{feature} in {context} is flattened by the presentation's single-style text projection.",
            node.SourceSpan is { } span ? $"{context}:line {span.StartLine}" : context, "Markdown", OfficeConversionLossKind.Approximation));

        private static InlineStyle StyleOf(MarkdownInline inline) => inline switch {
            BoldInline or BoldSequenceInline => InlineStyle.Bold,
            ItalicInline or ItalicSequenceInline => InlineStyle.Italic,
            BoldItalicInline or BoldItalicSequenceInline => InlineStyle.Bold | InlineStyle.Italic,
            UnderlineInline or InsertedInline or InsertedSequenceInline => InlineStyle.Underline,
            StrikethroughInline or StrikethroughSequenceInline => InlineStyle.Strikethrough,
            HighlightInline or HighlightSequenceInline => InlineStyle.Highlight,
            SuperscriptInline or SuperscriptSequenceInline => InlineStyle.Superscript,
            SubscriptInline or SubscriptSequenceInline => InlineStyle.Subscript,
            HtmlTagSequenceInline tag => tag.TagName switch {
                "strong" or "b" => InlineStyle.Bold,
                "em" or "i" => InlineStyle.Italic,
                "u" or "ins" => InlineStyle.Underline,
                "s" or "del" or "strike" => InlineStyle.Strikethrough,
                "mark" => InlineStyle.Highlight,
                "sup" => InlineStyle.Superscript,
                "sub" => InlineStyle.Subscript,
                _ => InlineStyle.None
            },
            _ => InlineStyle.None
        };
    }

    internal static MarkupPowerPointExportOptions ExportOptions(MarkdownPowerPointExportOptions options, string root) {
        var output = new MarkupPowerPointExportOptions { BaseDirectory = root, IncludeImagesOutsideBaseDirectory = false,
            IncludeDataUriImages = options.ImageSources.IncludeDataUris, MaxDataUriImageBytes = options.ImageSources.MaxDataUriBytes,
            // Keep diagram source and native loss diagnostics without invoking an external renderer.
            MermaidDiagramsAsImages = false };
        if (options.SlideSize is { } size) {
            var (width, height) = size switch {
                OfficeIMO.PowerPoint.PowerPointSlideSizePreset.Screen4x3 => (10D, 7.5D),
                OfficeIMO.PowerPoint.PowerPointSlideSizePreset.Screen16x9 => (40D / 3D, 7.5D),
                OfficeIMO.PowerPoint.PowerPointSlideSizePreset.Screen16x10 => (10D, 6.25D),
                _ => throw new ArgumentOutOfRangeException(nameof(options.SlideSize))
            };
            output.SlideWidth = OfficeLength.Inches(width);
            output.SlideHeight = OfficeLength.Inches(height);
        }
        return output;
    }
}
