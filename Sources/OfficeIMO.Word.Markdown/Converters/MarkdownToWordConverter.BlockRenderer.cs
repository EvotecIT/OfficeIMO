using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Drawing;
using Omd = OfficeIMO.Markdown;

namespace OfficeIMO.Word.Markdown {
    internal partial class MarkdownToWordConverter {
        private sealed class BlockRenderer : Omd.MarkdownVisitor {
            private readonly MarkdownToWordConverter _converter;
            private readonly IWordBlockRenderHost _host;
            private readonly MarkdownWordExportOptions _options;
            private readonly WordDocument _document;
            private readonly int _listLevel;
            private readonly int _quoteDepth;
            // Block quotes enclosing this content. Details blocks add layout depth but no quote; null means every
            // level of the depth a caller passed in is a quote.
            private readonly int? _quoteLevels;
            private readonly double _pageContentWidthPixels;
            private readonly Omd.MarkdownColumnAlignment _alignment;

            public BlockRenderer(
                MarkdownToWordConverter converter,
                IWordBlockRenderHost host,
                MarkdownWordExportOptions options,
                WordDocument document,
                int listLevel,
                int quoteDepth,
                double pageContentWidthPixels,
                Omd.MarkdownColumnAlignment alignment,
                int? quoteLevels = null) {
                _converter = converter ?? throw new ArgumentNullException(nameof(converter));
                _host = host ?? throw new ArgumentNullException(nameof(host));
                _options = options ?? throw new ArgumentNullException(nameof(options));
                _document = document ?? throw new ArgumentNullException(nameof(document));
                _listLevel = listLevel;
                _quoteDepth = quoteDepth;
                _pageContentWidthPixels = pageContentWidthPixels;
                _alignment = alignment;
                _quoteLevels = quoteLevels;
            }

            private int QuoteLevels => _quoteLevels ?? _quoteDepth;

            public void Render(Omd.IMarkdownBlock block) {
                if (block == null) {
                    return;
                }

                _converter.EnterBlockRender(_options);
                try {
                    if (block is Omd.MarkdownObject markdownObject) {
                        Visit(markdownObject);
                    } else {
                        RenderFallback(block);
                    }
                } finally {
                    _converter.ExitBlockRender();
                }
            }

            private void RenderNested(
                Omd.IMarkdownBlock block,
                int? listLevel = null,
                int? quoteDepth = null,
                double? pageContentWidthPixels = null,
                Omd.MarkdownColumnAlignment? alignment = null,
                int? quoteLevels = null) {
                new BlockRenderer(
                    _converter,
                    _host,
                    _options,
                    _document,
                    listLevel ?? _listLevel,
                    quoteDepth ?? _quoteDepth,
                    pageContentWidthPixels ?? _pageContentWidthPixels,
                    alignment ?? _alignment,
                    quoteLevels ?? _quoteLevels)
                    .Render(block);
            }

            private void RenderFallback(Omd.IMarkdownBlock block) {
                var fallback = _host.CreateParagraph();
                ApplyBlockParagraphFormatting(fallback, _quoteDepth, _alignment, _options);
                AddContextText(fallback, block.RenderMarkdown(), _options);
                ApplyBodyTextTheme(fallback, _options);
            }

            protected override void VisitBlock(Omd.MarkdownBlock block) {
                if (block is Omd.MathBlock math) {
                    RenderDisplayMath(math.Content, caption: null, language: "math");
                    return;
                }

                if (block is Omd.IMarkdownBlock markdownBlock) {
                    RenderFallback(markdownBlock);
                }
            }

            protected override void VisitHeadingBlock(Omd.HeadingBlock block) {
                var headingParagraph = _host.CreateParagraph();
                bool nativeTheme = ResolveTheme(_options)?.SourceTheme != null;
                ResolveBlockParagraphStyle(headingParagraph, block.Level, _listLevel, QuoteLevels, _options);
                ApplyBlockParagraphFormatting(headingParagraph, _quoteDepth, _alignment, _options);
                ProcessInlinesOmd(block.Inlines, headingParagraph, _options, _document, _converter._currentFootnotes, _pageContentWidthPixels, _listLevel, _quoteDepth);
                if (!nativeTheme) headingParagraph.Style = WordHeadingStyleMapper.GetHeadingStyleForLevel(block.Level);
                ApplyHeadingTheme(headingParagraph, _options);
                string? bookmark = _converter.ResolveHeadingBookmark(block, _options);
                if (bookmark != null) {
                    WrapParagraphInBookmark(headingParagraph, bookmark);
                }
            }

            protected override void VisitParagraphBlock(Omd.ParagraphBlock block) {
                var paragraph = _host.CreateParagraph();
                ResolveBlockParagraphStyle(paragraph, headingLevel: null, _listLevel, QuoteLevels, _options);
                ApplyBlockParagraphFormatting(paragraph, _quoteDepth, _alignment, _options);
                ProcessInlinesOmd(block.Inlines, paragraph, _options, _document, _converter._currentFootnotes, _pageContentWidthPixels, _listLevel, _quoteDepth);
            }

            protected override void VisitImageBlock(Omd.ImageBlock block) {
                var paragraph = _host.CreateParagraph();
                ApplyBlockParagraphFormatting(paragraph, _quoteDepth, _alignment, _options);
                RenderMarkdownImageIntoParagraph(
                    paragraph,
                    block.Path ?? string.Empty,
                    block.Alt,
                    block.Width,
                    block.Height,
                    _options,
                    _pageContentWidthPixels,
                    _listLevel,
                    _quoteDepth,
                    "block");

                if (!string.IsNullOrWhiteSpace(block.Caption)) {
                    var captionParagraph = _host.CreateParagraph();
                    ApplyBlockParagraphFormatting(captionParagraph, _quoteDepth, _alignment, _options);
                    AddContextText(captionParagraph, block.Caption!, _options);
                    ApplyBodyTextTheme(captionParagraph, _options);
                }
            }

            protected override void VisitCodeBlock(Omd.CodeBlock block) {
                var codeParagraph = _host.CreateParagraph();
                ApplyCodeBlockParagraphFormatting(codeParagraph);
                AddCodeText(codeParagraph, block.Content, block.Language, _options);
                ApplyCodeTheme(codeParagraph, _options);
                if (!string.IsNullOrWhiteSpace(block.Caption)) {
                    var captionParagraph = _host.CreateParagraph();
                    ApplyCodeBlockParagraphFormatting(captionParagraph);
                    AddContextText(captionParagraph, block.Caption!, _options);
                    ApplyBodyTextTheme(captionParagraph, _options);
                }
            }

            protected override void VisitSemanticFencedBlock(Omd.SemanticFencedBlock block) {
                if (TryRenderWordPageBreakSemanticBlock(block, _host, _quoteDepth, _alignment, _options)) {
                    return;
                }

                if (_converter.TryRenderWordHeaderFooterSemanticBlock(block, _host, _options, _document, _pageContentWidthPixels)) {
                    return;
                }

                if (IsMathSemanticBlock(block)) {
                    RenderDisplayMath(block.Content, block.Caption, block.Language);
                    return;
                }

                RenderCodePanel(block.Content, block.Language, block.Caption);
            }

            private void RenderDisplayMath(string tex, string? caption, string language) {
                var mathParagraph = _host.CreateParagraph();
                ApplyBlockParagraphFormatting(mathParagraph, _quoteDepth, _alignment, _options);
                if (!TryAddEquation(mathParagraph, tex, display: true, _options)) {
                    mathParagraph.Remove();
                    RenderCodePanel(tex, language, caption);
                    return;
                }

                if (!string.IsNullOrWhiteSpace(caption)) {
                    var captionParagraph = _host.CreateParagraph();
                    ApplyBlockParagraphFormatting(captionParagraph, _quoteDepth, _alignment, _options);
                    AddContextText(captionParagraph, caption!, _options);
                    ApplyBodyTextTheme(captionParagraph, _options);
                }
            }

            private void RenderCodePanel(string content, string language, string? caption) {
                var paragraph = _host.CreateParagraph();
                ApplyCodeBlockParagraphFormatting(paragraph);
                AddCodeText(paragraph, content, language, _options);
                ApplyCodeTheme(paragraph, _options);
                if (!string.IsNullOrWhiteSpace(caption)) {
                    var captionParagraph = _host.CreateParagraph();
                    ApplyCodeBlockParagraphFormatting(captionParagraph);
                    AddContextText(captionParagraph, caption!, _options);
                    ApplyBodyTextTheme(captionParagraph, _options);
                }
            }

            private void ApplyCodeBlockParagraphFormatting(WordParagraph paragraph) {
                ApplyBlockParagraphFormatting(paragraph, _quoteDepth, _alignment, _options);
                if (_listLevel > 0) {
                    int baseIndent = _document.GetEffectiveIndentationBeforeTwips(paragraph);
                    paragraph.IndentationBefore = OfficeLength.Points((baseIndent + _listLevel * IndentTwipsPerLevel) / 20D);
                }
            }

            protected override void VisitTableBlock(Omd.TableBlock block) =>
                _converter.RenderSharedTableBlockOmd(block, _host, _options, _document, _pageContentWidthPixels);

            protected override void VisitUnorderedListBlock(Omd.UnorderedListBlock block) =>
                RenderListBlock(Omd.MarkdownListExtensions.AsReadOnlyList(block.Items), WordListStyle.Bulleted, startNumber: null);

            protected override void VisitOrderedListBlock(Omd.OrderedListBlock block) =>
                RenderListBlock(Omd.MarkdownListExtensions.AsReadOnlyList(block.Items), WordListStyle.Numbered, block.Start);

            protected override void VisitTocBlock(Omd.TocBlock block) {
                if (block.Scope != Omd.MarkdownTocScope.Document) {
                    RenderTocFallback(block);
                    return;
                }

                int minLevel = NormalizeTocLevel(block.MinLevel, Omd.MarkdownTocOptions.DefaultMinLevel);
                int maxLevel = NormalizeTocLevel(block.MaxLevel, Omd.MarkdownTocOptions.DefaultMaxLevel);
                if (block.RequireTopLevel && minLevel > Omd.MarkdownTocOptions.DefaultMinLevel) {
                    minLevel = Omd.MarkdownTocOptions.DefaultMinLevel;
                }

                if (maxLevel < minLevel) {
                    maxLevel = minLevel;
                }

                string? title = block.IncludeTitle && !string.IsNullOrWhiteSpace(block.Title)
                    ? block.Title.Trim()
                    : null;

                if (_host.TryAddTableOfContents(minLevel, maxLevel, title)) {
                    return;
                }

                RenderTocFallback(block);
            }

            private void RenderTocFallback(Omd.TocBlock block) {
                RenderTocFallbackTitle(block);

                if (block.Entries.Count == 0) {
                    return;
                }

                var list = _host.CreateList(block.Ordered ? WordListStyle.Numbered : WordListStyle.Bulleted);
                int baseLevel = block.NormalizeLevels ? block.Entries.Min(entry => entry.Level) : 1;
                foreach (var entry in block.Entries) {
                    if (string.IsNullOrWhiteSpace(entry.Text)) {
                        continue;
                    }

                    int effectiveLevel = Math.Max(0, _listLevel + entry.Level - baseLevel);
                    var paragraph = list.AddItem((string?)null, effectiveLevel);
                    ApplyBlockParagraphFormatting(paragraph, _quoteDepth, _alignment, _options);
                    string? entryBookmark = string.IsNullOrWhiteSpace(entry.Anchor)
                        ? null
                        : ResolveInternalLinkBookmark("#" + entry.Anchor.TrimStart('#'), _options);
                    if (entryBookmark != null) {
                        WordParagraph link = paragraph.AddBookmarkLink(entry.Text, entryBookmark, new WordHyperlinkOptions { ApplyStyle = true }).Paragraph;
                        InlineFormatState format = ResolveNativeTextContext(paragraph, _options);
                        if (format.NativeDefaults.Exists) ApplyHyperlinkFormattingOmd(link, format, ResolveDefaultFontFamily(_options), _options);
                    } else {
                        AddContextText(paragraph, entry.Text, _options);
                        ApplyBodyTextTheme(paragraph, _options);
                    }
                }

                _host.NotifyListRendered(list);
            }

            private void RenderTocFallbackTitle(Omd.TocBlock block) {
                if (!block.IncludeTitle || block.TitleHeadingAlreadyRendered || string.IsNullOrWhiteSpace(block.Title)) {
                    return;
                }

                var headingParagraph = _host.CreateParagraph();
                int headingLevel = NormalizeTocTitleLevel(block.TitleLevel);
                bool nativeTheme = ResolveTheme(_options)?.SourceTheme != null;
                ResolveBlockParagraphStyle(headingParagraph, headingLevel, _listLevel, QuoteLevels, _options);
                ApplyBlockParagraphFormatting(headingParagraph, _quoteDepth, _alignment, _options);
                AddContextText(headingParagraph, block.Title.Trim(), _options);
                if (!nativeTheme) headingParagraph.Style = WordHeadingStyleMapper.GetHeadingStyleForLevel(headingLevel);
                ApplyHeadingTheme(headingParagraph, _options);
            }

            protected override void VisitTocMarkerBlock(Omd.TocMarkerBlock block) {
                int minLevel = NormalizeTocLevel(block.MinLevel, Omd.MarkdownTocOptions.DefaultMinLevel);
                int maxLevel = NormalizeTocLevel(block.MaxLevel, Omd.MarkdownTocOptions.DefaultMaxLevel);
                if (maxLevel < minLevel) {
                    maxLevel = minLevel;
                }

                string? title = block.IncludeTitle && !string.IsNullOrWhiteSpace(block.Title)
                    ? block.Title.Trim()
                    : null;

                if (!_host.TryAddTableOfContents(minLevel, maxLevel, title)) {
                    RenderFallback(block);
                }
            }

            protected override void VisitHtmlCommentBlock(Omd.HtmlCommentBlock block) {
                if (_host.SupportsHtmlInsertion) {
                    _host.InsertHtml(block.Comment);
                }
            }

            protected override void VisitHtmlRawBlock(Omd.HtmlRawBlock block) {
                if (_host.SupportsHtmlInsertion) {
                    _host.InsertHtml(block.Html);
                } else if (_converter.TryRenderHtmlFallbackViaMarkdownAst(block.Html, _host, _options, _document, _quoteDepth, _pageContentWidthPixels, _alignment)) {
                    return;
                } else {
                    var htmlParagraph = _host.CreateParagraph();
                    ApplyBlockParagraphFormatting(htmlParagraph, _quoteDepth, _alignment, _options);
                    AddContextText(htmlParagraph, ((Omd.IMarkdownBlock)block).RenderMarkdown(), _options);
                    _options.DiagnosticSink?.Invoke(new WordMarkdownConversionDiagnostic(
                        OfficeDiagnosticCodes.HtmlBlockAsText,
                        "Raw HTML was retained as literal text because no HTML renderer was configured.",
                        OfficeConversionLossKind.Approximation));
                    ApplyBodyTextTheme(htmlParagraph, _options);
                }
            }

            protected override void VisitHorizontalRuleBlock(Omd.HorizontalRuleBlock block) {
                if (_host.SupportsHorizontalRule) {
                    _host.InsertHorizontalRule();
                } else {
                    var ruleParagraph = _host.CreateParagraph();
                    ApplyBlockParagraphFormatting(ruleParagraph, _quoteDepth, _alignment, _options);
                    AddContextText(ruleParagraph, "---", _options);
                    ApplyBodyTextTheme(ruleParagraph, _options);
                }
            }

            protected override void VisitDefinitionListBlock(Omd.DefinitionListBlock block) {
                foreach (var entry in block.Entries) {
                    if (entry == null) {
                        continue;
                    }

                    if (string.IsNullOrWhiteSpace(entry.TermMarkdown) && entry.DefinitionBlocks.Count == 0) {
                        continue;
                    }

                    _converter.RenderSharedDefinitionListEntryOmd(entry, _host, _options, _document, _quoteDepth, _pageContentWidthPixels, _alignment);
                }
            }

            protected override void VisitQuoteBlock(Omd.QuoteBlock block) {
                foreach (var child in block.ChildBlocks) {
                    RenderNested(child, quoteDepth: _quoteDepth + 1, quoteLevels: QuoteLevels + 1);
                }
            }

            protected override void VisitCalloutBlock(Omd.CalloutBlock block) =>
                _converter.RenderSharedCalloutBlockOmd(block, _host, _options, _document, _quoteDepth, _pageContentWidthPixels, _alignment);

            protected override void VisitFootnoteDefinitionBlock(Omd.FootnoteDefinitionBlock block) { }

            protected override void VisitDetailsBlock(Omd.DetailsBlock block) {
                if (block.Summary != null) {
                    var summaryParagraph = _host.CreateParagraph();
                    ApplyBlockParagraphFormatting(summaryParagraph, _quoteDepth, _alignment, _options);
                    ProcessInlinesOmd(block.Summary.Inlines, summaryParagraph, _options, _document, _converter._currentFootnotes, _pageContentWidthPixels, _listLevel, _quoteDepth);
                    foreach (var run in summaryParagraph.GetRuns()) {
                        run.Bold();
                    }
                }

                foreach (var child in block.ChildBlocks) {
                    RenderNested(child, quoteDepth: _quoteDepth + 1, quoteLevels: QuoteLevels);
                }
            }

            protected override void VisitSummaryBlock(Omd.SummaryBlock block) {
                var summaryParagraph = _host.CreateParagraph();
                ApplyBlockParagraphFormatting(summaryParagraph, _quoteDepth, _alignment, _options);
                ProcessInlinesOmd(block.Inlines, summaryParagraph, _options, _document, _converter._currentFootnotes, _pageContentWidthPixels, _listLevel, _quoteDepth);
                foreach (var run in summaryParagraph.GetRuns()) {
                    run.Bold();
                }
            }

            protected override void VisitFrontMatterBlock(Omd.FrontMatterBlock block) {
                if (!(_options.IncludeFrontMatter ?? !_options.IntoExistingContent)) {
                    return;
                }

                var lines = block.Render().Replace("\r", string.Empty).Split('\n');
                var monoFont = WordFontResolver.Resolve("monospace") ?? "Consolas";

                for (int i = 0; i < lines.Length; i++) {
                    var paragraph = _host.CreateParagraph();
                    ApplyBlockParagraphFormatting(paragraph, _quoteDepth, _alignment, _options);
                    WordParagraph run = AddContextText(paragraph, lines[i], _options);
                    WordXmlEdits.RemoveChild(run.ScopedRunPropertiesNode(), "rFonts");
                    run.FontFamily(monoFont);
                    ApplyCodeTheme(paragraph, _options);
                }
            }

            /// <summary>Surrounds the paragraph content with a bookmark, as Word does for heading targets.</summary>
            private static void WrapParagraphInBookmark(WordParagraph paragraph, string name) {
                OfficeXmlNode element = paragraph.Node();
                string id = paragraph._document.GetNextBookmarkId().ToString(System.Globalization.CultureInfo.InvariantCulture);
                OfficeXmlNode start = element.CreateElement(WordXml.W, "bookmarkStart");
                start.SetAttribute(WordXml.W, "name", name);
                start.SetAttribute(WordXml.W, "id", id);
                OfficeXmlNode properties = element.WChild("pPr");
                if (properties.Exists) {
                    properties.InsertAfterSelf(start);
                } else {
                    element.InsertBefore(start, element.FirstChild);
                }

                OfficeXmlNode end = element.CreateElement(WordXml.W, "bookmarkEnd");
                end.SetAttribute(WordXml.W, "id", id);
                element.Append(end);
            }

            private static int NormalizeTocLevel(int level, int fallback) {
                int normalized = level <= 0 ? fallback : level;
                if (normalized < 1) {
                    return 1;
                }

                return normalized > 9 ? 9 : normalized;
            }

            private static int NormalizeTocTitleLevel(int level) {
                if (level < 1) {
                    return Omd.MarkdownTocOptions.DefaultTitleLevel;
                }

                return level > 6 ? 6 : level;
            }

            private void RenderListBlock(IReadOnlyList<Omd.ListItem> items, WordListStyle style, int? startNumber) {
                var list = _host.CreateList(style);
                if (startNumber.HasValue && startNumber.Value != 1) {
                    list.StartNumberingValue(startNumber.Value, _listLevel);
                }

                foreach (var item in items) {
                    var effectiveLevel = _listLevel + item.Level;
                    var firstParagraph = true;
                    var blockChildren = item.ChildBlocks;

                    for (int i = 0; i < blockChildren.Count; i++) {
                        if (blockChildren[i] is Omd.ParagraphBlock paragraph) {
                            var listItemParagraph = list.AddItem((string?)null, effectiveLevel);
                            if (firstParagraph && item.IsTask) {
                                listItemParagraph.AddCheckBox(item.Checked);
                            }

                            ApplyBlockParagraphFormatting(listItemParagraph, _quoteDepth, _alignment, _options);
                            ProcessInlinesOmd(paragraph.Inlines, listItemParagraph, _options, _document, _converter._currentFootnotes, _pageContentWidthPixels, effectiveLevel + 1, _quoteDepth);
                            firstParagraph = false;
                            continue;
                        }

                        RenderNested(blockChildren[i], listLevel: effectiveLevel + 1);
                    }
                }

                _host.NotifyListRendered(list);
            }
        }
    }
}
