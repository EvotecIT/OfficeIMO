using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.Markdown;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Markdown {
        [Fact]
        public void MarkdownToWord_ConvertsVariousElements() {
            string imagePath = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "..", "Assets", "OfficeIMO.png"));
            string md = $@"# Heading 1

Paragraph with **bold** and *italic* and [link](https://example.com).

- Item 1
- Item 2

```c
code
```

|A|B|
|-|-|
|1|2|

> Quote line

---

![Alt]({imagePath})
";
            var doc = OfficeIMO.Markdown.MarkdownDocument.Parse(md).ToWord(new MarkdownWordExportOptions { FontFamily = "Calibri" });

            Assert.Equal(WordParagraphStyle.Heading1, doc.Paragraphs[0].Style);
            var quoteParagraph = doc.Paragraphs.First(p => p.Text.Contains("Quote line"));
            Assert.True(checked((int?)(quoteParagraph.IndentStart?.ToTwips())) > 0);

            var codeParagraph = doc.Paragraphs.First(p => p.Text.Contains("code"));
            // Code blocks use a real paragraph style that records the fence language.
            Assert.Equal("CodeLang_c", codeParagraph.StyleId);

            using MemoryStream ms = new();
            doc.Save(ms);
            ms.Position = 0;
            using WordprocessingDocument docx = WordprocessingDocument.Open(ms, false);
            var body = docx.MainDocumentPart!.Document!.Body!;

            var codeRun = body.Descendants<Run>().First(r => r.InnerText.Contains("code"));
            Assert.Equal(WordFontResolver.Resolve("monospace"), codeRun.RunProperties!.RunFonts!.Ascii);
        }

        [Fact]
        public void Markdown_BlockQuote_Nesting_RoundTrip() {
            string md = @"> Level 1\n> > Level 2";
            var doc = OfficeIMO.Markdown.MarkdownDocument.Parse(md).ToWord();

            string markdown = doc.ToMarkdown().ToMarkdown();
            Assert.Contains("> Level 1", markdown);
            Assert.Contains("> > Level 2", markdown);
        }

        [Fact]
        public void MarkdownToWord_Renders_DetailsBlock_As_Structured_Paragraphs() {
            const string md = """
                <details open>
                <summary>More info</summary>

                Hidden text
                </details>
                """;

            using var doc = OfficeIMO.Markdown.MarkdownDocument.Parse(md).ToWord(new MarkdownWordExportOptions());

            var summaryIndex = doc.Paragraphs.ToList().FindIndex(p => string.Equals(p.Text.Trim(), "More info", StringComparison.Ordinal));
            var bodyIndex = doc.Paragraphs.ToList().FindIndex(p => string.Equals(p.Text.Trim(), "Hidden text", StringComparison.Ordinal));
            Assert.True(summaryIndex >= 0);
            Assert.True(bodyIndex >= 0);

            var summaryParagraph = doc.Paragraphs[summaryIndex];
            Assert.Contains(summaryParagraph.GetRuns(), run => run.Bold);
            Assert.True(bodyIndex > summaryIndex);
        }

        [Fact]
        public void MarkdownToWord_Renders_FrontMatter_Header_Before_Body() {
            const string md = """
                ---
                title: Sample
                tags: [docs, ast]
                ---

                Body text
                """;

            using var doc = OfficeIMO.Markdown.MarkdownDocument.Parse(md).ToWord(new MarkdownWordExportOptions());

            var paragraphs = doc.Paragraphs
                .Select(p => p.Text.Trim())
                .Where(text => !string.IsNullOrWhiteSpace(text))
                .ToList();

            Assert.True(paragraphs.Count >= 5);
            Assert.Equal("---", paragraphs[0]);
            Assert.Equal("title: Sample", paragraphs[1]);
            Assert.Equal("tags: [docs, ast]", paragraphs[2]);
            Assert.Equal("---", paragraphs[3]);
            Assert.Contains("Body text", paragraphs);
        }

        [Fact]
        public void MarkdownToWord_Renders_Toc_Marker_As_Native_Word_TableOfContents() {
            const string markdown = """
                [TOC min=2 max=4 title="Contents"]

                # Report

                ## Region

                ### Pipeline
                """;

            using var document = OfficeIMO.Markdown.MarkdownDocument.Parse(markdown).ToWord(new MarkdownWordExportOptions());

            Assert.NotNull(document.TableOfContents);
            Assert.Equal(2, document.TableOfContents!.MinLevel);
            Assert.Equal(4, document.TableOfContents.MaxLevel);
            Assert.Equal("Contents", document.TableOfContents.Text);
            Assert.True(document.Settings.UpdateFieldsOnOpen);
        }

        [Fact]
        public void MarkdownToWord_Renders_Titleless_Toc_Marker_Without_Default_Word_Title() {
            const string markdown = """
                [TOC min=2 max=4]

                # Report

                ## Region
                """;

            using var document = OfficeIMO.Markdown.MarkdownDocument.Parse(markdown).ToWord(new MarkdownWordExportOptions());

            Assert.NotNull(document.TableOfContents);
            Assert.Equal(2, document.TableOfContents!.MinLevel);
            Assert.Equal(4, document.TableOfContents.MaxLevel);
            Assert.Equal(string.Empty, document.TableOfContents.Text);
        }

        [Fact]
        public void TocMarkerBlock_Renders_Word_Toc_Levels_Above_Markdown_Heading_Six() {
            var marker = new OfficeIMO.Markdown.TocMarkerBlock {
                MinLevel = 7,
                MaxLevel = 9,
                IncludeTitle = true,
                Title = "Deep contents",
                TitleLevel = 9
            };

            string markdown = ((OfficeIMO.Markdown.IMarkdownBlock)marker).RenderMarkdown();

            Assert.Equal("[TOC min=7 max=9 title=\"Deep contents\" titleLevel=6]", markdown);
        }

        [Fact]
        public void MarkdownToWord_Preserves_Toc_Marker_Levels_Above_Markdown_Heading_Six() {
            const string markdown = """
                [TOC min=7 max=9]

                ####### Deep region
                """;

            using var document = OfficeIMO.Markdown.MarkdownDocument.Parse(markdown).ToWord(new MarkdownWordExportOptions());

            Assert.NotNull(document.TableOfContents);
            Assert.Equal(7, document.TableOfContents!.MinLevel);
            Assert.Equal(9, document.TableOfContents.MaxLevel);
        }

        [Fact]
        public void TocMarkerBlock_RoundTrips_Escaped_Title_Attributes() {
            const string title = "A \"quoted\" \\ title";
            var marker = new OfficeIMO.Markdown.TocMarkerBlock {
                MinLevel = 2,
                MaxLevel = 4,
                IncludeTitle = true,
                Title = title
            };

            string markdown = ((OfficeIMO.Markdown.IMarkdownBlock)marker).RenderMarkdown();

            using var document = OfficeIMO.Markdown.MarkdownDocument.Parse(markdown).ToWord(new MarkdownWordExportOptions());

            Assert.Contains("title=\"A \\\"quoted\\\" \\\\ title\"", markdown, StringComparison.Ordinal);
            Assert.NotNull(document.TableOfContents);
            Assert.Equal(title, document.TableOfContents!.Text);
        }

        [Fact]
        public void TocMarkerBlock_ToHtmlFragment_Generates_Toc_From_Typed_Ast() {
            var markdown = OfficeIMO.Markdown.MarkdownDocument.Create();
            markdown.Add(new OfficeIMO.Markdown.TocMarkerBlock { MinLevel = 2, MaxLevel = 3, IncludeTitle = true, Title = "Contents" });
            markdown.AddHeading("Report", 1);
            markdown.AddHeading("Region", 2);
            markdown.AddHeading("Pipeline", 3);

            string html = markdown.ToHtml(new OfficeIMO.Markdown.MarkdownHtmlExportOptions
            {
                Style = OfficeHtmlStyle.Plain,
                DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
                ArticleClass = null
            });

            Assert.Contains("<h2>Contents</h2>", html, StringComparison.Ordinal);
            Assert.Contains("<a href=\"#region\">Region</a>", html, StringComparison.Ordinal);
            Assert.Contains("<a href=\"#pipeline\">Pipeline</a>", html, StringComparison.Ordinal);
            Assert.DoesNotContain("<a href=\"#report\">Report</a>", html, StringComparison.Ordinal);
        }

        [Fact]
        public void MarkdownToWord_Renders_TocBuilder_Title_Only_As_Native_Toc_Title() {
            var markdown = OfficeIMO.Markdown.MarkdownDocument.Create();
            markdown.AddHeading("Report", 1);
            markdown.AddTableOfContents(new OfficeIMO.Markdown.MarkdownTocOptions { IncludeTitle = true, Title = "Contents", MinLevel = 2, MaxLevel = 4, PlaceAtTop = true });
            markdown.AddHeading("Region", 2);

            using var document = markdown.ToWord();

            var body = WordPartXml.Body(document);
            int topLevelTitleParagraphs = body
                .Elements<Paragraph>()
                .Count(paragraph => string.Equals(paragraph.InnerText.Trim(), "Contents", StringComparison.Ordinal));

            Assert.NotNull(document.TableOfContents);
            Assert.Equal("Contents", document.TableOfContents!.Text);
            Assert.Equal(0, topLevelTitleParagraphs);
        }

        [Fact]
        public void MarkdownToWord_Renders_DocumentToc_RequireTopLevel_As_Native_Toc_From_LevelOne() {
            var markdown = OfficeIMO.Markdown.MarkdownDocument.Create();
            markdown.AddTableOfContents(new OfficeIMO.Markdown.MarkdownTocOptions { IncludeTitle = false, MinLevel = 2, MaxLevel = 4, PlaceAtTop = true });
            markdown.AddHeading("Report", 1);
            markdown.AddHeading("Region", 2);

            using var document = markdown.ToWord();

            Assert.NotNull(document.TableOfContents);
            Assert.Equal(1, document.TableOfContents!.MinLevel);
            Assert.Equal(4, document.TableOfContents.MaxLevel);
        }

        [Fact]
        public void MarkdownToWord_Renders_Typed_TocMarkerBlock_As_Native_Word_TableOfContents() {
            var markdown = OfficeIMO.Markdown.MarkdownDocument.Create();
            markdown.Add(new OfficeIMO.Markdown.TocMarkerBlock { MinLevel = 2, MaxLevel = 4, IncludeTitle = true, Title = "Contents" });
            markdown.AddHeading("Report", 1);
            markdown.AddHeading("Region", 2);

            using var document = markdown.ToWord();

            Assert.NotNull(document.TableOfContents);
            Assert.Equal(2, document.TableOfContents!.MinLevel);
            Assert.Equal(4, document.TableOfContents.MaxLevel);
            Assert.Equal("Contents", document.TableOfContents.Text);
        }

        [Fact]
        public void MarkdownToWord_Renders_Scoped_Toc_From_Realized_Entries() {
            var markdown = OfficeIMO.Markdown.MarkdownDocument.Create();
            markdown.AddHeading("Section", 1);
            markdown.AddTableOfContents(new OfficeIMO.Markdown.MarkdownTocOptions {
                IncludeTitle = true,
                Title = "Contents",
                Scope = OfficeIMO.Markdown.MarkdownTocScope.PreviousHeading,
                MinLevel = 2
            });
            markdown.AddHeading("Inside", 2);
            markdown.AddHeading("Other", 1);
            markdown.AddHeading("Outside", 2);

            using var document = markdown.ToWord();
            string text = string.Join("\n", document.Paragraphs.Select(paragraph => paragraph.Text));

            Assert.Null(document.TableOfContents);
            Assert.Contains("Contents", text, StringComparison.Ordinal);
            Assert.Contains("Inside", text, StringComparison.Ordinal);
            Assert.DoesNotContain("[Inside](#inside)", text, StringComparison.Ordinal);
            Assert.DoesNotContain("[Outside](#outside)", text, StringComparison.Ordinal);
            Assert.Contains(document.Hyperlinks, link => string.Equals(link.Anchor, "inside", StringComparison.Ordinal));
        }

        [Fact]
        public void MarkdownToWord_Renders_EmptyScopedToc_Without_NativeDocumentToc() {
            var markdown = OfficeIMO.Markdown.MarkdownDocument.Create();
            markdown.AddHeading("Empty Section", 1);
            markdown.AddTableOfContents(new OfficeIMO.Markdown.MarkdownTocOptions {
                IncludeTitle = false,
                Scope = OfficeIMO.Markdown.MarkdownTocScope.PreviousHeading,
                MinLevel = 2
            });
            markdown.AddHeading("Other", 1);
            markdown.AddHeading("Outside", 2);

            using var document = markdown.ToWord();
            string text = string.Join("\n", document.Paragraphs.Select(paragraph => paragraph.Text));

            Assert.Null(document.TableOfContents);
            Assert.DoesNotContain("[Outside](#outside)", text, StringComparison.Ordinal);
        }
    }
}
