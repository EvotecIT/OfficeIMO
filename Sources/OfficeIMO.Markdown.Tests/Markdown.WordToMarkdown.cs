using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using M = DocumentFormat.OpenXml.Math;
using OfficeIMO.Markdown;
using OfficeIMO.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Word.Markdown;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Markdown {
        [Fact]
        public void WordToMarkdown_ConvertsElements() {
            using var doc = WordDocument.Create();
            doc.AddParagraph("Heading").Style = WordParagraphStyle.Heading1;

            var paragraph = doc.AddParagraph("This is ");
            paragraph.AddText("bold").Bold = true;
            paragraph.AddText(" and ");
            paragraph.AddText("italic").Italic = true;
            paragraph.AddText(" with ");
            paragraph.AddText("strike").Strikethrough = true;
            paragraph.AddText(" and ");
            paragraph.AddText("code").FontFamily(WordFontResolver.Resolve("monospace")!);

            var list = doc.AddList(WordListStyle.Bulleted);
            list.AddItem("Item 1");
            list.AddItem("Item 2");

            var linkParagraph = doc.AddParagraph("Visit ");
            linkParagraph.AddHyperlink("OfficeIMO", new Uri("https://example.com"));

            var table = doc.AddTable(2, 2);
            table.Rows[0].Cells[0].Paragraphs[0].Text = "H1";
            table.Rows[0].Cells[1].Paragraphs[0].Text = "H2";
            table.Rows[1].Cells[0].Paragraphs[0].Text = "C1";
            table.Rows[1].Cells[1].Paragraphs[0].Text = "C2";

            string imagePath = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "..", "Assets", "OfficeIMO.png"));
            doc.AddParagraph().AddImage(imagePath);

            string markdown = ((doc.ToMarkdown(new WordMarkdownExportOptions()).ToMarkdown()));

            Assert.Contains("# Heading", markdown);
            Assert.Contains("**bold**", markdown);
            Assert.Contains("*italic*", markdown);
            Assert.Contains("~~strike~~", markdown);
            Assert.Contains("`code`", markdown);
            Assert.Contains("- Item 1", markdown);
            Assert.Matches("\\[OfficeIMO\\]\\(https://example\\.com/?\\)", markdown);
            Assert.Contains("| H1 | H2 |", markdown);
            Assert.Contains("data:image/png;base64", markdown);
        }

        [Fact]
        public void WordToMarkdown_HandlesFootNotes() {
            using var doc = WordDocument.Create();
            doc.AddParagraph("Hello").AddFootnote("First note");
            doc.AddParagraph("World").AddFootnote("Second note");

            string markdown = ((doc.ToMarkdown(new WordMarkdownExportOptions()).ToMarkdown()));

            Assert.Contains("Hello[^1]", markdown);
            Assert.Contains("World[^2]", markdown);
            Assert.Contains("[^1]: First note", markdown);
            Assert.Contains("[^2]: Second note", markdown);
        }

        [Fact]
        public void WordToMarkdown_ExportsImagesToFiles() {
            using var doc = WordDocument.Create();
            string imagePath = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "..", "Assets", "OfficeIMO.png"));
            doc.AddParagraph().AddImage(imagePath);

            string tempDir = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString());
            Directory.CreateDirectory(tempDir);

            var options = new WordMarkdownExportOptions {
                ImageExportMode = OfficeImageExportMode.Files,
                ImageDirectory = tempDir
            };

            string markdown = ((doc.ToMarkdown(options).ToMarkdown()));

            string fileName = Path.GetFileName(imagePath);
            Assert.Contains($"![", markdown);
            Assert.Contains(fileName, markdown);
            Assert.True(File.Exists(Path.Combine(tempDir, fileName)));
        }

        [Fact]
        public void WordToMarkdown_ToMarkdownDocument_BuildsTypedAstDirectly() {
            using var doc = WordDocument.Create();
            var paragraph = doc.AddParagraph("Water");
            paragraph.AddText("2").Baseline(OfficeIMO.OfficeTextBaseline.Subscript);
            paragraph.AddText(" and ");
            paragraph.AddText("important").UnderlineStyle = OfficeIMO.OfficeTextDecorationStyle.Single;

            MarkdownDocument markdown = doc.ToMarkdown(new WordMarkdownExportOptions { IncludeUnderline = true });
            var block = Assert.IsType<ParagraphBlock>(Assert.Single(markdown.Blocks));

            Assert.Contains(block.Inlines.Nodes, inline => inline is HtmlTagSequenceInline tag && tag.TagName == "sub");
            Assert.Contains(block.Inlines.Nodes, inline => inline is HtmlTagSequenceInline tag && tag.TagName == "u");

            string renderedHtml = markdown.ToHtml(new MarkdownHtmlExportOptions { Style = OfficeHtmlStyle.Plain, DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None }, ArticleClass = null });
            Assert.Contains("<sub>2</sub>", renderedHtml, StringComparison.Ordinal);
            Assert.Contains("<u>important</u>", renderedHtml, StringComparison.Ordinal);
        }

        [Fact]
        public void WordToMarkdown_ToMarkdownDocument_Preserves_NonParagraph_Footnote_Blocks() {
            using var doc = WordDocument.Create();
            doc.AddParagraph("Body").AddFootnote("Console.WriteLine(1);");
            var footnoteParagraph = doc.Footnotes[0].Paragraphs![1];
            footnoteParagraph.StyleId("CodeLang_csharp");

            MarkdownDocument markdown = doc.ToMarkdown(new WordMarkdownExportOptions());
            var footnote = Assert.IsType<FootnoteDefinitionBlock>(Assert.Single(markdown.Blocks, block => block is FootnoteDefinitionBlock));
            var code = Assert.IsType<CodeBlock>(Assert.Single(footnote.ChildBlocks));

            Assert.Equal("csharp", code.Language);
            Assert.Equal("Console.WriteLine(1);", code.Content);
            Assert.Empty(footnote.ParagraphBlocks);

            string renderedHtml = markdown.ToHtml(new MarkdownHtmlExportOptions { Style = OfficeHtmlStyle.Plain, DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None }, ArticleClass = null });
            Assert.Contains("<li id=\"fn:1\"><pre><code class=\"language-csharp\">Console.WriteLine(1);", renderedHtml, StringComparison.Ordinal);
            Assert.Contains("<a class=\"footnote-backref\"", renderedHtml, StringComparison.Ordinal);
        }

        [Fact]
        public void WordToMarkdown_ToMarkdownDocument_Preserves_TableCell_Element_Order_And_Nested_Tables() {
            using var doc = WordDocument.Create();
            var outerTable = doc.AddTable(2, 1);
            outerTable.Rows[0].Cells[0].Paragraphs[0].Text = "Container";

            var bodyCell = outerTable.Rows[1].Cells[0];
            bodyCell.Paragraphs[0].Text = "Before nested";

            var nestedTable = bodyCell.AddTable(2, 1);
            nestedTable.Rows[0].Cells[0].Paragraphs[0].Text = "Inner Header";
            nestedTable.Rows[1].Cells[0].Paragraphs[0].Text = "Inner Value";
            bodyCell.Paragraphs[bodyCell.Paragraphs.Count - 1].Text = "After nested";

            MarkdownDocument markdown = doc.ToMarkdown(new WordMarkdownExportOptions());
            var table = Assert.IsType<TableBlock>(Assert.Single(markdown.Blocks));
            var markdownCell = Assert.Single(Assert.Single(table.RowCells));

            Assert.Collection(
                markdownCell.ChildBlocks,
                block => Assert.Equal("Before nested", Assert.IsType<ParagraphBlock>(block).Inlines.RenderMarkdown()),
                block => {
                    var innerTable = Assert.IsType<TableBlock>(block);
                    Assert.Equal("Inner Header", Assert.Single(innerTable.HeaderCells).Markdown);
                    Assert.Equal("Inner Value", Assert.Single(Assert.Single(innerTable.RowCells)).Markdown);
                },
                block => Assert.Equal("After nested", Assert.IsType<ParagraphBlock>(block).Inlines.RenderMarkdown()));
        }

        [Fact]
        public void WordToMarkdown_ExportsDirectAndStyleNumberedListsInsideTableCells() {
            using var source = WordDocument.Create();
            WordList steps = source.AddList(WordListStyle.Numbered);
            steps.AddItem("Body step");
            int numberId = steps.NumberId;
            using var doc = WordPackageFixture.Edit(source, package =>
                package.MainDocumentPart!.StyleDefinitionsPart!.Styles!.Append(new Style(
                    new StyleName { Val = "CellSteps" },
                    new StyleParagraphProperties(new NumberingProperties(
                        new NumberingLevelReference { Val = 0 }, new NumberingId { Val = numberId }))) {
                    Type = StyleValues.Paragraph, StyleId = "CellSteps"
                }));

            var table = doc.AddTable(2, 1);
            table.Rows[0].Cells[0].Paragraphs[0].Text = "Procedure";
            WordTableCell cell = table.Rows[1].Cells[0];
            cell.Paragraphs[0].Text = "Styled step";
            cell.Paragraphs[0].StyleId("CellSteps");
            cell.AddList(WordListStyle.Bulleted).AddItem("Direct bullet");

            MarkdownDocument markdown = doc.ToMarkdown(new WordMarkdownExportOptions());

            var tableBlock = Assert.IsType<TableBlock>(markdown.Blocks.Last());
            Assert.Collection(
                Assert.Single(Assert.Single(tableBlock.RowCells)).ChildBlocks,
                block => Assert.Equal("Styled step", Assert.Single(Assert.IsType<OrderedListBlock>(block).Items).ChildBlocks.Single().RenderMarkdown()),
                block => Assert.Equal("Direct bullet", Assert.Single(Assert.IsType<UnorderedListBlock>(block).Items).ChildBlocks.Single().RenderMarkdown()));
        }

        [Fact]
        public void WordToMarkdown_ToMarkdownDocument_Expands_TextBox_Content_In_Document_Order() {
            using var doc = WordDocument.Create();
            doc.AddParagraph("Intro");

            var textBox = doc.AddTextBox("Alpha");
            textBox.Paragraphs[0].AddParagraph("Beta");

            doc.AddParagraph("Tail");

            MarkdownDocument markdown = doc.ToMarkdown(new WordMarkdownExportOptions());

            Assert.Collection(
                markdown.Blocks,
                block => Assert.Equal("Intro", Assert.IsType<ParagraphBlock>(block).Inlines.RenderMarkdown()),
                block => Assert.Equal("Alpha", Assert.IsType<ParagraphBlock>(block).Inlines.RenderMarkdown()),
                block => Assert.Equal("Beta", Assert.IsType<ParagraphBlock>(block).Inlines.RenderMarkdown()),
                block => Assert.Equal("Tail", Assert.IsType<ParagraphBlock>(block).Inlines.RenderMarkdown()));

            string renderedMarkdown = ((doc.ToMarkdown(new WordMarkdownExportOptions()).ToMarkdown()));
            Assert.Contains("Intro", renderedMarkdown, StringComparison.Ordinal);
            Assert.Contains("Alpha", renderedMarkdown, StringComparison.Ordinal);
            Assert.Contains("Beta", renderedMarkdown, StringComparison.Ordinal);
            Assert.Contains("Tail", renderedMarkdown, StringComparison.Ordinal);
        }

        [Fact]
        public void WordToMarkdown_ToMarkdownDocument_Exports_Headers_And_Footers_As_Semantic_Blocks_When_Enabled() {
            using var doc = WordDocument.Create();
            doc.PageSetup.Header.AddParagraph("Header line");
            doc.AddParagraph("Body line");
            doc.PageSetup.Footer.AddParagraph("Footer line");

            var options = new WordMarkdownExportOptions {
                IncludeHeadersAndFootersAsSemanticBlocks = true
            };

            MarkdownDocument markdown = doc.ToMarkdown(options);

            Assert.Collection(
                markdown.Blocks,
                block => {
                    var semantic = Assert.IsType<SemanticFencedBlock>(block);
                    Assert.Equal(WordMarkdownSemanticBlocks.HeaderSemanticKind, semantic.SemanticKind);
                    Assert.Equal(WordMarkdownSemanticBlocks.HeaderFenceLanguage, semantic.Language);
                    Assert.Equal("Header line", semantic.Content);
                    Assert.True(semantic.FenceInfo.TryGetInt32Attribute("section", out var section));
                    Assert.Equal(1, section);
                    Assert.Equal("default", semantic.FenceInfo.GetAttribute("slot"));
                },
                block => Assert.Equal("Body line", Assert.IsType<ParagraphBlock>(block).Inlines.RenderMarkdown()),
                block => {
                    var semantic = Assert.IsType<SemanticFencedBlock>(block);
                    Assert.Equal(WordMarkdownSemanticBlocks.FooterSemanticKind, semantic.SemanticKind);
                    Assert.Equal(WordMarkdownSemanticBlocks.FooterFenceLanguage, semantic.Language);
                    Assert.Equal("Footer line", semantic.Content);
                    Assert.Equal("default", semantic.FenceInfo.GetAttribute("slot"));
                });

            string renderedMarkdown = ((doc.ToMarkdown(options).ToMarkdown()));
            Assert.Contains("```officeimo-word-header section=1 slot=default", renderedMarkdown, StringComparison.Ordinal);
            Assert.Contains("Header line", renderedMarkdown, StringComparison.Ordinal);
            Assert.Contains("```officeimo-word-footer section=1 slot=default", renderedMarkdown, StringComparison.Ordinal);
            Assert.Contains("Footer line", renderedMarkdown, StringComparison.Ordinal);
        }

        [Fact]
        public void WordToMarkdown_Exports_Native_TableOfContents_As_Markdown_Toc_Marker() {
            using var doc = WordDocument.Create();
            WordTableOfContents toc = doc.AddTableOfContents(minLevel: 2, maxLevel: 5);
            toc.Text = "Contents";
            doc.AddParagraph("Report").Style = WordParagraphStyle.Heading1;
            doc.AddParagraph("Region").Style = WordParagraphStyle.Heading2;
            doc.AddParagraph("Pipeline").Style = WordParagraphStyle.Heading3;

            MarkdownDocument markdownDocument = doc.ToMarkdown(new WordMarkdownExportOptions());
            var marker = Assert.IsType<TocMarkerBlock>(markdownDocument.Blocks[0]);
            Assert.Equal(2, marker.MinLevel);
            Assert.Equal(5, marker.MaxLevel);
            Assert.Equal("Contents", marker.Title);

            string markdown = ((doc.ToMarkdown(new WordMarkdownExportOptions()).ToMarkdown()));
            Assert.Contains("[TOC min=2 max=5 title=\"Contents\" titleLevel=2]", markdown, StringComparison.Ordinal);
            Assert.DoesNotContain("- [Region]", markdown, StringComparison.Ordinal);

            using var restored = OfficeIMO.Markdown.MarkdownDocument.Parse(markdown).ToWord(new MarkdownWordExportOptions());
            Assert.NotNull(restored.TableOfContents);
            Assert.Equal(2, restored.TableOfContents!.MinLevel);
            Assert.Equal(5, restored.TableOfContents.MaxLevel);
        }

        [Fact]
        public void WordToMarkdown_Exports_Titleless_Native_TableOfContents_Without_Default_Title() {
            using var doc = WordDocument.Create();
            WordTableOfContents toc = doc.AddTableOfContents(minLevel: 2, maxLevel: 9);
            toc.Text = string.Empty;
            doc.AddParagraph("Deep heading").Style = WordParagraphStyle.Heading9;

            MarkdownDocument markdownDocument = doc.ToMarkdown(new WordMarkdownExportOptions());
            var marker = Assert.IsType<TocMarkerBlock>(markdownDocument.Blocks[0]);
            Assert.False(marker.IncludeTitle);
            Assert.Equal(2, marker.MinLevel);
            Assert.Equal(9, marker.MaxLevel);

            string markdown = ((doc.ToMarkdown(new WordMarkdownExportOptions()).ToMarkdown()));
            Assert.Contains("[TOC min=2 max=9]", markdown, StringComparison.Ordinal);
            Assert.DoesNotContain("Table of Contents", markdown, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("title=", markdown, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void WordToMarkdown_Keeps_PageBreakBefore_Outside_List_Item() {
            using var doc = WordDocument.Create();
            WordList list = doc.AddList(WordListStyle.Bulleted);
            WordParagraph item = list.AddItem("Starts new page");
            item.PageBreakBefore = true;

            string markdown = ((doc.ToMarkdown(new WordMarkdownExportOptions {
                PageBreakMode = WordMarkdownPageBreakMode.SemanticBlock
            }).ToMarkdown()));

            int pageBreakIndex = markdown.IndexOf("```officeimo-word-page-break", StringComparison.Ordinal);
            int listItemIndex = markdown.IndexOf("- Starts new page", StringComparison.Ordinal);

            Assert.True(pageBreakIndex >= 0, markdown);
            Assert.True(listItemIndex > pageBreakIndex, markdown);
            Assert.DoesNotContain("- \r\n  ```officeimo-word-page-break", markdown, StringComparison.Ordinal);
            Assert.DoesNotContain("- \n  ```officeimo-word-page-break", markdown, StringComparison.Ordinal);
        }

        [Fact]
        public void WordToMarkdown_Preserves_Ordered_List_Number_After_Lifted_PageBreak() {
            using var doc = WordDocument.Create();
            WordList list = doc.AddList(WordListStyle.Numbered);
            list.AddItem("One");
            list.AddItem("Two");
            WordParagraph third = list.AddItem("Three");
            third.PageBreakBefore = true;

            string markdown = ((doc.ToMarkdown(new WordMarkdownExportOptions {
                PageBreakMode = WordMarkdownPageBreakMode.SemanticBlock
            }).ToMarkdown()));

            int pageBreakIndex = markdown.IndexOf("```officeimo-word-page-break", StringComparison.Ordinal);
            int thirdItemIndex = markdown.IndexOf("3. Three", StringComparison.Ordinal);

            Assert.True(pageBreakIndex >= 0, markdown);
            Assert.True(thirdItemIndex > pageBreakIndex, markdown);
            Assert.DoesNotContain("1. Three", markdown, StringComparison.Ordinal);
        }

        // A VML text box in a hyperlink beside an equation keeps its visible text, tabs and hyphen controls included and
        // moved-away text left out: the paragraph is read in segments there.
        [Fact]
        public void WordToMarkdown_Keeps_Vml_TextBox_Text_In_A_Hyperlink_Beside_An_Equation() {
            const string omml = "<m:oMath xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:r><m:t>x=1</m:t></m:r></m:oMath>";
            using var doc = WordDocument.Create();
            WordParagraph paragraph = doc.AddParagraph("Before ");
            WordTextBox textBox = paragraph.AddTextBox("Boxed", new WordTextBoxOptions { Vml = true });
            paragraph.AddEquation(omml);
            var picture = textBox.VmlTextBoxNode.AncestorOrSelf(OfficeIMO.Word.OpenXml.WordXml.W, "pict");
            var paragraphNode = picture.AncestorOrSelf(OfficeIMO.Word.OpenXml.WordXml.W, "p");
            var hyperlink = paragraphNode.Append(paragraphNode.CreateElement(OfficeIMO.Word.OpenXml.WordXml.W, "hyperlink"));
            hyperlink.SetAttribute(OfficeIMO.Word.OpenXml.WordXml.W, "anchor", "target");
            var boxRun = hyperlink.Append(paragraphNode.CreateElement(OfficeIMO.Word.OpenXml.WordXml.W, "r"));
            picture.Remove();
            boxRun.Append(picture);
            var storyRun = textBox.VmlTextBoxNode.Descendants(OfficeIMO.Word.OpenXml.WordXml.W, "r").First();
            storyRun.Append(storyRun.CreateElement(OfficeIMO.Word.OpenXml.WordXml.W, "noBreakHyphen"));
            storyRun.Append(storyRun.CreateElement(OfficeIMO.Word.OpenXml.WordXml.W, "t")).SetInnerText("Text");
            var moved = storyRun.Parent.Append(storyRun.CreateElement(OfficeIMO.Word.OpenXml.WordXml.W, "moveFrom"));
            moved.SetAttribute(OfficeIMO.Word.OpenXml.WordXml.W, "id", "1");
            moved.SetAttribute(OfficeIMO.Word.OpenXml.WordXml.W, "author", "Reviewer");
            moved.Append(storyRun.CreateElement(OfficeIMO.Word.OpenXml.WordXml.W, "r"))
                .Append(storyRun.CreateElement(OfficeIMO.Word.OpenXml.WordXml.W, "t")).SetInnerText("Moved");

            string markdown = doc.ToMarkdown(new WordMarkdownExportOptions {
                UnsupportedContent = OfficeUnsupportedContentMode.Keep
            }).ToMarkdown();

            Assert.Contains("x=1", markdown, StringComparison.Ordinal);
            Assert.Contains("Boxed\u2011Text", markdown, StringComparison.Ordinal);
            Assert.DoesNotContain("Moved", markdown, StringComparison.Ordinal);
        }

        [Fact]
        public void WordToMarkdown_Projects_Equation_To_Math_Fence_In_List_Item() {
            const string omml = "<m:oMathPara xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:oMath><m:r><m:t>x=1</m:t></m:r></m:oMath></m:oMathPara>";
            using var doc = WordDocument.Create();
            WordList list = doc.AddList(WordListStyle.Bulleted);
            WordParagraph item = list.AddItem("Formula:");
            item.AddEquation(omml);
            item.AddText(" after");

            string markdown = ((doc.ToMarkdown(new WordMarkdownExportOptions {
                UnsupportedContent = OfficeUnsupportedContentMode.Keep
            }).ToMarkdown()));

            Assert.Contains("- Formula:", markdown, StringComparison.Ordinal);
            Assert.Contains("```math", markdown, StringComparison.Ordinal);
            Assert.Contains("x=1", markdown, StringComparison.Ordinal);
            int prefix = markdown.IndexOf("Formula:", StringComparison.Ordinal);
            int equation = markdown.IndexOf("x=1", StringComparison.Ordinal);
            int suffix = markdown.IndexOf("after", StringComparison.Ordinal);
            Assert.True(prefix >= 0 && prefix < equation && equation < suffix, markdown);
            Assert.DoesNotContain("Unsupported Word content: equation", markdown, StringComparison.Ordinal);
        }

        [Fact]
        public void WordToMarkdown_Projects_Structured_Equation_To_Latex() {
            const string omml = "<m:oMathPara xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:oMath><m:f><m:num><m:r><m:t>a</m:t></m:r></m:num><m:den><m:r><m:t>b</m:t></m:r></m:den></m:f></m:oMath></m:oMathPara>";
            using var doc = WordDocument.Create();
            doc.AddEquation(omml);

            string markdown = ((doc.ToMarkdown().ToMarkdown()));

            Assert.Contains("```math", markdown, StringComparison.Ordinal);
            Assert.Contains("\\frac{a}{b}", markdown, StringComparison.Ordinal);
        }

        [Fact]
        public void WordToMarkdown_ProjectsEveryEquationFromAMixedParagraph() {
            const string first = "<m:oMath xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:r><m:t>x=1</m:t></m:r></m:oMath>";
            const string second = "<m:oMath xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:r><m:t>y=2</m:t></m:r></m:oMath>";
            using var doc = WordDocument.Create();
            WordParagraph paragraph = doc.AddParagraph("before ");
            paragraph.AddEquation(first);
            paragraph.AddText(" between ");
            paragraph.AddEquation(second);
            paragraph.AddText(" after");

            string markdown = ((doc.ToMarkdown().ToMarkdown()));

            Assert.Equal(2, markdown.Split(new[] { "```math" }, StringSplitOptions.None).Length - 1);
            Assert.Contains("x=1", markdown, StringComparison.Ordinal);
            Assert.Contains("y=2", markdown, StringComparison.Ordinal);
            int before = markdown.IndexOf("before", StringComparison.Ordinal);
            int firstEquation = markdown.IndexOf("x=1", StringComparison.Ordinal);
            int between = markdown.IndexOf("between", StringComparison.Ordinal);
            int secondEquation = markdown.IndexOf("y=2", StringComparison.Ordinal);
            int after = markdown.IndexOf("after", StringComparison.Ordinal);
            Assert.True(
                before >= 0 && before < firstEquation && firstEquation < between && between < secondEquation && secondEquation < after,
                markdown);
        }

        [Fact]
        public void WordToMarkdown_ProjectsEquationInsideVisibleRevisionWrapper() {
            using var source = WordDocument.Create();
            source.AddParagraph("Formula:");
            using var doc = WordPackageFixture.Edit(source, package =>
                WordPackageFixture.LastParagraph(package).Append(new MoveToRun(new M.OfficeMath(new M.Run(new M.Text("tracked")))) {
                    Id = "1",
                    Author = "Reviewer"
                }));

            string markdown = ((doc.ToMarkdown().ToMarkdown()));

            Assert.Contains("```math", markdown, StringComparison.Ordinal);
            Assert.Contains("tracked", markdown, StringComparison.Ordinal);
        }

        [Fact]
        public void WordToMarkdown_PreservesBodyAndCellBlockContentControlsInOrder() {
            using var source = WordDocument.Create();
            source.AddParagraph("Before control");
            source.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text = "Cell before";
            source.AddParagraph("After control");
            using var document = WordPackageFixture.Edit(source, package => {
                Body body = WordPackageFixture.Body(package);
                Table table = body.Elements<Table>().Single();
                table.Descendants<DocumentFormat.OpenXml.Wordprocessing.TableCell>().Single().Append(
                    new SdtBlock(new SdtContentBlock(new Paragraph(new Run(new Text("Controlled table"))))),
                    new Paragraph(new Run(new Text("Cell after"))));
                Paragraph before = body.Elements<Paragraph>().Single(paragraph => paragraph.InnerText == "Before control");
                table.Remove();
                before.InsertAfterSelf(
                    new SdtBlock(new SdtContentBlock(
                        new Paragraph(new Run(new Text("Controlled paragraph"))),
                        new SdtBlock(
                            new SdtProperties(new SdtContentDocPartObject(new DocPartGallery { Val = "Cover Pages" })),
                            new SdtContentBlock(new Paragraph(new Run(new Text("Cached cover title"))))),
                        new SdtBlock(new SdtContentBlock(table)))));
            });

            using var result = document.ToMarkdown(null, out OfficeConversionReport report);
            Assert.Collection(result.Blocks,
                block => Assert.IsType<ParagraphBlock>(block),
                block => Assert.IsType<ParagraphBlock>(block),
                block => Assert.Equal("Cached cover title", Assert.IsType<ParagraphBlock>(block).Inlines.RenderMarkdown()),
                block => {
                    var exportedCell = Assert.Single(Assert.IsType<TableBlock>(block).HeaderCells);
                    Assert.Equal(new[] { "Cell before", "Controlled table", "Cell after" },
                        exportedCell.ChildBlocks.Select(child => Assert.IsType<ParagraphBlock>(child).Inlines.RenderMarkdown()));
                },
                block => Assert.IsType<ParagraphBlock>(block));
            string markdown = result.ToMarkdown();
            int beforeIndex = markdown.IndexOf("Before control", StringComparison.Ordinal);
            int paragraphIndex = markdown.IndexOf("Controlled paragraph", StringComparison.Ordinal);
            int coverIndex = markdown.IndexOf("Cached cover title", StringComparison.Ordinal);
            int tableIndex = markdown.IndexOf("Controlled table", StringComparison.Ordinal);
            int afterIndex = markdown.IndexOf("After control", StringComparison.Ordinal);
            Assert.True(beforeIndex >= 0 && paragraphIndex > beforeIndex && coverIndex > paragraphIndex &&
                tableIndex > coverIndex && afterIndex > tableIndex, markdown);
            Assert.Equal(2, report.Diagnostics.Count(diagnostic => diagnostic.Location == "BlockContentControl" &&
                diagnostic.LossKind == OfficeConversionLossKind.Approximation));
        }

        [Fact]
        public void WordToMarkdown_ProjectsEquationInsideInlineContentControl() {
            using var source = WordDocument.Create();
            source.AddParagraph("Formula:");
            using var doc = WordPackageFixture.Edit(source, package =>
                WordPackageFixture.LastParagraph(package).Append(new SdtRun(
                    new SdtProperties(new SdtId { Val = 2076 }),
                    new SdtContentRun(
                        new Run(new Text(" control-prefix ")),
                        new M.OfficeMath(new M.Run(new M.Text("controlled"))),
                        new Run(new Text(" control-suffix"))))));

            string markdown = ((doc.ToMarkdown().ToMarkdown()));

            Assert.Contains("Formula:", markdown, StringComparison.Ordinal);
            Assert.Contains("control-prefix", markdown, StringComparison.Ordinal);
            Assert.Contains("control-suffix", markdown, StringComparison.Ordinal);
            Assert.Contains("```math", markdown, StringComparison.Ordinal);
            Assert.Equal(1, markdown.Split(new[] { "controlled" }, StringSplitOptions.None).Length - 1);
        }

        [Fact]
        public void WordToMarkdown_ProjectsEquationAndSurroundingTextInsideHyperlink() {
            using var source = WordDocument.Create();
            source.AddParagraph("outer ");
            using var doc = WordPackageFixture.Edit(source, package =>
                WordPackageFixture.LastParagraph(package).Append(new Hyperlink(
                    new Run(new RunProperties(new Bold()), new Text("link-prefix ")),
                    new M.OfficeMath(new M.Run(new M.Text("linked"))),
                    new Run(new RunProperties(new Italic()), new Text(" link-suffix"))) {
                    Anchor = "target"
                }));

            string markdown = ((doc.ToMarkdown().ToMarkdown()));

            Assert.Contains("link-prefix", markdown, StringComparison.Ordinal);
            Assert.Contains("link-suffix", markdown, StringComparison.Ordinal);
            Assert.Contains("```math", markdown, StringComparison.Ordinal);
            Assert.Contains("**link-prefix**", markdown, StringComparison.Ordinal);
            Assert.Contains("*link-suffix*", markdown, StringComparison.Ordinal);
            Assert.Equal(1, markdown.Split(new[] { "linked" }, StringSplitOptions.None).Length - 1);
            Assert.Equal(1, markdown.Split(new[] { "link-prefix" }, StringSplitOptions.None).Length - 1);
            Assert.Equal(1, markdown.Split(new[] { "link-suffix" }, StringSplitOptions.None).Length - 1);
        }

        [Fact]
        public void WordToMarkdown_ExpandsHyperlinkWhoseEquationContentIsWrappedByInlineControl() {
            using var source = WordDocument.Create();
            source.AddParagraph("before ");
            using var doc = WordPackageFixture.Edit(source, package => {
                HyperlinkRelationship relationship = package.MainDocumentPart!
                    .AddHyperlinkRelationship(new Uri("https://officeimo.net/wrapped-equation"), true);
                WordPackageFixture.LastParagraph(package).Append(new Hyperlink(
                    new SdtRun(
                        new SdtProperties(new SdtId { Val = 2078 }),
                        new SdtContentRun(
                            new Run(new Text("wrapped-prefix ")),
                            new M.OfficeMath(new M.Run(new M.Text("nested-math-value"))),
                            new Run(new Text(" wrapped-suffix"))))) {
                    Id = relationship.Id
                });
            });
            doc.Paragraphs[0].AddText(" after");

            string markdown = ((doc.ToMarkdown().ToMarkdown()));

            Assert.Contains("[wrapped-prefix](https://officeimo.net/wrapped-equation)", markdown, StringComparison.Ordinal);
            Assert.Contains("[wrapped-suffix](https://officeimo.net/wrapped-equation)", markdown, StringComparison.Ordinal);
            Assert.Contains("```math", markdown, StringComparison.Ordinal);
            Assert.Equal(1, markdown.Split(new[] { "wrapped-prefix" }, StringSplitOptions.None).Length - 1);
            Assert.Equal(1, markdown.Split(new[] { "wrapped-suffix" }, StringSplitOptions.None).Length - 1);
            Assert.Equal(1, markdown.Split(new[] { "nested-math-value" }, StringSplitOptions.None).Length - 1);
        }

        [Fact]
        public void WordToMarkdown_PreservesBreakSharingAHyperlinkWithEquation() {
            using var source = WordDocument.Create();
            source.AddParagraph("outer ");
            using var doc = WordPackageFixture.Edit(source, package =>
                WordPackageFixture.LastParagraph(package).Append(new Hyperlink(
                    new Run(new Text("prefix")),
                    new M.OfficeMath(new M.Run(new M.Text("linked"))),
                    new Run(new Break()),
                    new Run(new Text("suffix"))) {
                    Anchor = "target"
                }));

            string markdown = ((doc.ToMarkdown().ToMarkdown()));

            Assert.Contains("prefix", markdown, StringComparison.Ordinal);
            Assert.Contains("suffix", markdown, StringComparison.Ordinal);
            Assert.Contains("\\\n[suffix]", markdown.Replace("\r\n", "\n"), StringComparison.Ordinal);
            Assert.Contains("```math", markdown, StringComparison.Ordinal);
            Assert.Equal(1, markdown.Split(new[] { "linked" }, StringSplitOptions.None).Length - 1);
        }

        [Fact]
        public void WordToMarkdown_PreservesFormControlValueSharingContainerWithEquation() {
            using var source = WordDocument.Create();
            WordParagraph paragraph = source.AddParagraph("Choice: ");
            WordDropDownList dropDown = paragraph.AddDropDownList(new[] { "First", "Selected" }, "Equation choice", "EquationChoice");
            dropDown.SelectedValue = "Selected";
            using var doc = WordPackageFixture.Edit(source, package => {
                SdtContentRun content = WordPackageFixture.Body(package).Descendants<SdtRun>().Single().SdtContentRun!;
                Run displayRun = Assert.Single(content.Elements<Run>());
                displayRun.Remove();
                content.Append(
                    new M.OfficeMath(new M.Run(new M.Text("selected-equation"))),
                    displayRun);
            });

            string markdown = ((doc.ToMarkdown().ToMarkdown()));

            Assert.Contains("```math", markdown, StringComparison.Ordinal);
            Assert.Equal(1, markdown.Split(new[] { "Selected" }, StringSplitOptions.None).Length - 1);
            Assert.Equal(1, markdown.Split(new[] { "selected-equation" }, StringSplitOptions.None).Length - 1);
            int prefix = markdown.IndexOf("Choice:", StringComparison.Ordinal);
            int equation = markdown.IndexOf("selected-equation", StringComparison.Ordinal);
            int selected = markdown.IndexOf("Selected", StringComparison.Ordinal);
            Assert.True(prefix >= 0 && prefix < equation && equation < selected, markdown);
        }

        [Fact]
        public void WordToMarkdown_KeepsThePictureOfAnInlinePictureControl() {
            string imagePath = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "..", "Assets", "OfficeIMO.png"));
            using var doc = WordDocument.Create();
            doc.AddParagraph("Logo: ").AddPictureControl(imagePath, tag: "Logo");

            Assert.Matches(@"Logo:\s*!\[[^\]]*\]\(data:image/png;base64,", doc.ToMarkdown().ToMarkdown());
        }

        [Fact]
        public void WordToMarkdown_PreservesPictureControlSharingContainerWithEquation() {
            string imagePath = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "..", "Assets", "OfficeIMO.png"));
            using var source = WordDocument.Create();
            WordParagraph paragraph = source.AddParagraph("Picture: ");
            paragraph.AddPictureControl(imagePath, alias: "Equation picture", tag: "EquationPicture");
            using var doc = WordPackageFixture.Edit(source, package =>
                WordPackageFixture.Body(package).Descendants<SdtRun>().Single().SdtContentRun!.Append(
                    new M.OfficeMath(new M.Run(new M.Text("picture-equation")))));

            string markdown = ((doc.ToMarkdown().ToMarkdown()));

            Assert.Contains("data:image/png;base64", markdown, StringComparison.Ordinal);
            Assert.Contains("```math", markdown, StringComparison.Ordinal);
            Assert.Equal(1, markdown.Split(new[] { "picture-equation" }, StringSplitOptions.None).Length - 1);
        }

        [Fact]
        public void WordToMarkdown_ExportsComplexEqFieldOnceAsMathFence() {
            using var source = WordDocument.Create();
            source.AddParagraph("before ");
            using var doc = WordPackageFixture.Edit(source, package =>
                WordPackageFixture.LastParagraph(package).Append(
                    new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
                    new Run(new FieldCode(" EQ \\f(a,b) ")),
                    new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
                    new Run(new Text("(a)/(b)")),
                    new Run(new FieldChar { FieldCharType = FieldCharValues.End })));
            WordParagraph paragraph = doc.Paragraphs[0];
            paragraph.AddText(" after");

            string markdown = ((doc.ToMarkdown().ToMarkdown()));

            Assert.Contains("before", markdown, StringComparison.Ordinal);
            Assert.Contains(" after", markdown, StringComparison.Ordinal);
            Assert.Contains("```math", markdown, StringComparison.Ordinal);
            Assert.Equal(1, markdown.Split(new[] { "(a)/(b)" }, StringSplitOptions.None).Length - 1);
        }

        [Fact]
        public void WordToMarkdown_PageBreakPathDoesNotDuplicateComplexEqCachedResult() {
            using var source = WordDocument.Create();
            source.AddParagraph("before ");
            using var doc = WordPackageFixture.Edit(source, package =>
                WordPackageFixture.LastParagraph(package).Append(
                    new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
                    new Run(new FieldCode(" EQ \\f(a,b) ")),
                    new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
                    new Run(new Text("(a)/(b)")),
                    new Run(new FieldChar { FieldCharType = FieldCharValues.End })));
            WordParagraph paragraph = doc.Paragraphs[0];
            paragraph.AddBreak(WordBreakType.Page);
            paragraph.AddText(" after");

            string markdown = ((doc.ToMarkdown(new WordMarkdownExportOptions {
                PageBreakMode = WordMarkdownPageBreakMode.SemanticBlock
            }).ToMarkdown()));

            Assert.Contains("before", markdown, StringComparison.Ordinal);
            Assert.Contains(" after", markdown, StringComparison.Ordinal);
            Assert.Contains("```math", markdown, StringComparison.Ordinal);
            Assert.Contains("```officeimo-word-page-break", markdown, StringComparison.Ordinal);
            Assert.Equal(1, markdown.Split(new[] { "(a)/(b)" }, StringSplitOptions.None).Length - 1);
            int before = markdown.IndexOf("before", StringComparison.Ordinal);
            int equation = markdown.IndexOf("(a)/(b)", StringComparison.Ordinal);
            int pageBreak = markdown.IndexOf("```officeimo-word-page-break", StringComparison.Ordinal);
            int after = markdown.IndexOf("after", StringComparison.Ordinal);
            Assert.True(before >= 0 && before < equation && equation < pageBreak && pageBreak < after, markdown);
        }

        [Fact]
        public void WordToMarkdown_PreservesEquationAndShapeFallbackFromMixedParagraph() {
            const string omml = "<m:oMath xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:r><m:t>x=1</m:t></m:r></m:oMath>";
            using var doc = WordDocument.Create();
            WordParagraph paragraph = doc.AddParagraph("Mixed:");
            paragraph.AddEquation(omml);
            paragraph.AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(60), OfficeIMO.OfficeLength.Points(30), new WordShapeOptions { Vml = true });

            string markdown = ((doc.ToMarkdown(new WordMarkdownExportOptions {
                UnsupportedContent = OfficeUnsupportedContentMode.Keep
            }).ToMarkdown()));

            Assert.Contains("```math", markdown, StringComparison.Ordinal);
            Assert.Contains("x=1", markdown, StringComparison.Ordinal);
            Assert.Contains("Unsupported Word content: shape", markdown, StringComparison.Ordinal);
        }

        [Fact]
        public void WordToMarkdown_CreateReaderOptions_Parses_Header_And_Footer_Semantic_Blocks() {
            using var doc = WordDocument.Create();
            doc.PageSetup.Header.AddParagraph("Header line");
            doc.AddParagraph("Body line");
            doc.PageSetup.Footer.AddParagraph("Footer line");

            var options = new WordMarkdownExportOptions {
                IncludeHeadersAndFootersAsSemanticBlocks = true
            };

            string renderedMarkdown = ((doc.ToMarkdown(options).ToMarkdown()));
            MarkdownDocument parsed = OfficeIMO.Markdown.MarkdownDocument.Parse(renderedMarkdown, options.CreateReaderOptions());

            Assert.Collection(
                parsed.Blocks,
                block => {
                    var semantic = Assert.IsType<SemanticFencedBlock>(block);
                    Assert.Equal(WordMarkdownSemanticBlocks.HeaderSemanticKind, semantic.SemanticKind);
                    Assert.Equal("Header line", semantic.Content);
                    Assert.Equal("default", semantic.FenceInfo.GetAttribute("slot"));
                },
                block => Assert.Equal("Body line", Assert.IsType<ParagraphBlock>(block).Inlines.RenderMarkdown()),
                block => {
                    var semantic = Assert.IsType<SemanticFencedBlock>(block);
                    Assert.Equal(WordMarkdownSemanticBlocks.FooterSemanticKind, semantic.SemanticKind);
                    Assert.Equal("Footer line", semantic.Content);
                    Assert.Equal("default", semantic.FenceInfo.GetAttribute("slot"));
                });
        }

        [Fact]
        public void WordToMarkdown_Preserves_PageBreaks_As_Semantic_Blocks() {
            using var doc = WordDocument.Create();
            var paragraph = doc.AddParagraph("Before");
            paragraph.AddBreak(WordBreakType.Page);
            paragraph.AddText("After");

            MarkdownDocument markdown = doc.ToMarkdown(new WordMarkdownExportOptions());

            Assert.Collection(
                markdown.Blocks,
                block => Assert.Equal("Before", Assert.IsType<ParagraphBlock>(block).Inlines.RenderMarkdown()),
                block => {
                    var semantic = Assert.IsType<SemanticFencedBlock>(block);
                    Assert.Equal(WordMarkdownSemanticBlocks.PageBreakSemanticKind, semantic.SemanticKind);
                    Assert.Equal(WordMarkdownSemanticBlocks.PageBreakFenceLanguage, semantic.Language);
                },
                block => Assert.Equal("After", Assert.IsType<ParagraphBlock>(block).Inlines.RenderMarkdown()));

            string renderedMarkdown = ((markdown.ToMarkdown()));
            Assert.Contains("Before", renderedMarkdown, StringComparison.Ordinal);
            Assert.Contains("```officeimo-word-page-break", renderedMarkdown, StringComparison.Ordinal);
            Assert.Contains("After", renderedMarkdown, StringComparison.Ordinal);
        }

        [Fact]
        public void WordToMarkdown_Preserves_Text_Around_Run_Level_PageBreaks() {
            using var source = WordDocument.Create();
            source.AddParagraph();
            using var doc = WordPackageFixture.Edit(source, package =>
                WordPackageFixture.LastParagraph(package).Append(new Run(
                    new Text("Before"),
                    new Break { Type = BreakValues.Page },
                    new Text("After"))));

            MarkdownDocument markdown = doc.ToMarkdown(new WordMarkdownExportOptions());

            Assert.Collection(
                markdown.Blocks,
                block => Assert.Equal("Before", Assert.IsType<ParagraphBlock>(block).Inlines.RenderMarkdown()),
                block => Assert.IsType<SemanticFencedBlock>(block),
                block => Assert.Equal("After", Assert.IsType<ParagraphBlock>(block).Inlines.RenderMarkdown()));
        }

        [Fact]
        public void WordToMarkdown_Detects_PageBreak_After_TextWrapping_Break_In_Same_Run() {
            using var source = WordDocument.Create();
            source.AddParagraph();
            using var doc = WordPackageFixture.Edit(source, package =>
                WordPackageFixture.LastParagraph(package).Append(new Run(
                    new Text("Before"),
                    new Break(),
                    new Text("Middle"),
                    new Break { Type = BreakValues.Page },
                    new Text("After"))));

            MarkdownDocument markdown = doc.ToMarkdown(new WordMarkdownExportOptions());

            Assert.Collection(
                markdown.Blocks,
                block => {
                    string text = Assert.IsType<ParagraphBlock>(block).Inlines.RenderMarkdown();
                    Assert.Contains("Before", text, StringComparison.Ordinal);
                    Assert.Contains("Middle", text, StringComparison.Ordinal);
                    Assert.DoesNotContain("\u2028", text, StringComparison.Ordinal);
                },
                block => Assert.IsType<SemanticFencedBlock>(block),
                block => Assert.Equal("After", Assert.IsType<ParagraphBlock>(block).Inlines.RenderMarkdown()));
        }

        [Fact]
        public void WordToMarkdown_Preserves_Paragraph_Level_PageBreaks_Before_Content() {
            using var doc = WordDocument.Create();
            doc.AddParagraph("Before");
            var after = doc.AddParagraph("After");
            after.PageBreakBefore = true;

            MarkdownDocument markdown = doc.ToMarkdown(new WordMarkdownExportOptions());

            Assert.Collection(
                markdown.Blocks,
                block => Assert.Equal("Before", Assert.IsType<ParagraphBlock>(block).Inlines.RenderMarkdown()),
                block => Assert.IsType<SemanticFencedBlock>(block),
                block => Assert.Equal("After", Assert.IsType<ParagraphBlock>(block).Inlines.RenderMarkdown()));
        }

        [Theory]
        [InlineData(WordMarkdownPageBreakMode.Html, "<div style=\"page-break-after: always;\"></div>")]
        [InlineData(WordMarkdownPageBreakMode.HorizontalRule, "---")]
        public void WordToMarkdown_PageBreakMode_Controls_Lossy_Output(WordMarkdownPageBreakMode mode, string expectedMarker) {
            using var doc = WordDocument.Create();
            doc.AddParagraph("Before");
            doc.AddPageBreak();
            doc.AddParagraph("After");

            string markdown = ((doc.ToMarkdown(new WordMarkdownExportOptions {
                PageBreakMode = mode
            }).ToMarkdown()));

            Assert.Contains(expectedMarker, markdown, StringComparison.Ordinal);
            Assert.DoesNotContain(WordMarkdownSemanticBlocks.PageBreakFenceLanguage, markdown, StringComparison.Ordinal);
        }

        [Fact]
        public void WordToMarkdown_PageBreakMode_Can_Omit_PageBreaks() {
            using var doc = WordDocument.Create();
            doc.AddParagraph("Before");
            doc.AddPageBreak();
            doc.AddParagraph("After");

            string markdown = ((doc.ToMarkdown(new WordMarkdownExportOptions {
                PageBreakMode = WordMarkdownPageBreakMode.Omit
            }).ToMarkdown()));

            Assert.DoesNotContain(WordMarkdownSemanticBlocks.PageBreakFenceLanguage, markdown, StringComparison.Ordinal);
            Assert.DoesNotContain("<div style=\"page-break-after: always;\"></div>", markdown, StringComparison.Ordinal);
        }

        [Fact]
        public void WordToMarkdown_UnsupportedContentMode_Can_Emit_Placeholders() {
            using var doc = WordDocument.Create();
            doc.AddParagraph("Before");
            doc.AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(60), OfficeIMO.OfficeLength.Points(30), new WordShapeOptions { Vml = true });
            doc.AddParagraph("After");

            string markdown = doc.ToMarkdown(new WordMarkdownExportOptions {
                UnsupportedContent = OfficeUnsupportedContentMode.Keep
            }, out OfficeConversionReport report).ToMarkdown();
            string[] warnings = report.Diagnostics.Select(diagnostic => diagnostic.Message).ToArray();

            Assert.Contains("Before", markdown, StringComparison.Ordinal);
            Assert.Contains("Unsupported Word content: shape", markdown, StringComparison.Ordinal);
            Assert.Contains("After", markdown, StringComparison.Ordinal);
            Assert.Contains(warnings, warning => warning.Contains("Unsupported Word shape", StringComparison.Ordinal));
        }

        [Fact]
        public void WordToMarkdown_ReportsUnsupportedContentOmission() {
            using var document = WordDocument.Create();
            document.AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(60), OfficeIMO.OfficeLength.Points(30), new WordShapeOptions { Vml = true });
            var options = new WordMarkdownExportOptions { UnsupportedContent = OfficeUnsupportedContentMode.Keep };
            using var markdown = document.ToMarkdown(options, out OfficeConversionReport report);
            Assert.True(report.HasLoss);
            Assert.Contains(report.Diagnostics, diagnostic =>
                diagnostic.Code == OfficeDiagnosticCodes.WordToMarkdownWarning &&
                diagnostic.LossKind == OfficeConversionLossKind.Omission);
            options.LossPolicy = OfficeLossPolicy.Fail;
            Assert.Throws<OfficeConversionException>(() => document.ToMarkdown(options));
        }

        [Fact]
        public void WordToMarkdown_UnsupportedContent_Emits_Placeholders_For_Mixed_Paragraph_Content() {
            using var doc = WordDocument.Create();
            var paragraph = doc.AddParagraph("Before");
            paragraph.AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(60), OfficeIMO.OfficeLength.Points(30), new WordShapeOptions { Vml = true });

            string markdown = ((doc.ToMarkdown(new WordMarkdownExportOptions {
                UnsupportedContent = OfficeUnsupportedContentMode.Keep
            }).ToMarkdown()));

            Assert.Contains("Before", markdown, StringComparison.Ordinal);
            Assert.Contains("Unsupported Word content: shape", markdown, StringComparison.Ordinal);
        }

        [Fact]
        public void MarkdownToWord_LoadFromMarkdown_Restores_PageBreak_Semantic_Blocks() {
            const string markdown = """
                Before

                ```officeimo-word-page-break
                ```

                After
                """;

            using var restored = OfficeIMO.Markdown.MarkdownDocument.Parse(markdown, WordMarkdownSemanticBlocks.CreateReaderOptions()).ToWord();

            Assert.Contains(restored.Paragraphs, paragraph => paragraph.Text.Trim() == "Before");
            Assert.Contains(restored.Paragraphs, paragraph => paragraph.PageBreak?.BreakType == WordBreakType.Page);
            Assert.Contains(restored.Paragraphs, paragraph => paragraph.Text.Trim() == "After");
        }

        [Fact]
        public void WordMarkdownSemanticBlocks_CreateReaderOptions_Preserves_Loose_List_Item_Paragraphs() {
            const string markdown = """
                - first paragraph

                  second paragraph
                - next item
                """;

            MarkdownDocument parsed = OfficeIMO.Markdown.MarkdownDocument.Parse(markdown, WordMarkdownSemanticBlocks.CreateReaderOptions());
            var list = Assert.IsType<UnorderedListBlock>(Assert.Single(parsed.Blocks));

            Assert.Collection(
                list.Items,
                item => Assert.Equal(new[] { "first paragraph", "second paragraph" }, item.ChildBlocks.Select(block => block.RenderMarkdown()).ToArray()),
                item => Assert.Equal(new[] { "next item" }, item.ChildBlocks.Select(block => block.RenderMarkdown()).ToArray()));
        }

        [Fact]
        public void MarkdownToWord_LoadFromMarkdown_Restores_Header_And_Footer_Semantic_Blocks() {
            using var source = WordDocument.Create();
            source.PageSetup.Header.AddParagraph("Header line");
            source.AddParagraph("Body line");
            source.PageSetup.Footer.AddParagraph("Footer line");

            string markdown = ((source.ToMarkdown(new WordMarkdownExportOptions {
                IncludeHeadersAndFootersAsSemanticBlocks = true
            }).ToMarkdown()));

            using var restored = OfficeIMO.Markdown.MarkdownDocument.Parse(markdown, WordMarkdownSemanticBlocks.CreateReaderOptions()).ToWord();

            Assert.Equal("Header line", restored.PageSetup.Header.Paragraphs.Single(paragraph => !string.IsNullOrWhiteSpace(paragraph.Text)).Text.Trim());
            Assert.Equal("Footer line", restored.PageSetup.Footer.Paragraphs.Single(paragraph => !string.IsNullOrWhiteSpace(paragraph.Text)).Text.Trim());
            Assert.Contains(restored.Paragraphs, paragraph => paragraph.Text.Trim() == "Body line");
        }

        [Fact]
        public void MarkdownToWord_ToWordDocument_Routes_First_And_Even_HeaderFooter_Semantic_Blocks() {
            var markdown = MarkdownDocument.Create();
            markdown.Add(new SemanticFencedBlock(WordMarkdownSemanticBlocks.HeaderSemanticKind, $"{WordMarkdownSemanticBlocks.HeaderFenceLanguage} section=1 slot=first", "First header"));
            markdown.Add(new SemanticFencedBlock(WordMarkdownSemanticBlocks.HeaderSemanticKind, $"{WordMarkdownSemanticBlocks.HeaderFenceLanguage} section=1 slot=default", "Default header"));
            markdown.Add(new ParagraphBlock(new InlineSequence().Text("Body line")));
            markdown.Add(new SemanticFencedBlock(WordMarkdownSemanticBlocks.FooterSemanticKind, $"{WordMarkdownSemanticBlocks.FooterFenceLanguage} section=1 slot=even", "Even footer"));

            using var document = markdown.ToWord();

            Assert.True(document.PageSetup.DifferentFirstPage);
            Assert.True(document.PageSetup.DifferentOddAndEvenPages);
            Assert.Equal("First header", document.PageSetup.FirstPageHeader.Paragraphs.Single(paragraph => !string.IsNullOrWhiteSpace(paragraph.Text)).Text.Trim());
            Assert.Equal("Default header", document.PageSetup.Header.Paragraphs.Single(paragraph => !string.IsNullOrWhiteSpace(paragraph.Text)).Text.Trim());
            Assert.Equal("Even footer", document.PageSetup.EvenPageFooter.Paragraphs.Single(paragraph => !string.IsNullOrWhiteSpace(paragraph.Text)).Text.Trim());
            Assert.Contains(document.Paragraphs, paragraph => paragraph.Text.Trim() == "Body line");
        }

        [Fact]
        public void MarkdownToWord_LoadFromMarkdownTemplate_Inserts_At_Bookmark_And_Preserves_Template_Content() {
            string templatePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".docx");
            try {
                using (var template = WordDocument.Create(templatePath)) {
                    template.AddParagraph("Before template content");
                    template.AddParagraph("PLACEHOLDER").AddBookmark("MainContent");
                    template.AddParagraph("After template content");
                    template.Save();
                }

                const string markdown = """
                    ---
                    title: Hidden metadata
                    ---
                    # Inserted heading

                    Inserted body.

                    - First
                    - Second
                    """;

                var options = new MarkdownWordExportOptions { BookmarkName = "MainContent" };
                MarkdownDocument source = OfficeIMO.Markdown.MarkdownDocument.Parse(markdown, options.CreateReaderOptions());
                using WordDocument document = WordDocument.Load(templatePath);
                document.AddMarkdown(source, options);

                var paragraphTexts = document.Paragraphs
                    .Select(paragraph => paragraph.Text.Trim())
                    .Where(text => text.Length > 0)
                    .ToArray();

                Assert.DoesNotContain("PLACEHOLDER", paragraphTexts);
                Assert.DoesNotContain(paragraphTexts, text => text.Contains("title: Hidden metadata", StringComparison.Ordinal));
                Assert.True(Array.IndexOf(paragraphTexts, "Before template content") < Array.IndexOf(paragraphTexts, "Inserted heading"));
                Assert.True(Array.IndexOf(paragraphTexts, "Inserted body.") < Array.IndexOf(paragraphTexts, "After template content"));
                Assert.Contains(document.Paragraphs, paragraph => paragraph.Style == WordParagraphStyle.Heading1 && paragraph.Text.Trim() == "Inserted heading");
                Assert.Contains(document.Paragraphs, paragraph => paragraph.Text.Trim() == "First" && paragraph.IsListItem);
            } finally {
                if (File.Exists(templatePath)) {
                    File.Delete(templatePath);
                }
            }
        }

        [Fact]
        public void MarkdownToWord_LoadFromMarkdownTemplate_Realizes_Toc_Placeholders() {
            string templatePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".docx");
            try {
                using (var template = WordDocument.Create(templatePath)) {
                    template.AddParagraph("Before template content");
                    template.AddParagraph("PLACEHOLDER").AddBookmark("MainContent");
                    template.Save();
                }

                const string markdown = """
                    # Report

                    [TOC title="Contents" min=1 max=3]

                    ## Details
                    """;

                var options = new MarkdownWordExportOptions { BookmarkName = "MainContent" };
                MarkdownDocument source = OfficeIMO.Markdown.MarkdownDocument.Parse(markdown, options.CreateReaderOptions());
                using WordDocument document = WordDocument.Load(templatePath);
                document.AddMarkdown(source, options);

                Assert.NotNull(document.TableOfContents);
                Assert.Equal("Contents", document.TableOfContents!.Text);
                Assert.Equal(1, document.TableOfContents.MinLevel);
                Assert.Equal(3, document.TableOfContents.MaxLevel);
            } finally {
                if (File.Exists(templatePath)) {
                    File.Delete(templatePath);
                }
            }
        }

        [Fact]
        public void WordToMarkdown_Emits_ExternalImages_As_Links_Instead_Of_Failing() {
            using var doc = WordDocument.Create();
            doc.AddParagraph().AddLinkedImage(new Uri("cid:86dec9c7-5eda-46b3-b8fb-2e2b7b0d6fb8"), OfficeIMO.OfficeLength.Pixels(50), OfficeIMO.OfficeLength.Pixels(50), options: new OfficeIMO.Word.WordImageOptions { AltText = "Linked image" });

            // The Markdown keeps the link the document has, so nothing is lost.
            string markdown = doc.ToMarkdown(new WordMarkdownExportOptions {
                ImageExportMode = OfficeImageExportMode.Files,
                LossPolicy = OfficeLossPolicy.Fail
            }, out OfficeConversionReport report).ToMarkdown();
            string[] warnings = report.Diagnostics.Select(diagnostic => diagnostic.Message).ToArray();

            Assert.Contains("![Linked image](cid:86dec9c7-5eda-46b3-b8fb-2e2b7b0d6fb8)", markdown);
            Assert.Contains(warnings, warning => warning.Contains("Externally linked image", StringComparison.Ordinal));

            doc.Images[0].CropLeftRatio = 0.25;
            Assert.ThrowsAny<OfficeConversionException>(() => doc.ToMarkdown(new WordMarkdownExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
        }

        [Fact]
        public void WordToMarkdown_ReportsOnlyPicturesShownInAnotherSize() {
            byte[] png = OfficeIMO.Drawing.OfficePngWriter.Encode(new OfficeIMO.Drawing.OfficeRasterImage(20, 10, OfficeColor.Red));
            var options = new WordMarkdownExportOptions { LossPolicy = OfficeLossPolicy.Fail };

            Assert.Contains("](data:image/png;base64,", Export(20, 10), StringComparison.Ordinal);
            Assert.ThrowsAny<OfficeConversionException>(() => Export(100, 50));

            string Export(double width, double height) {
                using var doc = WordDocument.Create();
                doc.AddParagraph("Text ").AddImage(png, OfficeLength.Pixels(width), OfficeLength.Pixels(height));
                return doc.ToMarkdown(options).ToMarkdown();
            }
        }

        [Fact]
        public void WordToMarkdown_KeepsTheTypeOfSvgPictures() {
            byte[] svg = System.Text.Encoding.UTF8.GetBytes("<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"20\" height=\"10\"><rect width=\"20\" height=\"10\"/></svg>");
            using var doc = WordDocument.Create();
            using (var stream = new MemoryStream(svg)) {
                doc.AddParagraph().AddImage(stream, OfficeLength.Pixels(20), OfficeLength.Pixels(10), new WordImageOptions { FileName = "drawing.svg" });
            }

            Assert.Contains("](data:image/svg+xml;base64," + Convert.ToBase64String(svg), doc.ToMarkdown().ToMarkdown(), StringComparison.Ordinal);
            string directory = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "officeimo-word-svg-" + Guid.NewGuid().ToString("N"))).FullName;
            try {
                doc.SaveAsMarkdown(Path.Combine(directory, "notes.md"));
                Assert.Equal(svg, File.ReadAllBytes(Assert.Single(Directory.GetFiles(directory, "*.svg"))));
            } finally {
                Directory.Delete(directory, recursive: true);
            }
        }

        [Fact]
        public void WordToMarkdown_Exports_Extensionless_ImageNames_With_Detected_Extension() {
            using var doc = WordDocument.Create();
            string imagePath = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "..", "Assets", "OfficeIMO.png"));
            using (var stream = File.OpenRead(imagePath)) {
                doc.AddParagraph().AddImage(stream, width: OfficeIMO.OfficeLength.Pixels(32), height: OfficeIMO.OfficeLength.Pixels(32), new OfficeIMO.Word.WordImageOptions { FileName = "Picture 1", AltText = "Logo" });
            }

            string tempDir = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString());
            Directory.CreateDirectory(tempDir);
            try {
                string markdown = ((doc.ToMarkdown(new WordMarkdownExportOptions {
                    ImageExportMode = OfficeImageExportMode.Files,
                    ImageDirectory = tempDir
                }).ToMarkdown()));

                Assert.Contains("![Logo](Picture%201.png)", markdown);
                Assert.True(File.Exists(Path.Combine(tempDir, "Picture 1.png")));
            } finally {
                Directory.Delete(tempDir, recursive: true);
            }
        }

        [Fact]
        public void WordChart_TryGetSnapshot_Reads_Cached_Chart_Data() {
            using var doc = WordDocument.Create();
            var chart = doc.AddChart(OfficeIMO.OfficeChartType.BarClustered,
                new OfficeIMO.OfficeChartData(new System.Collections.Generic.List<string> { "Q1", "Q2" }, new[] {
                    new OfficeIMO.OfficeSeries("Actual", new double[] { 10, 20 }) { Color = OfficeColor.CornflowerBlue }
                }),
                new WordChartOptions { Title = "Revenue", Width = OfficeIMO.OfficeLength.Pixels(400), Height = OfficeIMO.OfficeLength.Pixels(240) });

            Assert.True(chart.TryGetSnapshot(out var snapshot));
            Assert.Equal("Revenue", snapshot.Title);
            Assert.Equal(WordChartSnapshotKind.ClusteredBar, snapshot.ChartKind);
            Assert.Equal(new[] { "Q1", "Q2" }, snapshot.Data.Categories);
            var series = Assert.Single(snapshot.Data.Series);
            Assert.Equal("Actual", series.Name);
            Assert.Equal(new[] { 10D, 20D }, series.Values);
            Assert.Equal(OfficeColor.CornflowerBlue, series.Color);
            Assert.True(snapshot.WidthPoints > 0);
            Assert.True(snapshot.HeightPoints > 0);
        }

        [Fact]
        public void WordChart_TryGetSnapshot_Uses_Max_Value_Count_For_Fallback_Categories() {
            using var source = WordDocument.Create();
            var created = source.AddChart(OfficeIMO.OfficeChartType.BarClustered,
                new OfficeIMO.OfficeChartData(new System.Collections.Generic.List<string> { "Q1", "Q2", "Q3" }, new[] {
                    new OfficeIMO.OfficeSeries("Actual", new double[] { 10, 20, 99 }) { Color = OfficeColor.CornflowerBlue },
                    new OfficeIMO.OfficeSeries("Forecast", new double[] { 11, 21, 31 }) { Color = OfficeColor.SeaGreen }
                }),
                new WordChartOptions { Title = "Revenue", Width = OfficeIMO.OfficeLength.Pixels(400), Height = OfficeIMO.OfficeLength.Pixels(240) });

            using var doc = WordPackageFixture.Edit(source, package => {
                var chartPart = Assert.Single(package.MainDocumentPart!.ChartParts);
                foreach (var categoryAxisData in chartPart.ChartSpace!.Descendants<C.CategoryAxisData>().ToList()) {
                    categoryAxisData.Remove();
                }
                // The first series caches one point fewer than the second, so the categories come from the longer one.
                C.NumberingCache actualCache = chartPart.ChartSpace.Descendants<C.BarChartSeries>().First().Descendants<C.NumberingCache>().Single();
                actualCache.Elements<C.NumericPoint>().Last().Remove();
                actualCache.GetFirstChild<C.PointCount>()!.Val = 2U;
            });
            WordChart chart = Assert.Single(doc.Charts);

            Assert.True(chart.TryGetSnapshot(out var snapshot));
            Assert.Equal(new[] { "Category 1", "Category 2", "Category 3" }, snapshot.Data.Categories);
            Assert.Equal(new[] { 10D, 20D, 0D }, snapshot.Data.Series[0].Values);
            Assert.Equal(new[] { 11D, 21D, 31D }, snapshot.Data.Series[1].Values);
        }

        [Fact]
        public void WordChart_TryGetSnapshot_Reads_Final_Palette_Series_Colors() {
            using var doc = WordDocument.Create();
            var chart = doc.AddChart(OfficeIMO.OfficeChartType.BarClustered,
                new OfficeIMO.OfficeChartData(new System.Collections.Generic.List<string> { "Q1", "Q2" }, new[] {
                    new OfficeIMO.OfficeSeries("EMEA", new double[] { 10, 20 }) { Color = OfficeColor.CornflowerBlue },
                    new OfficeIMO.OfficeSeries("APAC", new double[] { 8, 14 }) { Color = OfficeColor.SeaGreen },
                    new OfficeIMO.OfficeSeries("AMER", new double[] { 12, 18 }) { Color = OfficeColor.Orange }
                }),
                new WordChartOptions { Title = "Regional Pipeline", Width = OfficeIMO.OfficeLength.Pixels(400), Height = OfficeIMO.OfficeLength.Pixels(240) });
            chart.SetSeriesColor(0, OfficeColor.Parse("#0072B2")).SetSeriesColor(1, OfficeColor.Parse("#E69F00")).SetSeriesColor(2, OfficeColor.Parse("#009E73"));

            Assert.True(chart.TryGetSnapshot(out var snapshot));

            Assert.Equal(OfficeColor.Parse("#0072B2"), snapshot.Data.Series[0].Color);
            Assert.Equal(OfficeColor.Parse("#E69F00"), snapshot.Data.Series[1].Color);
            Assert.Equal(OfficeColor.Parse("#009E73"), snapshot.Data.Series[2].Color);
        }

        [Fact]
        public void WordChart_TryGetSnapshot_Prefers_Later_Real_Categories_Over_Early_Fallback() {
            using var source = WordDocument.Create();
            var created = source.AddChart(OfficeIMO.OfficeChartType.BarClustered,
                new OfficeIMO.OfficeChartData(new System.Collections.Generic.List<string> { "Q1", "Q2" }, new[] {
                    new OfficeIMO.OfficeSeries("No categories", new double[] { 10, 20 }) { Color = OfficeColor.CornflowerBlue },
                    new OfficeIMO.OfficeSeries("Real categories", new double[] { 8, 14 }) { Color = OfficeColor.SeaGreen }
                }),
                new WordChartOptions { Title = "Regional Pipeline", Width = OfficeIMO.OfficeLength.Pixels(400), Height = OfficeIMO.OfficeLength.Pixels(240) });

            using var doc = WordPackageFixture.Edit(source, package => {
                C.BarChartSeries firstSeries = package.MainDocumentPart!
                    .ChartParts
                    .First()
                    .ChartSpace!
                    .GetFirstChild<C.Chart>()!
                    .PlotArea!
                    .GetFirstChild<C.BarChart>()!
                    .Elements<C.BarChartSeries>()
                    .First();
                firstSeries.GetFirstChild<C.CategoryAxisData>()?.Remove();
            });
            WordChart chart = Assert.Single(doc.Charts);

            Assert.True(chart.TryGetSnapshot(out var snapshot));

            Assert.Equal(new[] { "Q1", "Q2" }, snapshot.Data.Categories);
        }

        [Fact]
        public void WordChart_TryGetSnapshot_Rejects_Inflated_Cache_PointCounts() {
            using var source = WordDocument.Create();
            var created = source.AddChart(OfficeIMO.OfficeChartType.BarClustered,
                new OfficeIMO.OfficeChartData(new System.Collections.Generic.List<string> { "Q1", "Q2" }, new[] {
                    new OfficeIMO.OfficeSeries("Actual", new double[] { 10, 20 }) { Color = OfficeColor.CornflowerBlue }
                }),
                new WordChartOptions { Title = "Inflated cache", Width = OfficeIMO.OfficeLength.Pixels(400), Height = OfficeIMO.OfficeLength.Pixels(240) });

            using var doc = WordPackageFixture.Edit(source, package => {
                C.ChartSpace? chartSpace = package.MainDocumentPart!
                    .ChartParts
                    .First()
                    .ChartSpace;
                Assert.NotNull(chartSpace);
                foreach (C.PointCount pointCount in chartSpace!.Descendants<C.PointCount>()) {
                    pointCount.Val = 1_000_000U;
                }
            });
            WordChart chart = Assert.Single(doc.Charts);

            string before = ChartSpaceXml(doc);
            Assert.False(chart.TryGetSnapshot(out _));
            Assert.Equal(before, ChartSpaceXml(doc));
        }

        [Fact]
        public void WordChart_TryGetSnapshot_Rejects_Mixed_Unsupported_Chart_Plots() {
            using var source = WordDocument.Create();
            var created = source.AddChart(OfficeIMO.OfficeChartType.BarClustered,
                new OfficeIMO.OfficeChartData(new System.Collections.Generic.List<string> { "Q1", "Q2" }, new[] {
                    new OfficeIMO.OfficeSeries("Actual", new double[] { 10, 20 }) { Color = OfficeColor.CornflowerBlue }
                }),
                new WordChartOptions { Title = "Mixed plots", Width = OfficeIMO.OfficeLength.Pixels(400), Height = OfficeIMO.OfficeLength.Pixels(240) });

            using var doc = WordPackageFixture.Edit(source, package => {
                C.PlotArea plotArea = package.MainDocumentPart!
                    .ChartParts
                    .First()
                    .ChartSpace!
                    .GetFirstChild<C.Chart>()!
                    .PlotArea!;
                plotArea.Append(new C.BubbleChart());
            });
            WordChart chart = Assert.Single(doc.Charts);

            Assert.False(chart.TryGetSnapshot(out _));
        }

        [Fact]
        public void WordToMarkdown_VisualFallbackMode_Resolves_Theme_Series_Colors() {
            using var source = WordDocument.Create(new WordCreateOptions {
                Theme = OfficeTheme.Modern.WithPalette(OfficeTheme.Modern.Palette.With(
                    accent1: OfficeColor.Parse("4472C4"), textMuted: OfficeColor.Parse("44546A")))
            });
            var created = source.AddChart(OfficeIMO.OfficeChartType.BarClustered,
                new OfficeIMO.OfficeChartData(new System.Collections.Generic.List<string> { "Q1", "Q2" }, new[] {
                    new OfficeIMO.OfficeSeries("Actual", new double[] { 10, 20 }) { Color = OfficeColor.Black }
                }),
                new WordChartOptions { Title = "Theme Revenue", Width = OfficeIMO.OfficeLength.Pixels(400), Height = OfficeIMO.OfficeLength.Pixels(240) });

            using var doc = WordPackageFixture.Edit(source, package => {
                C.BarChartSeries seriesElement = package.MainDocumentPart!
                    .ChartParts
                    .First()
                    .ChartSpace!
                    .GetFirstChild<C.Chart>()!
                    .PlotArea!
                    .GetFirstChild<C.BarChart>()!
                    .Elements<C.BarChartSeries>()
                    .Single();
                C.ChartShapeProperties shapeProperties = seriesElement.GetFirstChild<C.ChartShapeProperties>()!;
                shapeProperties.RemoveAllChildren<A.SolidFill>();
                var schemeColor = new A.SchemeColor { Val = A.SchemeColorValues.Accent1 };
                schemeColor.Append(new A.LuminanceModulation { Val = 50000 });
                schemeColor.Append(new A.LuminanceOffset { Val = 20000 });
                schemeColor.Append(new A.AlphaModulation { Val = 50000 });
                shapeProperties.Append(new A.SolidFill(schemeColor));
            });
            WordChart chart = Assert.Single(doc.Charts);

            Assert.True(chart.TryGetSnapshot(out var snapshot));
            var series = Assert.Single(snapshot.Data.Series);
            // The native DrawingML control rounds once after lumMod=50000 and lumOff=20000.
            Assert.Equal(OfficeColor.FromRgba(0x38, 0x64, 0xB2, 0x80), series.Color);

            string markdown = ((doc.ToMarkdown(new WordMarkdownExportOptions {
                VisualFallbackMode = WordMarkdownVisualFallbackMode.SvgDataUri
            }).ToMarkdown()));

            const string prefix = "data:image/svg+xml;base64,";
            int sourceStart = markdown.IndexOf(prefix, StringComparison.Ordinal);
            Assert.True(sourceStart >= 0, markdown);
            int payloadStart = sourceStart + prefix.Length;
            int payloadEnd = markdown.IndexOf(')', payloadStart);
            Assert.True(payloadEnd > payloadStart, markdown);
            string svg = System.Text.Encoding.UTF8.GetString(Convert.FromBase64String(markdown.Substring(payloadStart, payloadEnd - payloadStart)));

            Assert.Contains("fill=\"#3864B2\"", svg, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("fill-opacity=\"0.502\"", svg, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void WordToMarkdown_VisualFallbackMode_Resolves_Theme_Alias_Series_Colors() {
            using var source = WordDocument.Create(new WordCreateOptions {
                Theme = OfficeTheme.Modern.WithPalette(OfficeTheme.Modern.Palette.With(
                    accent1: OfficeColor.Parse("4472C4"), textMuted: OfficeColor.Parse("44546A")))
            });
            var created = source.AddChart(OfficeIMO.OfficeChartType.BarClustered,
                new OfficeIMO.OfficeChartData(new System.Collections.Generic.List<string> { "Q1", "Q2" }, new[] {
                    new OfficeIMO.OfficeSeries("Actual", new double[] { 10, 20 }) { Color = OfficeColor.Black }
                }),
                new WordChartOptions { Title = "Theme Alias Revenue", Width = OfficeIMO.OfficeLength.Pixels(400), Height = OfficeIMO.OfficeLength.Pixels(240) });

            using var doc = WordPackageFixture.Edit(source, package => {
                C.BarChartSeries seriesElement = package.MainDocumentPart!
                    .ChartParts
                    .First()
                    .ChartSpace!
                    .GetFirstChild<C.Chart>()!
                    .PlotArea!
                    .GetFirstChild<C.BarChart>()!
                    .Elements<C.BarChartSeries>()
                    .Single();
                C.ChartShapeProperties shapeProperties = seriesElement.GetFirstChild<C.ChartShapeProperties>()!;
                shapeProperties.RemoveAllChildren<A.SolidFill>();
                shapeProperties.Append(new A.SolidFill(new A.SchemeColor { Val = A.SchemeColorValues.Text2 }));
            });
            WordChart chart = Assert.Single(doc.Charts);

            Assert.True(chart.TryGetSnapshot(out var snapshot));
            var series = Assert.Single(snapshot.Data.Series);
            Assert.Equal(OfficeColor.Parse("#44546A"), series.Color);

            string markdown = ((doc.ToMarkdown(new WordMarkdownExportOptions {
                VisualFallbackMode = WordMarkdownVisualFallbackMode.SvgDataUri
            }).ToMarkdown()));

            const string prefix = "data:image/svg+xml;base64,";
            int sourceStart = markdown.IndexOf(prefix, StringComparison.Ordinal);
            Assert.True(sourceStart >= 0, markdown);
            int payloadStart = sourceStart + prefix.Length;
            int payloadEnd = markdown.IndexOf(')', payloadStart);
            Assert.True(payloadEnd > payloadStart, markdown);
            string svg = System.Text.Encoding.UTF8.GetString(Convert.FromBase64String(markdown.Substring(payloadStart, payloadEnd - payloadStart)));

            Assert.Contains("fill=\"#44546A\"", svg, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void WordToMarkdown_VisualFallbackMode_Uses_Line_Outline_Color() {
            using var source = WordDocument.Create();
            var created = source.AddChart(OfficeIMO.OfficeChartType.Line,
                new OfficeIMO.OfficeChartData(new System.Collections.Generic.List<string> { "Q1", "Q2", "Q3" }, new[] {
                    new OfficeIMO.OfficeSeries("Actual", new double[] { 10, 20, 15 }) { Color = OfficeColor.Black }
                }),
                new WordChartOptions { Title = "Trend", Width = OfficeIMO.OfficeLength.Pixels(400), Height = OfficeIMO.OfficeLength.Pixels(240) });

            using var doc = WordPackageFixture.Edit(source, package => {
                C.LineChartSeries seriesElement = package.MainDocumentPart!
                    .ChartParts
                    .First()
                    .ChartSpace!
                    .GetFirstChild<C.Chart>()!
                    .PlotArea!
                    .GetFirstChild<C.LineChart>()!
                    .Elements<C.LineChartSeries>()
                    .Single();
                C.ChartShapeProperties shapeProperties = seriesElement.GetFirstChild<C.ChartShapeProperties>()!;
                shapeProperties.RemoveAllChildren<A.SolidFill>();
                shapeProperties.RemoveAllChildren<A.Outline>();
                shapeProperties.Append(new A.Outline(new A.SolidFill(new A.RgbColorModelHex { Val = "CC3366" })));
            });
            WordChart chart = Assert.Single(doc.Charts);

            Assert.True(chart.TryGetSnapshot(out var snapshot));
            var series = Assert.Single(snapshot.Data.Series);
            Assert.Equal(OfficeColor.Parse("#CC3366"), series.Color);

            string markdown = ((doc.ToMarkdown(new WordMarkdownExportOptions {
                VisualFallbackMode = WordMarkdownVisualFallbackMode.SvgDataUri
            }).ToMarkdown()));

            const string prefix = "data:image/svg+xml;base64,";
            int sourceStart = markdown.IndexOf(prefix, StringComparison.Ordinal);
            Assert.True(sourceStart >= 0, markdown);
            int payloadStart = sourceStart + prefix.Length;
            int payloadEnd = markdown.IndexOf(')', payloadStart);
            Assert.True(payloadEnd > payloadStart, markdown);
            string svg = System.Text.Encoding.UTF8.GetString(Convert.FromBase64String(markdown.Substring(payloadStart, payloadEnd - payloadStart)));

            Assert.Contains("stroke=\"#CC3366\"", svg, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void WordToMarkdown_VisualFallbackMode_Uses_Pie_Point_Colors() {
            using var doc = WordDocument.Create();
            var chart = doc.AddChart(OfficeIMO.OfficeChartType.Pie,
                new OfficeIMO.OfficeChartData(new[] { "Passed", "Failed", "Skipped" }, new[] { new OfficeIMO.OfficeSeries("Values", new double[] { 42, 30, 5 }) }),
                new WordChartOptions { Title = "Rules outcome", Width = OfficeIMO.OfficeLength.Pixels(400), Height = OfficeIMO.OfficeLength.Pixels(240) });
            chart.SetPieSliceColor(0, OfficeColor.Parse("#2fb344")).SetPieSliceColor(1, OfficeColor.Parse("#f76707")).SetPieSliceColor(2, OfficeColor.Parse("#868e96"));

            Assert.True(chart.TryGetSnapshot(out var snapshot));
            var series = Assert.Single(snapshot.Data.Series);
            Assert.NotNull(series.PointColors);
            Assert.Equal(OfficeColor.Parse("#2fb344"), series.PointColors![0]);
            Assert.Equal(OfficeColor.Parse("#f76707"), series.PointColors[1]);
            Assert.Equal(OfficeColor.Parse("#868e96"), series.PointColors[2]);

            string markdown = ((doc.ToMarkdown(new WordMarkdownExportOptions {
                VisualFallbackMode = WordMarkdownVisualFallbackMode.SvgDataUri
            }).ToMarkdown()));

            const string prefix = "data:image/svg+xml;base64,";
            int sourceStart = markdown.IndexOf(prefix, StringComparison.Ordinal);
            Assert.True(sourceStart >= 0, markdown);
            int payloadStart = sourceStart + prefix.Length;
            int payloadEnd = markdown.IndexOf(')', payloadStart);
            Assert.True(payloadEnd > payloadStart, markdown);
            string svg = System.Text.Encoding.UTF8.GetString(Convert.FromBase64String(markdown.Substring(payloadStart, payloadEnd - payloadStart)));

            Assert.Contains("fill=\"#2FB344\"", svg, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("fill=\"#F76707\"", svg, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("fill=\"#868E96\"", svg, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void WordToMarkdown_VisualFallbackMode_Renders_Charts_As_Svg_DataUri_Images() {
            using var doc = WordDocument.Create();
            var chart = doc.AddChart(OfficeIMO.OfficeChartType.BarClustered,
                new OfficeIMO.OfficeChartData(new System.Collections.Generic.List<string> { "Q1", "Q2" }, new[] {
                    new OfficeIMO.OfficeSeries("Actual", new double[] { 10, 20 }) { Color = OfficeColor.CornflowerBlue }
                }),
                new WordChartOptions { Title = "Revenue", Width = OfficeIMO.OfficeLength.Pixels(400), Height = OfficeIMO.OfficeLength.Pixels(240) });

            string markdown = doc.ToMarkdown(new WordMarkdownExportOptions {
                VisualFallbackMode = WordMarkdownVisualFallbackMode.SvgDataUri
            }, out OfficeConversionReport report).ToMarkdown();
            string[] warnings = report.Diagnostics.Select(diagnostic => diagnostic.Message).ToArray();

            const string prefix = "data:image/svg+xml;base64,";
            int sourceStart = markdown.IndexOf(prefix, StringComparison.Ordinal);
            Assert.True(sourceStart >= 0, markdown);
            int payloadStart = sourceStart + prefix.Length;
            int payloadEnd = markdown.IndexOf(')', payloadStart);
            Assert.True(payloadEnd > payloadStart, markdown);
            string svg = System.Text.Encoding.UTF8.GetString(Convert.FromBase64String(markdown.Substring(payloadStart, payloadEnd - payloadStart)));

            Assert.Contains("<svg", svg, StringComparison.Ordinal);
            Assert.Contains("<rect", svg, StringComparison.Ordinal);
            Assert.Contains("fill=\"#6495ED\"", svg, StringComparison.Ordinal);
            Assert.Contains(warnings, warning => warning.Contains("SVG Markdown image fallback", StringComparison.Ordinal));
        }

        [Fact]
        public void SaveAsMarkdown_VisualFallbackMode_Writes_Chart_Svg_Sidecar_Resources() {
            string tempDir = Path.Combine(Path.GetTempPath(), "OfficeIMO-Markdown-ChartResources-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempDir);
            try {
                string markdownPath = Path.Combine(tempDir, "Report.md");
                using var doc = WordDocument.Create();
                var chart = doc.AddChart(OfficeIMO.OfficeChartType.BarClustered,
                    new OfficeIMO.OfficeChartData(new System.Collections.Generic.List<string> { "Q1", "Q2" }, new[] {
                        new OfficeIMO.OfficeSeries("Actual", new double[] { 10, 20 }) { Color = OfficeColor.CornflowerBlue }
                    }),
                    new WordChartOptions { Title = "Regional Pipeline", Width = OfficeIMO.OfficeLength.Pixels(400), Height = OfficeIMO.OfficeLength.Pixels(240) });

                doc.SaveAsMarkdown(markdownPath, new WordMarkdownExportOptions {
                    VisualFallbackMode = WordMarkdownVisualFallbackMode.SvgFile
                });

                string markdown = File.ReadAllText(markdownPath);
                string resourcePath = Path.Combine(tempDir, "Report.assets", "01-regional-pipeline.svg");
                Assert.Contains("![Regional Pipeline](Report.assets/01-regional-pipeline.svg)", markdown);
                Assert.DoesNotContain("data:image/svg+xml;base64", markdown, StringComparison.Ordinal);
                Assert.True(File.Exists(resourcePath), "Expected chart SVG resource at " + resourcePath);
                string svg = File.ReadAllText(resourcePath);
                Assert.Contains("<svg", svg, StringComparison.Ordinal);
                Assert.Contains("Regional Pipeline", svg, StringComparison.Ordinal);
            } finally {
                Directory.Delete(tempDir, recursive: true);
            }
        }

        [Fact]
        public void SaveAsMarkdown_VisualFallbackMode_Derives_Sidecar_Resources_Per_Save_When_Options_Are_Reused() {
            string tempDir = Path.Combine(Path.GetTempPath(), "OfficeIMO-Markdown-ReusedChartResources-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempDir);
            try {
                using var doc = WordDocument.Create();
                var chart = doc.AddChart(OfficeIMO.OfficeChartType.BarClustered,
                    new OfficeIMO.OfficeChartData(new System.Collections.Generic.List<string> { "Q1", "Q2" }, new[] {
                        new OfficeIMO.OfficeSeries("Actual", new double[] { 10, 20 }) { Color = OfficeColor.CornflowerBlue }
                    }),
                    new WordChartOptions { Title = "Reusable Options", Width = OfficeIMO.OfficeLength.Pixels(400), Height = OfficeIMO.OfficeLength.Pixels(240) });

                var options = new WordMarkdownExportOptions {
                    VisualFallbackMode = WordMarkdownVisualFallbackMode.SvgFile
                };
                string firstPath = Path.Combine(tempDir, "First.md");
                string secondPath = Path.Combine(tempDir, "Second.md");

                doc.SaveAsMarkdown(firstPath, options);
                doc.SaveAsMarkdown(secondPath, options);

                Assert.Null(options.VisualFallbackDirectory);
                Assert.Null(options.VisualFallbackPathPrefix);
                Assert.True(File.Exists(Path.Combine(tempDir, "First.assets", "01-reusable-options.svg")));
                Assert.True(File.Exists(Path.Combine(tempDir, "Second.assets", "01-reusable-options.svg")));
                Assert.Contains("First.assets/01-reusable-options.svg", File.ReadAllText(firstPath), StringComparison.Ordinal);
                Assert.Contains("Second.assets/01-reusable-options.svg", File.ReadAllText(secondPath), StringComparison.Ordinal);
            } finally {
                Directory.Delete(tempDir, recursive: true);
            }
        }

        [Fact]
        public void WordToMarkdown_VisualFallbackMode_Default_Does_Not_Render_Charts() {
            using var doc = WordDocument.Create();
            var chart = doc.AddChart(OfficeIMO.OfficeChartType.BarClustered,
                new OfficeIMO.OfficeChartData(new System.Collections.Generic.List<string> { "Q1", "Q2" }, new[] {
                    new OfficeIMO.OfficeSeries("Actual", new double[] { 10, 20 }) { Color = OfficeColor.CornflowerBlue }
                }),
                new WordChartOptions { Title = "Revenue", Width = OfficeIMO.OfficeLength.Pixels(400), Height = OfficeIMO.OfficeLength.Pixels(240) });

            string markdown = ((doc.ToMarkdown(new WordMarkdownExportOptions()).ToMarkdown()));

            Assert.DoesNotContain("data:image/svg+xml;base64", markdown, StringComparison.Ordinal);
        }

        private static string ChartSpaceXml(WordDocument document) =>
            WordPackageFixture.Read(document, package => package.MainDocumentPart!.ChartParts.First().ChartSpace!.OuterXml);
    }
}
