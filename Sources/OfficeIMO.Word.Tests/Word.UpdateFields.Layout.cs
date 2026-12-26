using OfficeIMO.Word.Pdf;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void Test_PdfLayoutPaginationSelectionKeepsCallerOptionsIndependent() {
            var options = new WordFieldUpdateOptions {
                CurrentDateTime = new DateTime(2020, 2, 3), UpdateTablesOfContents = true, TablesOfContentsOnly = true
            };
            WordFieldUpdateOptions selected = options.WithPdfLayoutPagination();
            Assert.NotSame(options, selected);
            Assert.False(options.UseLayoutPagination);
            Assert.True(selected.UseLayoutPagination);
            Assert.Equal(options.CurrentDateTime, selected.CurrentDateTime);
            Assert.True(selected.UpdateTablesOfContents);
            Assert.True(selected.TablesOfContentsOnly);
        }

        [Fact]
        public void Test_MissingLayoutEngineLeavesTheTableOfContentsUnchanged() {
            using WordDocument document = WordDocument.Create();
            document.AddTableOfContents();
            document.AddParagraph("Chapter").Style = WordParagraphStyle.Heading1;
            string before = WordPartXml.Document(document).OuterXml;
            Assert.Throws<InvalidOperationException>(() => document.UpdateFields(new WordFieldUpdateOptions {
                UpdateTablesOfContents = true, UseLayoutPagination = true
            }));
            Assert.Equal(before, WordPartXml.Document(document).OuterXml);
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void Test_LockedTocPreservesNestedFieldsButUpdatesIndependentTitle(bool regenerate) {
            using WordDocument document = WordDocument.Create();
            document.AddTableOfContents();
            document.AddParagraph("Heading").Style = WordParagraphStyle.Heading1;
            document.UpdateFields(new WordFieldUpdateOptions { UpdateTablesOfContents = true });
            document.TableOfContents!.Edit(block => {
                block.Descendants<FieldChar>().First(x => x.FieldCharType?.Value == FieldCharValues.Begin).FieldLock = true;
                var titleField = new SimpleField(new Run(new Text("old"))) { Instruction = "DATE" };
                block.GetFirstChild<SdtContentBlock>()!.PrependChild(new Paragraph(titleField));
            });
            WordFieldUpdateReport report = document.UpdateFields(new WordFieldUpdateOptions {
                UpdateTablesOfContents = regenerate, CurrentDateTime = new DateTime(2020, 2, 3)
            });
            Assert.Equal(WordFieldUpdateStatus.Updated, report.Results.Single(x => x.FieldType == WordFieldType.Date).Status);
            Assert.Equal(WordFieldUpdateStatus.Skipped, report.Results.Single(x => x.FieldType == WordFieldType.TOC).Status);
            var pageReferences = report.Results.Where(x => x.FieldType == WordFieldType.PageRef).ToList();
            Assert.NotEmpty(pageReferences);
            Assert.All(pageReferences, x => Assert.Equal(WordFieldUpdateStatus.Skipped, x.Status));
            SimpleField titleField = document.TableOfContents!.Xml().Descendants<SimpleField>()
                .Single(field => field.Instruction?.Value?.Contains("DATE") == true);
            Assert.NotEqual("old", titleField.InnerText);
        }

        [Fact]
        public void Test_DefaultUpdateKeepsPageNumbersOfAnUnregeneratedToc() {
            using WordDocument document = WordDocument.Create();
            document.AddTableOfContents();
            document.AddParagraph("Heading").Style = WordParagraphStyle.Heading1;
            document.UpdateFields(new WordFieldUpdateOptions { UpdateTablesOfContents = true });
            document.TableOfContents!.Edit(block => {
                var nodes = block.Descendants().ToList();
                int code = nodes.FindIndex(node => node is FieldCode fieldCode && fieldCode.Text.Contains("PAGEREF"));
                int separator = nodes.FindIndex(code, node => node is FieldChar { FieldCharType.Value: var type } && type == FieldCharValues.Separate);
                ((Text)nodes.Skip(separator).First(node => node is Text)).Text = "7";
            });

            WordFieldUpdateReport report = document.UpdateFields();

            WordFieldUpdateResult pageReference = report.Results.Single(x => x.FieldType == WordFieldType.PageRef);
            Assert.Equal(WordFieldUpdateStatus.Skipped, pageReference.Status);
            Assert.Contains("7", document.TableOfContents!.Xml().Descendants<Text>().Select(text => text.Text));
        }

        [Fact]
        public void Test_UpdateFieldsLayoutUsesRestartedSectionPageNumbers() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("First section");
            var section = document.AddSection();
            section.AddPageNumbering(10);
            section.AddParagraph("Target").AddBookmark("RestartTarget");
            section.AddParagraph("Reference").AddField(WordFieldType.PageRef, parameters: new List<string> { "RestartTarget" });
            WordFieldUpdateReport report = document.UpdateFields(new WordFieldUpdateOptions { UseLayoutPagination = true }.WithPdfLayoutPagination());
            Assert.Equal("10", report.Results.Single(x => x.FieldType == WordFieldType.PageRef).ResultText);
        }

        [Fact]
        public void Test_UpdateFieldsLayoutPlacesBodyPageFieldOnItsLaidOutPage() {
            using WordDocument document = WordDocument.Create();
            for (int index = 0; index < 120; index++) {
                document.AddParagraph("Body line " + index + " that fills the page so the field flows onto a later page without an explicit break.");
            }
            document.AddParagraph("This is page ").AddField(WordFieldType.Page);
            document.AddParagraph("Pages: ").AddField(WordFieldType.NumPages);
            string bookmarksBefore = string.Join(",", WordPartXml.Body(document).Descendants<BookmarkStart>().Select(_ => _.Name?.Value));

            WordFieldUpdateReport report = document.UpdateFields(new WordFieldUpdateOptions().WithPdfLayoutPagination());

            WordFieldUpdateResult page = report.Results.Single(x => x.FieldType == WordFieldType.Page);
            WordFieldUpdateResult pages = report.Results.Single(x => x.FieldType == WordFieldType.NumPages);
            Assert.Equal(WordFieldEvaluationBasis.LayoutPagination, page.EvaluationBasis);
            Assert.NotEqual("1", page.ResultText);
            Assert.Equal(pages.ResultText, page.ResultText);
            Assert.Equal(bookmarksBefore, string.Join(",", WordPartXml.Body(document).Descendants<BookmarkStart>().Select(_ => _.Name?.Value)));
        }

        [Fact]
        public void Test_UpdateFieldsLayoutUsesSectionNumberFormat() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("First section");
            var section = document.AddSection();
            section.AddPageNumbering(10, WordNumberFormat.LowerRoman);
            section.AddParagraph("Target").AddBookmark("RomanTarget");
            section.AddParagraph("Reference").AddField(WordFieldType.PageRef, parameters: new List<string> { "RomanTarget" });
            section.AddParagraph("Arabic override").AddField(WordFieldType.PageRef, WordFieldFormat.Arabic, parameters: new List<string> { "RomanTarget" });
            WordFieldUpdateReport report = document.UpdateFields(new WordFieldUpdateOptions { UseLayoutPagination = true }.WithPdfLayoutPagination());
            var references = report.Results.Where(x => x.FieldType == WordFieldType.PageRef).ToList();
            Assert.Equal(new[] { "x", "10" }, references.Select(x => x.ResultText));
        }

        [Theory]
        [InlineData(WordNumberFormat.Ordinal, 10)]
        [InlineData(WordNumberFormat.DecimalZero, 10)]
        [InlineData(WordNumberFormat.DecimalZero, 0)]
        public void Test_UpdateFieldsLayoutLeavesUnsupportedSectionNumberFormatUnchanged(WordNumberFormat format, int start) {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("First section");
            var section = document.AddSection();
            section.AddPageNumbering(start, format);
            section.AddParagraph("Target").AddBookmark("OrdinalTarget");
            section.AddParagraph("Reference").AddField(WordFieldType.PageRef, parameters: new List<string> { "OrdinalTarget" });
            section.AddParagraph("Arabic override").AddField(WordFieldType.PageRef, WordFieldFormat.Arabic, parameters: new List<string> { "OrdinalTarget" });
            WordFieldUpdateReport report = document.UpdateFields(new WordFieldUpdateOptions { UseLayoutPagination = true }.WithPdfLayoutPagination());
            var references = report.Results.Where(x => x.FieldType == WordFieldType.PageRef).ToList();
            Assert.Equal(new[] { WordFieldUpdateStatus.Unsupported, WordFieldUpdateStatus.Updated }, references.Select(x => x.Status));
            Assert.Equal(start.ToString(), references[1].ResultText);
        }

        [Fact]
        public void Test_LockedTocKeepsNestedFieldInSameRunAsEnd() {
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph();
            paragraph.Edit(p => {
                p.Append(new Run(new FieldChar { FieldCharType = FieldCharValues.Begin, FieldLock = true },
                    new FieldCode(" TOC "), new FieldChar { FieldCharType = FieldCharValues.Separate }));
                p.Append(new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }, new FieldCode(" DATE "),
                    new FieldChar { FieldCharType = FieldCharValues.Separate }, new Text("old"),
                    new FieldChar { FieldCharType = FieldCharValues.End }, new FieldChar { FieldCharType = FieldCharValues.End }));
            });
            string before = paragraph.Xml().OuterXml;
            WordFieldUpdateReport report = document.UpdateFields(new WordFieldUpdateOptions { CurrentDateTime = new DateTime(2020, 2, 3) });
            Assert.Equal(WordFieldUpdateStatus.Skipped, report.Results.Single(x => x.FieldType == WordFieldType.Date).Status);
            Assert.Equal(before, paragraph.Xml().OuterXml);
        }

        [Fact]
        public void Test_UpdateFieldsLayoutDoesNotNormalizeOriginalTables() {
            using WordDocument document = WordDocument.Create();
            document.AddTable(1, 2);
            WordPartXml.EditBody(document, body => body.Descendants<Table>().First()
                .GetFirstChild<TableGrid>()!.Elements<GridColumn>().First().Width = "3500");
            string before = WordPartXml.Body(document).Descendants<Table>().First().OuterXml;
            document.UpdateFields(new WordFieldUpdateOptions { UseLayoutPagination = true }.WithPdfLayoutPagination());
            Assert.Equal(before, WordPartXml.Body(document).Descendants<Table>().First().OuterXml);
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void Test_UpdateFieldsDoesNotRegenerateLockedToc(bool tablesOfContentsOnly) {
            using WordDocument document = WordDocument.Create();
            document.AddTableOfContents();
            document.AddParagraph("Heading").Style = WordParagraphStyle.Heading1;
            document.UpdateFields(new WordFieldUpdateOptions { UpdateTablesOfContents = true });
            document.TableOfContents!.Edit(block => {
                FieldChar begin = block.Descendants<FieldChar>().First(x => x.FieldCharType?.Value == FieldCharValues.Begin);
                begin.FieldLock = true;
            });
            string before = document.TableOfContents!.Xml().OuterXml;
            WordFieldUpdateReport report = document.UpdateFields(new WordFieldUpdateOptions {
                UpdateTablesOfContents = !tablesOfContentsOnly,
                TablesOfContentsOnly = tablesOfContentsOnly
            });
            Assert.Equal(before, document.TableOfContents!.Xml().OuterXml);
            Assert.Equal(WordFieldUpdateStatus.Skipped, report.Results.Single(x => x.FieldType == WordFieldType.TOC).Status);
        }

        [Fact]
        public void Test_UpdateFieldsRegeneratesTableOfContentsFromLayout() {
            string filePath = Path.Combine(_directoryWithFiles, "UpdateFieldsLayoutToc.docx");
            string? pageReference;
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddTableOfContents();
                document.AddPageBreak();
                document.AddParagraph("Layout Overview").Style = WordParagraphStyle.Heading1;
                for (int index = 0; index < 120; index++) {
                    document.AddParagraph("Body line " + index + " that fills the page so the next heading flows onto a later page without an explicit break.");
                }

                document.AddParagraph("Layout Details").Style = WordParagraphStyle.Heading2;
                document.AddPageBreak();
                document.AddParagraph("Layout Appendix").Style = WordParagraphStyle.Heading1;
                document.AddParagraph("Appendix target").AddBookmark("AppendixTarget");
                document.AddParagraph("See page ").AddField(WordFieldType.PageRef, parameters: new List<string> { "AppendixTarget" });

                WordFieldUpdateReport report = document.UpdateFields(new WordFieldUpdateOptions {
                    UpdateTablesOfContents = true,
                    UseLayoutPagination = true
                }.WithPdfLayoutPagination());

                WordFieldUpdateResult toc = report.Results.Single(_ => _.FieldType == WordFieldType.TOC);
                Assert.Equal(WordFieldUpdateStatus.Updated, toc.Status);
                Assert.All(report.Results.Where(_ => _.FieldType == WordFieldType.PageRef), _ => {
                    Assert.Equal(WordFieldUpdateStatus.Updated, _.Status);
                    Assert.Equal(WordFieldEvaluationBasis.LayoutPagination, _.EvaluationBasis);
                });
                pageReference = report.Results.Single(_ => _.FieldType == WordFieldType.PageRef && _.InstructionText.Contains("AppendixTarget")).ResultText;
                Assert.False(document.Settings.UpdateFieldsOnOpen);
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                SdtBlock block = document.TableOfContents!.Xml();
                Dictionary<string, int> pages = ReadTocEntryPages(block);

                Assert.Equal(new[] { "Layout Overview", "Layout Details", "Layout Appendix" }, pages.Keys.ToArray());
                Assert.Equal(2, pages["Layout Overview"]);
                // Only layout pagination can place this heading after page 2: there is no explicit break before it.
                Assert.True(pages["Layout Details"] > pages["Layout Overview"], string.Join(", ", pages));
                Assert.Equal(pages["Layout Details"] + 1, pages["Layout Appendix"]);

                Assert.Contains(block.Descendants<FieldCode>(), _ => _.Text.TrimStart().StartsWith("TOC", StringComparison.Ordinal));
                Assert.DoesNotContain(block.Descendants<FieldChar>(), _ => _.Dirty?.Value == true);
                Assert.Equal(pages["Layout Appendix"].ToString(), pageReference);

                var errors = document.ValidateDocument();
                Assert.True(errors.Count == 0, FormatValidationErrors(errors));

                // Updating again rebuilds the same entries from the regenerated field.
                document.UpdateFields(new WordFieldUpdateOptions { UpdateTablesOfContents = true, UseLayoutPagination = true }.WithPdfLayoutPagination());
                Assert.Equal(pages, ReadTocEntryPages(document.TableOfContents!.Xml()));
            }
        }

        [Fact]
        public void Test_UpdateFieldsFillsWordGeneratedTableOfContentsFixture() {
            string sourcePath = GetFixtureDoc(Path.Combine("Word", "PremiumGaps", "FieldEvaluation", "word-generated-outline-toc.docx"));
            Assert.True(File.Exists(sourcePath), $"Missing Word-generated TOC fixture: {sourcePath}");
            string filePath = Path.Combine(_directoryWithFiles, "UpdateFieldsLayoutTocFixture.docx");
            File.Copy(sourcePath, filePath, overwrite: true);

            using (WordDocument document = WordDocument.Load(filePath)) {
                document.UpdateFields(new WordFieldUpdateOptions { UpdateTablesOfContents = true, UseLayoutPagination = true }.WithPdfLayoutPagination());
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Dictionary<string, int> pages = ReadTocEntryPages(document.TableOfContents!.Xml());
                Assert.NotEmpty(pages);
                Assert.All(pages.Values, _ => Assert.True(_ >= 1));
                Assert.Equal(pages.Values.OrderBy(_ => _).ToArray(), pages.Values.ToArray());
            }
        }

        [Fact]
        public void Test_UpdateFieldsKeepsCallerUpdateFieldsOnOpen() {
            using WordDocument document = WordDocument.Create();
            document.Settings.UpdateFieldsOnOpen = true;
            document.AddTableOfContents();
            document.AddParagraph("Kept heading").Style = WordParagraphStyle.Heading1;

            document.UpdateFields(new WordFieldUpdateOptions { UpdateTablesOfContents = true });

            Assert.True(document.Settings.UpdateFieldsOnOpen);
        }

        [Fact]
        public void Test_UpdateFieldsKeepsUpdateFieldsOnOpenSetAfterTableOfContents() {
            using WordDocument document = WordDocument.Create();
            document.AddTableOfContents();
            document.AddParagraph("Kept heading").Style = WordParagraphStyle.Heading1;
            document.Settings.UpdateFieldsOnOpen = true;

            document.UpdateFields(new WordFieldUpdateOptions { UpdateTablesOfContents = true });

            Assert.True(document.Settings.UpdateFieldsOnOpen);
        }

        [Fact]
        public void Test_UpdateFieldsClearsTableOfContentsUpdateOnOpenAfterSetLevels() {
            using WordDocument document = WordDocument.Create();
            WordTableOfContents toc = document.AddTableOfContents();
            toc.Levels(1, 2);
            document.AddParagraph("Heading").Style = WordParagraphStyle.Heading1;

            document.UpdateFields(new WordFieldUpdateOptions { UpdateTablesOfContents = true });

            Assert.False(document.Settings.UpdateFieldsOnOpen);
        }

        [Fact]
        public void Test_UpdateFieldsPlacesTableCellBookmarksOnlyWhenLayoutPinsThePage() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("Start").AddBookmark("StartTarget");
            WordTable shortTable = document.AddTable(2, 2);
            shortTable.Rows[1].Cells[0].Paragraphs[0].AddText("Short cell").AddBookmark("ShortCellTarget");
            document.AddParagraph("Middle").AddBookmark("MiddleTarget");
            WordTable longTable = document.AddTable(150, 1);
            longTable.Rows[149].Cells[0].Paragraphs[0].AddText("Long cell").AddBookmark("LongCellTarget");
            document.AddPageBreak();
            document.AddParagraph("End").AddBookmark("EndTarget");
            document.AddParagraph("Short ").AddField(WordFieldType.PageRef, parameters: new List<string> { "ShortCellTarget" });
            document.AddParagraph("Long ").AddField(WordFieldType.PageRef, parameters: new List<string> { "LongCellTarget" });

            WordFieldUpdateReport report = document.UpdateFields(new WordFieldUpdateOptions { UseLayoutPagination = true }.WithPdfLayoutPagination());

            WordFieldUpdateResult shortCell = report.Results.Single(_ => _.InstructionText.Contains("ShortCellTarget"));
            Assert.Equal(WordFieldUpdateStatus.Updated, shortCell.Status);
            Assert.Equal("1", shortCell.ResultText);
            Assert.Equal(WordFieldEvaluationBasis.LayoutPagination, shortCell.EvaluationBasis);

            WordFieldUpdateResult longCell = report.Results.Single(_ => _.InstructionText.Contains("LongCellTarget"));
            // The bookmarks around the long table are on different pages, so its cell bookmark has no reliable page.
            Assert.Equal(WordFieldUpdateStatus.Skipped, longCell.Status);
        }

        private static Dictionary<string, int> ReadTocEntryPages(SdtBlock block) {
            var pages = new Dictionary<string, int>();
            foreach (Hyperlink hyperlink in block.Descendants<Hyperlink>().Where(_ => !string.IsNullOrEmpty(_.Anchor?.Value))) {
                Assert.Contains(hyperlink.Descendants<FieldCode>(), _ => _.Text.Contains("PAGEREF " + hyperlink.Anchor!.Value, StringComparison.Ordinal));
                var texts = hyperlink.Descendants<Text>().Select(_ => _.Text).ToList();
                pages[texts.First()] = int.Parse(texts.Last());
            }

            return pages;
        }
    }
}
