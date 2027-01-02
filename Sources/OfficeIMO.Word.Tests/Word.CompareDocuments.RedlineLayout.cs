using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void CompareRedlineTracksAnEditedDefaultStyleOverTheOriginalDocumentDefaults() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_redline_style_change");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            foreach (string path in new[] { source, target }) {
                using (WordDocument document = WordDocument.Create(path)) {
                    document.Settings.FontSize = OfficeIMO.OfficeLength.Points(path == source ? 10 : 14);
                    document.AddParagraph(path == source ? "Kept text" : "Kept text and more");
                    document.Save();
                }
                using WordprocessingDocument package = WordprocessingDocument.Open(path, true);
                DefaultParagraphStyle(package).StyleParagraphProperties =
                    new StyleParagraphProperties(new SpacingBetweenLines { After = path == source ? "60" : "240" });
            }

            WordDocumentComparer.Compare(source, target, output, StoryRedlineOptions);

            Assert.Equal(("20", "28", "240"), DefaultStyleLook(output));
            Assert.Equal(("28", "240"), Look(ResolveRedline(output, prefix, accept: true)));
            Assert.Equal(("20", "60"), Look(ResolveRedline(output, prefix, accept: false)));
            AssertValidRedline(output);

            static (string? Size, string? After) Look(string path) {
                (string? defaultSize, string? size, string? after) = DefaultStyleLook(path);
                return (size ?? defaultSize, after);
            }
        }

        private static Style DefaultParagraphStyle(WordprocessingDocument package) =>
            package.MainDocumentPart!.StyleDefinitionsPart!.Styles!.Elements<Style>()
                .Single(style => style.Type?.Value == StyleValues.Paragraph && style.Default?.Value == true);

        private static (string? DefaultSize, string? Size, string? After) DefaultStyleLook(string path) {
            using WordprocessingDocument package = WordprocessingDocument.Open(path, false);
            Style style = DefaultParagraphStyle(package);
            return (package.MainDocumentPart!.StyleDefinitionsPart!.Styles!.DocDefaults?.RunPropertiesDefault?.RunPropertiesBaseStyle?.FontSize?.Val?.Value,
                style.StyleRunProperties?.FontSize?.Val?.Value, style.StyleParagraphProperties?.SpacingBetweenLines?.After?.Value);
        }

        [Fact]
        public void CompareRedlinePairsTheLastSectionsAndTracksTheirPageSetup() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_redline_last_sections");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            using (WordDocument document = WordDocument.Create(source)) {
                document.AddParagraph("Budget figures for the year");
                document.PageSetup.Header!.AddParagraph("Old report");
                document.Save();
            }
            using (WordDocument document = WordDocument.Create(target)) {
                document.AddParagraph("Cover");
                document.PageSetup.Header!.AddParagraph("Cover note");
                WordSection last = document.AddSection();
                last.AddParagraph("Budget figures for the year");
                last.PageSetup.Header!.AddParagraph("New report");
                document.Save();
            }
            using (WordprocessingDocument package = WordprocessingDocument.Open(target, true)) {
                SectionProperties last = package.MainDocumentPart!.Document.Body!.Elements<SectionProperties>().Single();
                last.RemoveAllChildren<PageSize>();
                last.InsertAfter(new PageSize { Width = 15840, Height = 12240, Orient = PageOrientationValues.Landscape }, (OpenXmlElement?)last.GetFirstChild<SectionType>() ?? last.Elements<HeaderReference>().Last());
            }

            WordDocumentComparer.Compare(source, target, output, StoryRedlineOptions);

            using (WordprocessingDocument redline = WordprocessingDocument.Open(output, false)) {
                Header cover = SectionHeaderPart(redline, 0).Header!, report = SectionHeaderPart(redline, 1).Header!;
                Assert.Equal("Cover note", cover.InnerText);
                Assert.Empty(cover.Descendants<InsertedRun>());
                Assert.NotEmpty(report.Descendants<InsertedRun>());
                Assert.NotEmpty(report.Descendants<DeletedRun>());
            }
            using (WordprocessingDocument accepted = OpenResolved(output, accept: true)) {
                Assert.Equal(new[] { "Cover note" }, SectionStoryText<HeaderReference>(accepted, 0, HeaderFooterValues.Default));
                Assert.Equal(new[] { "New report" }, SectionStoryText<HeaderReference>(accepted, 1, HeaderFooterValues.Default));
                Assert.Equal(15840U, LastPageWidth(accepted));
            }
            using (WordprocessingDocument rejected = OpenResolved(output, accept: false)) {
                Assert.Single(rejected.MainDocumentPart!.Document.Body!.Descendants<SectionProperties>());
                Assert.Equal(new[] { "Old report" }, SectionStoryText<HeaderReference>(rejected, 0, HeaderFooterValues.Default));
                using WordprocessingDocument original = WordprocessingDocument.Open(source, false);
                Assert.Equal(LastPageWidth(original), LastPageWidth(rejected));
            }
            AssertValidRedline(output);

            static uint? LastPageWidth(WordprocessingDocument package) =>
                package.MainDocumentPart!.Document.Body!.Elements<SectionProperties>().Single().GetFirstChild<PageSize>()?.Width?.Value;
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void CompareRedlineSwitchesOffPageSetupOnlyOneDocumentNames(bool originalNamesIt) {
            string prefix = Path.Combine(_directoryWithFiles, "compare_redline_unset_page_setup_" + originalNamesIt);
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            foreach ((string path, bool named) in new[] { (source, originalNamesIt), (target, !originalNamesIt) }) {
                using (WordDocument document = WordDocument.Create(path)) {
                    document.AddParagraph("Budget figures for the year");
                    document.Save();
                }
                using WordprocessingDocument package = WordprocessingDocument.Open(path, true);
                SectionProperties section = package.MainDocumentPart!.Document.Body!.Elements<SectionProperties>().Single();
                section.RemoveAllChildren();
                section.Append(new PageSize { Width = 15840, Height = 12240 });
                if (!named) continue;
                section.GetFirstChild<PageSize>()!.Orient = PageOrientationValues.Landscape;
                section.InsertAt(new EndnoteProperties(new NumberingFormat { Val = NumberFormatValues.Decimal }), 0);
                section.InsertAt(new FootnoteProperties(new FootnotePosition { Val = FootnotePositionValues.BeneathText }), 0);
                section.Append(new PageBorders(new TopBorder { Val = BorderValues.Single, Size = 4U, Space = 24U }));
                section.Append(new Columns { ColumnCount = 2, Space = "720" }, new TitlePage(), new DocGrid { Type = DocGridValues.Lines, LinePitch = 312 });
            }

            WordDocumentComparer.Compare(source, target, output, StoryRedlineOptions);

            // Word lays the new page setup over the recorded one, so the side that lacks a setting has to say so.
            using (WordprocessingDocument redline = WordprocessingDocument.Open(output, false)) {
                SectionProperties section = redline.MainDocumentPart!.Document.Body!.Elements<SectionProperties>().Single();
                OpenXmlElement previous = section.GetFirstChild<SectionPropertiesChange>()!.GetFirstChild<PreviousSectionProperties>()!;
                OpenXmlElement unset = originalNamesIt ? section : previous, set = originalNamesIt ? previous : section;
                Assert.False(unset.GetFirstChild<TitlePage>()!.Val!.Value);
                Assert.Equal(1, unset.GetFirstChild<Columns>()!.ColumnCount!.Value);
                Assert.Equal(PageOrientationValues.Portrait, unset.GetFirstChild<PageSize>()!.Orient!.Value);
                Assert.Equal(DocGridValues.Default, unset.GetFirstChild<DocGrid>()!.Type!.Value);
                Assert.Equal(FootnotePositionValues.PageBottom, unset.GetFirstChild<FootnoteProperties>()!.FootnotePosition!.Val!.Value);
                Assert.Equal(NumberFormatValues.LowerRoman, unset.GetFirstChild<EndnoteProperties>()!.NumberingFormat!.Val!.Value);
                Assert.Equal(BorderValues.None, unset.GetFirstChild<PageBorders>()!.TopBorder!.Val!.Value);
                Assert.Null(unset.GetFirstChild<PageBorders>()!.LeftBorder);
                Assert.Equal(2, set.GetFirstChild<Columns>()!.ColumnCount!.Value);
                Assert.Null(set.GetFirstChild<TitlePage>()!.Val);
            }
            AssertValidRedline(output);
        }

        [Theory]
        [InlineData("Old one", "New first|New second|New third")]
        [InlineData("Old one|Old two|Old three", "New first|New second")]
        [InlineData("Kept line|Old two", "Kept line")]
        [InlineData("Kept line", "Kept line|New second|New third")]
        [InlineData("Old one|Kept line|Old three", "Kept line|New first|New second")]
        public void CompareRedlineGivesBackTheParagraphsOfAChangedCell(string original, string edited) {
            string prefix = Path.Combine(_directoryWithFiles, "compare_redline_cell_paragraphs");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            foreach ((string path, string text) in new[] { (source, original), (target, edited) }) {
                using WordDocument document = WordDocument.Create(path);
                WordTable table = document.AddTable(1, 2);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Label";
                string[] lines = text.Split('|');
                table.Rows[0].Cells[1].Paragraphs[0].Text = lines[0];
                foreach (string line in lines.Skip(1)) table.Rows[0].Cells[1].AddParagraph(line);
                foreach (WordParagraph paragraph in table.Rows[0].Cells[1].Paragraphs) paragraph.Bold = true;
                document.Save();
            }

            WordDocumentComparer.Compare(source, target, output, StoryRedlineOptions);

            Assert.Equal(CellLines(target), CellLines(ResolveRedline(output, prefix, accept: true)));
            Assert.Equal(CellLines(source), CellLines(ResolveRedline(output, prefix, accept: false)));
            AssertValidRedline(output);

            static string[] CellLines(string path) {
                using WordprocessingDocument package = WordprocessingDocument.Open(path, false);
                return package.MainDocumentPart!.Document.Body!.Descendants<TableCell>().Last().Elements<Paragraph>()
                    .Select(paragraph => paragraph.InnerText + (paragraph.Descendants<Run>().All(run => run.RunProperties?.Bold != null) ? " bold" : string.Empty)).ToArray();
            }
        }

        [Fact]
        public void CompareRedlineShowsARemovedParagraphAfterTheParagraphsThatReplaceIt() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_redline_replaced_order");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            using (WordDocument document = WordDocument.Create(source)) {
                document.AddParagraph("Walking on imported air");
                document.Save();
            }
            using (WordDocument document = WordDocument.Create(target)) {
                document.AddParagraph("Small Font Size Demo");
                document.AddParagraph("This document demonstrates small text.");
                document.AddParagraph("Small fonts are used in footnotes.");
                document.Save();
            }

            WordDocumentComparer.Compare(source, target, output, StoryRedlineOptions);

            using (WordprocessingDocument redline = WordprocessingDocument.Open(output, false)) {
                List<Paragraph> paragraphs = redline.MainDocumentPart!.Document.Body!.Elements<Paragraph>().ToList();
                Assert.Equal(3, paragraphs.Count);
                Assert.Empty(paragraphs[0].Elements<DeletedRun>());
                Assert.Empty(paragraphs[1].Elements<DeletedRun>());
                Assert.IsType<InsertedRun>(paragraphs[2].ChildElements.First(child => child is InsertedRun or DeletedRun));
                Assert.Equal("Walking on imported air", string.Concat(paragraphs[2].Descendants<DeletedText>().Select(text => text.Text)));
            }
            Assert.Equal(BodyBlocks(source), BodyBlocks(ResolveRedline(output, prefix, accept: false)));
            Assert.Equal(BodyBlocks(target), BodyBlocks(ResolveRedline(output, prefix, accept: true)));
            AssertValidRedline(output);
        }

        [Fact]
        public void CompareRedlineKeepsAnUnchangedPageNumberInAChangedFooter() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_redline_page_number");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            foreach (string path in new[] { source, target }) {
                using (WordDocument document = WordDocument.Create(path)) {
                    document.AddParagraph("Kept text");
                    document.PageSetup.Footer!.AddParagraph("placeholder");
                    document.Save();
                }
                using WordprocessingDocument package = WordprocessingDocument.Open(path, true);
                Paragraph footer = package.MainDocumentPart!.FooterParts.SelectMany(part => part.Footer!.Elements<Paragraph>()).Single(item => item.InnerText == "placeholder");
                footer.RemoveAllChildren<Run>();
                bool edited = path == target;
                footer.Append(new Run(new Text(edited ? "Final report page " : "Draft report page ") { Space = SpaceProcessingModeValues.Preserve }),
                    new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
                    new Run(new FieldCode(" PAGE ") { Space = SpaceProcessingModeValues.Preserve }),
                    new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
                    new Run(new Text(edited ? "2" : "7")),
                    new Run(new FieldChar { FieldCharType = FieldCharValues.End }));
            }

            WordDocumentComparer.Compare(source, target, output, StoryRedlineOptions);

            using (WordprocessingDocument redline = WordprocessingDocument.Open(output, false)) {
                Footer footer = redline.MainDocumentPart!.FooterParts.Select(part => part.Footer!).Single(item => item.InnerText.Contains("report"));
                Assert.Equal("Final", string.Concat(footer.Descendants<InsertedRun>().Select(run => run.InnerText)).Trim());
                Assert.Equal("Draft", string.Concat(footer.Descendants<DeletedRun>().Select(run => run.InnerText)).Trim());
                Assert.Equal(3, footer.Descendants<FieldChar>().Count());
            }
            Assert.Equal("Final report page ", FooterStart(ResolveRedline(output, prefix, accept: true)));
            Assert.Equal("Draft report page ", FooterStart(ResolveRedline(output, prefix, accept: false)));
            AssertValidRedline(output);

            static string FooterStart(string path) {
                using WordprocessingDocument package = WordprocessingDocument.Open(path, false);
                string text = package.MainDocumentPart!.FooterParts.Select(part => part.Footer!.InnerText).Single(item => item.Contains("report"));
                return text.Substring(0, text.IndexOf("page ", StringComparison.Ordinal) + 5);
            }
        }

        [Theory]
        [InlineData("Kept line||Last line", "Kept line|#|Last line")]
        [InlineData("Kept line|Last line", "Kept line#|Last line")]
        [InlineData("Kept line|Last line", "Kept line|New line#|Last line")]
        public void CompareRedlineTakesAnAddedSectionAwayWithItsBreak(string original, string edited) {
            string prefix = Path.Combine(_directoryWithFiles, "compare_redline_added_section");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            WriteBodyLines(source, original);
            WriteBodyLines(target, edited);

            WordDocumentComparer.Compare(source, target, output, StoryRedlineOptions);

            Assert.Equal(edited.Split('|'), ReadBodyLines(ResolveRedline(output, prefix, accept: true)));
            Assert.Equal(original.Split('|'), ReadBodyLines(ResolveRedline(output, prefix, accept: false)));
            AssertValidRedline(output);
        }

        // A line ending with # is the last paragraph of a section.
        private static void WriteBodyLines(string path, string lines) {
            using (WordDocument document = WordDocument.Create(path)) document.Save();
            using WordprocessingDocument package = WordprocessingDocument.Open(path, true);
            Body body = package.MainDocumentPart!.Document.Body!;
            body.RemoveAllChildren<Paragraph>();
            InsertBeforeLastSection(body, lines.Split('|').Select(line => {
                var paragraph = new Paragraph();
                if (line.EndsWith("#", StringComparison.Ordinal)) {
                    paragraph.Append(new ParagraphProperties(new SectionProperties(new PageSize { Width = 15840, Height = 12240 })));
                }
                if (line.TrimEnd('#').Length > 0) paragraph.Append(new Run(new Text(line.TrimEnd('#'))));
                return paragraph;
            }));

            static void InsertBeforeLastSection(Body body, IEnumerable<Paragraph> paragraphs) {
                SectionProperties? last = body.Elements<SectionProperties>().FirstOrDefault();
                foreach (Paragraph paragraph in paragraphs.ToList()) {
                    if (last == null) body.Append(paragraph);
                    else body.InsertBefore(paragraph, last);
                }
            }
        }

        private static string[] ReadBodyLines(string path) {
            using WordprocessingDocument package = WordprocessingDocument.Open(path, false);
            return package.MainDocumentPart!.Document.Body!.Elements<Paragraph>()
                .Select(paragraph => paragraph.InnerText + (paragraph.ParagraphProperties?.SectionProperties == null ? string.Empty : "#")).ToArray();
        }

        [Theory]
        [InlineData("Quarterly budget")]
        [InlineData("Quarterly budget", "")]
        public void CompareRedlineTakesTheRemovedLastSectionsAwayWithTheirBreaks(params string[] edited) {
            string sourcePath = Path.Combine(_directoryWithFiles, $"compare_redline_removed_sections_{edited.Length}_source.docx");
            string targetPath = Path.Combine(_directoryWithFiles, $"compare_redline_removed_sections_{edited.Length}_target.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Quarterly budget");
                document.AddParagraph("Walking on imported air");
                document.AddParagraph("");
                document.AddSection();
                document.AddParagraph("Birds rest in winter");
                document.AddSection();
                document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text("Harvest");
                document.AddParagraph("Rivers freeze early");
                document.Save();
            }
            using (WordDocument document = WordDocument.Create(targetPath)) {
                foreach (string text in edited) document.AddParagraph(text);
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, $"compare_redline_removed_sections_{edited.Length}_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath);

            AssertValidRedline(outputPath);
            using (WordDocument accepted = WordDocument.Load(outputPath)) {
                accepted.AcceptRevisions();
                Assert.Single(accepted.Sections);
                Assert.Equal(edited, accepted.Paragraphs.Select(paragraph => paragraph.Text));
            }
            using (WordDocument rejected = WordDocument.Load(outputPath)) {
                rejected.RejectRevisions();
                Assert.Equal(3, rejected.Sections.Count);
            }
        }

        [Fact]
        public void CompareRedlineKeepsTheFormattingOfTheLastParagraphOnBothSides() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_redline_story_end");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            foreach ((string path, string[] lines, OfficeAlignment alignment) in new[] {
                (source, new[] { "Walking on imported air", "Birds rest in winter", "Rivers freeze early" }, OfficeAlignment.Right),
                (target, new[] { "Quarterly budget", "Approved totals" }, OfficeAlignment.Center) }) {
                using WordDocument document = WordDocument.Create(path);
                foreach (string line in lines) document.AddParagraph(line).Alignment = alignment;
                document.Save();
            }

            WordDocumentComparer.Compare(source, target, output, StoryRedlineOptions);

            Assert.Equal(Lines(target), Lines(ResolveRedline(output, prefix, accept: true)));
            Assert.Equal(Lines(source), Lines(ResolveRedline(output, prefix, accept: false)));
            AssertValidRedline(output);

            static string[] Lines(string path) {
                using WordprocessingDocument package = WordprocessingDocument.Open(path, false);
                return package.MainDocumentPart!.Document.Body!.Elements<Paragraph>()
                    .Select(paragraph => paragraph.InnerText + " " + paragraph.ParagraphProperties?.Justification?.Val?.InnerText).ToArray();
            }
        }

        [Theory]
        [InlineData(1)]
        [InlineData(2)]
        [InlineData(3)]
        [InlineData(5)]
        public void CompareRedlinePutsNewParagraphsBeforeTheOnesTheyReplace(int added) {
            string prefix = Path.Combine(_directoryWithFiles, "compare_redline_replaced_text_" + added);
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            string[] original = { "Comment test", "This file shows how remarks are kept", "Normal text before the remark and after it" };
            string[] edited = new[] { "First entry", "Second entry", "Third entry", "Fourth entry", "Fifth entry" }.Take(added).ToArray();
            foreach ((string path, string[] lines) in new[] { (source, original), (target, edited) }) {
                using WordDocument document = WordDocument.Create(path);
                foreach (string line in lines) document.AddParagraph(line);
                document.Save();
            }

            WordDocumentComparer.Compare(source, target, output, StoryRedlineOptions);

            using (WordprocessingDocument redline = WordprocessingDocument.Open(output, false)) {
                Assert.Equal(string.Concat(edited) + string.Concat(original), redline.MainDocumentPart!.Document.Body!.InnerText);
            }
            Assert.Equal(edited, Lines(ResolveRedline(output, prefix, accept: true)));
            Assert.Equal(original, Lines(ResolveRedline(output, prefix, accept: false)));
            AssertValidRedline(output);

            static string[] Lines(string path) {
                using WordprocessingDocument package = WordprocessingDocument.Open(path, false);
                return package.MainDocumentPart!.Document.Body!.Elements<Paragraph>().Select(paragraph => paragraph.InnerText).ToArray();
            }
        }

        [Fact]
        public void CompareRedlineTracksNoFormattingChangeOnNewParagraphs() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_redline_new_paragraph_formatting");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            foreach ((string path, string[] lines, OfficeAlignment alignment) in new[] {
                (source, new[] { "Walking on imported air", "" }, OfficeAlignment.Right),
                (target, new[] { "Quarterly budget", "", "Approved totals" }, OfficeAlignment.Center) }) {
                using WordDocument document = WordDocument.Create(path);
                foreach (string line in lines) document.AddParagraph(line).Alignment = alignment;
                document.Save();
            }

            WordDocumentComparer.Compare(source, target, output, StoryRedlineOptions);

            using (WordprocessingDocument redline = WordprocessingDocument.Open(output, false)) {
                List<ParagraphProperties> added = redline.MainDocumentPart!.Document.Body!.Elements<Paragraph>().Select(paragraph => paragraph.ParagraphProperties!)
                    .Where(properties => properties.ParagraphMarkRunProperties?.GetFirstChild<Inserted>() != null).ToList();
                Assert.NotEmpty(added);
                Assert.All(added, properties => Assert.Null(properties.ParagraphPropertiesChange));
            }
            AssertValidRedline(output);
        }

        [Fact]
        public void CompareRedlineFormatsTheLastParagraphAsTheEditedEmptyOne() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_redline_end_after_new_paragraphs");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            foreach ((string path, string[] lines, OfficeAlignment alignment) in new[] {
                (source, new[] { "Walking on imported air", "Birds rest in winter", "Rivers freeze early" }, OfficeAlignment.Right),
                (target, new[] { "Quarterly budget", "Signed copies", "Approved totals", "" }, OfficeAlignment.Center) }) {
                using WordDocument document = WordDocument.Create(path);
                foreach (string line in lines) document.AddParagraph(line).Alignment = alignment;
                document.Save();
            }

            WordDocumentComparer.Compare(source, target, output, StoryRedlineOptions);

            using (WordprocessingDocument redline = WordprocessingDocument.Open(output, false)) {
                ParagraphProperties end = redline.MainDocumentPart!.Document.Body!.Elements<Paragraph>().Last().ParagraphProperties!;
                Assert.Equal(JustificationValues.Center, end.Justification!.Val!.Value);
                Assert.Equal(JustificationValues.Right, end.ParagraphPropertiesChange!.ParagraphPropertiesExtended!.Justification!.Val!.Value);
            }
            AssertValidRedline(output);
        }

        [Theory]
        [InlineData("table then blank", "Walking on imported air,Birds rest in winter,Rivers freeze early", "Quarterly budget,|Signed copies|,")]
        [InlineData("blanks around text", ",First,", "Added")]
        [InlineData("removed table", "|Cell|,First,Second", "Added,Another")]
        [InlineData("middle mark", "Hills turn white,Rivers freeze early,Birds rest in winter", "Quarterly budget,Printed twice,")]
        public void CompareRedlineKeepsTheMarkOfTheLastParagraphAndTheEditedFormatting(string name, string original, string edited) {
            string prefix = Path.Combine(_directoryWithFiles, "compare_redline_last_mark_" + name.Replace(' ', '_'));
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            foreach ((string path, string blocks, OfficeAlignment alignment) in new[] { (source, original, OfficeAlignment.Right), (target, edited, OfficeAlignment.Center) }) {
                using WordDocument document = WordDocument.Create(path);
                foreach (string block in blocks.Split(',')) {
                    if (block.StartsWith("|", StringComparison.Ordinal)) document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text = block.Trim('|');
                    else document.AddParagraph(block).Alignment = alignment;
                }
                document.Save();
            }

            WordDocumentComparer.Compare(source, target, output, StoryRedlineOptions);

            using (WordprocessingDocument redline = WordprocessingDocument.Open(output, false)) {
                ParagraphProperties end = redline.MainDocumentPart!.Document.Body!.Elements<Paragraph>().Last().ParagraphProperties!;
                Assert.Null(end.ParagraphMarkRunProperties?.GetFirstChild<Deleted>());
                Assert.Equal(JustificationValues.Center, end.Justification!.Val!.Value);
                Assert.Equal(JustificationValues.Right, end.ParagraphPropertiesChange!.ParagraphPropertiesExtended!.Justification!.Val!.Value);
            }
            // New text before a removed table can't share a paragraph with the text after it, so the last paragraph stays, empty, as in Word.
            string[] accepted = original.StartsWith("|", StringComparison.Ordinal) ? Text(target).Concat(new[] { "" }).ToArray() : Text(target);
            Assert.Equal(accepted, Text(ResolveRedline(output, prefix, accept: true)));
            Assert.Equal(Text(source), Text(ResolveRedline(output, prefix, accept: false)));
            AssertValidRedline(output);

            static string[] Text(string path) {
                using WordprocessingDocument package = WordprocessingDocument.Open(path, false);
                return package.MainDocumentPart!.Document.Body!.Descendants<Paragraph>().Select(paragraph => paragraph.InnerText).ToArray();
            }
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void CompareRedlineKeepsTheFormattingOfAddedAndRemovedCells(bool added) {
            string prefix = Path.Combine(_directoryWithFiles, "compare_redline_cell_formatting_" + (added ? "added" : "removed"));
            string narrow = prefix + "_narrow.docx", wide = prefix + "_wide.docx", output = prefix + "_output.docx";
            foreach ((string path, int columns) in new[] { (narrow, 1), (wide, 2) }) {
                using WordDocument document = WordDocument.Create(path);
                WordTable table = document.AddTable(3, columns);
                for (int row = 0; row < 3; row++) {
                    table.Rows[row].Cells[0].Paragraphs[0].Text = "Kept " + row;
                    if (columns == 1) continue;
                    WordParagraph extra = table.Rows[row].Cells[1].Paragraphs[0];
                    extra.Text = "Extra " + row;
                    extra.Bold = true;
                    extra.Alignment = OfficeAlignment.Center;
                }
                document.AddParagraph("End");
                document.Save();
            }

            WordDocumentComparer.Compare(added ? narrow : wide, added ? wide : narrow, output, StoryRedlineOptions);

            using (WordprocessingDocument redline = WordprocessingDocument.Open(output, false)) {
                List<Paragraph> cells = redline.MainDocumentPart!.Document.Body!.Descendants<Paragraph>().Where(paragraph => paragraph.InnerText.StartsWith("Extra", StringComparison.Ordinal)).ToList();
                Assert.Equal(3, cells.Count);
                Assert.All(cells, paragraph => {
                    Assert.Equal(JustificationValues.Center, paragraph.ParagraphProperties?.Justification?.Val?.Value);
                    Assert.All(paragraph.Descendants<Run>(), run => Assert.NotNull(run.RunProperties?.Bold));
                });
            }
            AssertValidRedline(output);
        }

        [Theory]
        [InlineData("added control", "Kept,End", "Kept,{Name},End")]
        [InlineData("removed control", "{Alpha},{},{Beta},{},End", "Gamma,,Delta,,Epsilon,End")]
        [InlineData("text before a removed control", "{Alpha},{Beta gamma delta},{},End", "Epsilon,Zeta eta theta,End")]
        public void CompareRedlineRestoresTheOriginalAroundContentControls(string name, string original, string edited) {
            string prefix = Path.Combine(_directoryWithFiles, "compare_redline_controls_" + name.Replace(' ', '_'));
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            foreach ((string path, string blocks) in new[] { (source, original), (target, edited) }) {
                using (WordDocument document = WordDocument.Create(path)) document.Save();
                using WordprocessingDocument package = WordprocessingDocument.Open(path, true);
                Body body = package.MainDocumentPart!.Document.Body!;
                body.RemoveAllChildren<Paragraph>();
                SdtContentBlock? content = null;
                foreach (string block in blocks.Split(',')) {
                    bool controlled = block.StartsWith("{", StringComparison.Ordinal);
                    string text = block.Trim('{', '}');
                    var paragraph = text.Length == 0 ? new Paragraph() : new Paragraph(new Run(new Text(text)));
                    if (!controlled) content = null;
                    else if (content == null) {
                        content = new SdtContentBlock();
                        InsertBeforeSection(body, new SdtBlock(new SdtProperties(new Tag { Val = "party" }), content));
                    }
                    if (content != null) content.AppendChild(paragraph);
                    else InsertBeforeSection(body, paragraph);
                }
            }

            WordDocumentComparer.Compare(source, target, output, StoryRedlineOptions);

            Assert.Equal(Shape(source), Shape(ResolveRedline(output, prefix, accept: false)));
            Assert.Equal(Shape(target), Shape(ResolveRedline(output, prefix, accept: true)));
            AssertValidRedline(output);

            static void InsertBeforeSection(Body body, OpenXmlElement block) {
                if (body.LastChild is SectionProperties section) section.InsertBeforeSelf(block);
                else body.AppendChild(block);
            }

            static string[] Shape(string path) {
                using WordprocessingDocument package = WordprocessingDocument.Open(path, false);
                return package.MainDocumentPart!.Document.Body!.Descendants<Paragraph>()
                    .Select(paragraph => paragraph.Ancestors<SdtBlock>().Any() ? "{" + paragraph.InnerText + "}" : paragraph.InnerText).ToArray();
            }
        }

        [Fact]
        public void CompareRedlineLeavesAPictureAloneWhenParagraphsAreAddedAboveIt() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_redline_picture_below_new_text");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            foreach ((string path, bool edited) in new[] { (source, false), (target, true) }) {
                using WordDocument document = WordDocument.Create(path);
                document.AddParagraph("Opening words");
                if (edited) document.AddParagraph("A paragraph that is new");
                else document.AddParagraph("Old one");
                if (edited) document.AddParagraph("And another new one");
                document.AddParagraph("The chart below shows the scores");
                document.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"));
                document.AddParagraph("Closing words");
                document.Save();
            }

            WordDocumentComparer.Compare(source, target, output, StoryRedlineOptions);

            using (WordprocessingDocument redline = WordprocessingDocument.Open(output, false)) {
                var drawing = Assert.Single(redline.MainDocumentPart!.Document.Body!.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>());
                Assert.False(drawing.Ancestors<InsertedRun>().Any() || drawing.Ancestors<DeletedRun>().Any());
            }
            AssertValidRedline(output);
        }

        [Fact]
        public void CompareRedlineKeepsThePictureOfAFirstPageHeaderTheTargetLacksOutOfTheBody() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_redline_hidden_header_picture");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            using (WordDocument document = WordDocument.Create(source)) {
                document.PageSetup.DifferentFirstPage = true;
                document.AddParagraph("Body text");
                RequireSectionHeader(document, 0, HeaderFooterValues.First).AddParagraph().AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"));
                document.Save();
            }
            using (WordDocument document = WordDocument.Create(target)) {
                document.AddParagraph("Body text");
                document.Save();
            }

            WordDocumentComparer.Compare(source, target, output, StoryRedlineOptions);

            using (WordprocessingDocument redline = WordprocessingDocument.Open(output, false)) {
                Assert.Empty(redline.MainDocumentPart!.Document.Body!.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>());
            }
            AssertValidRedline(output);
        }

        [Theory]
        [InlineData("cells", "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w='2000'/><w:gridCol w:w='2000'/><w:gridCol w:w='2000'/><w:gridCol w:w='2000'/></w:tblGrid><w:tr>{Monday}{}{Stretching}{}</w:tr></w:tbl>[End]",
            "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w='2000'/><w:gridCol w:w='2000'/></w:tblGrid><w:tr>{Monday}{Walking}</w:tr></w:tbl>[End]")]
        [InlineData("breaks", "[Quarterly report for the board][End]", "<w:p><w:r><w:t>Chain motor</w:t></w:r><w:br/><w:r><w:t>Made to order</w:t></w:r></w:p>[End]")]
        [InlineData("joined", "[file_144.docx][Justify Alignment Demo][This document demonstrates justified text alignment which spreads text evenly across the full width of the line, creating clean left and right edges that are perfect for formal documents and publications.]",
            "[file_145.docx][Heading 4 Right Italic Demo][Heading 4 style with right alignment and italic formatting.][This creates unique stylized subheadings for document sections.]")]
        [InlineData("symbol", "[Start]<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w='2000'/></w:tblGrid><w:tr><w:tc><w:tcPr/><w:p><w:bookmarkStart w:id='7' w:name='choice'/><w:r><w:sym w:font='Wingdings' w:char='F06F'/></w:r><w:r><w:t>Study</w:t></w:r></w:p></w:tc></w:tr><w:bookmarkEnd w:id='7'/></w:tbl>[End]",
            "[Start][End]")]
        [InlineData("blank before title", "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w='2000'/></w:tblGrid><w:tr>{Monday}</w:tr></w:tbl>[]", "[][Title]")]
        [InlineData("control paragraphs", "[Start]<w:sdt><w:sdtContent>[First line here][Second line here][Third]</w:sdtContent></w:sdt>[End]",
            "[Start]<w:sdt><w:sdtContent>[First line here][Second line changed here][Added][Third][Last]</w:sdtContent></w:sdt>[End]")]
        [InlineData("control field", "[Start]<w:sdt><w:sdtContent><w:p><w:r><w:fldChar w:fldCharType='begin'/></w:r><w:r><w:instrText>PAGEREF one</w:instrText></w:r><w:r><w:fldChar w:fldCharType='separate'/></w:r><w:r><w:t>Overview</w:t></w:r></w:p><w:p><w:r><w:t>Scope</w:t></w:r><w:r><w:fldChar w:fldCharType='end'/></w:r></w:p></w:sdtContent></w:sdt>[End]",
            "[Start]<w:sdt><w:sdtContent><w:p><w:r><w:fldChar w:fldCharType='begin'/></w:r><w:r><w:instrText>PAGEREF two</w:instrText></w:r><w:r><w:fldChar w:fldCharType='separate'/></w:r><w:r><w:t>Summary</w:t></w:r></w:p>[Details]<w:p><w:r><w:t>Scope</w:t></w:r><w:r><w:fldChar w:fldCharType='end'/></w:r></w:p></w:sdtContent></w:sdt>[End]")]
        [InlineData("control table", "[Start]<w:sdt><w:sdtContent>[Hours]<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w='2000'/></w:tblGrid><w:tr>{Monday}</w:tr></w:tbl>[Note]</w:sdtContent></w:sdt>[End]",
            "[Start]<w:sdt><w:sdtContent>[Hours]<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w='2000'/></w:tblGrid><w:tr>{Tuesday}</w:tr><w:tr>{Friday}</w:tr></w:tbl>[Note changed]</w:sdtContent></w:sdt>[End]")]
        public void CompareRedlineGivesTheOriginalBackWhenRejected(string name, string original, string edited) {
            string prefix = Path.Combine(_directoryWithFiles, "compare_redline_gives_back_" + name);
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            foreach ((string path, string blocks) in new[] { (source, original), (target, edited) }) {
                using (WordDocument document = WordDocument.Create(path)) document.Save();
                using WordprocessingDocument package = WordprocessingDocument.Open(path, true);
                string content = blocks.Replace("[", "<w:p><w:r><w:t>").Replace("]", "</w:t></w:r></w:p>").Replace("{", "<w:tc><w:tcPr/><w:p><w:r><w:t>").Replace("}", "</w:t></w:r></w:p></w:tc>");
                package.MainDocumentPart!.Document.Body = new Body("<w:body xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main'>" + content + "</w:body>");
            }

            WordDocumentComparer.Compare(source, target, output, StoryRedlineOptions);

            Assert.Equal(BlocksOf(source), BlocksOf(ResolveRedline(output, prefix, accept: false)));
            // Accepting leaves a removed cell empty, as in Word's compare.
            if (name != "cells") Assert.Equal(BlocksOf(target), BlocksOf(ResolveRedline(output, prefix, accept: true)));
            // Word shows a break outside a run, but no change can be tracked on it.
            using WordprocessingDocument redline = WordprocessingDocument.Open(output, false);
            Assert.All(redline.MainDocumentPart!.Document.Body!.Descendants().Where(element => element.LocalName == "br"), content => Assert.IsType<Run>(content.Parent));
        }

        [Fact]
        public void CompareRedlineTracksTheFormattingOfTextBesideABareBreak() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_redline_bare_break_format");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            foreach ((string path, string bold) in new[] { (source, ""), (target, "<w:rPr><w:b/></w:rPr>") }) {
                using (WordDocument document = WordDocument.Create(path)) document.Save();
                using WordprocessingDocument package = WordprocessingDocument.Open(path, true);
                package.MainDocumentPart!.Document.Body = new Body("<w:body xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main'><w:p><w:br/><w:r>" + bold +
                    "<w:t>Made to order</w:t></w:r></w:p><w:p><w:r><w:t>End</w:t></w:r></w:p></w:body>");
            }

            WordDocumentComparer.Compare(source, target, output, StoryRedlineOptions);

            using WordprocessingDocument rejected = WordprocessingDocument.Open(ResolveRedline(output, prefix, accept: false), false);
            Assert.Empty(rejected.MainDocumentPart!.Document.Body!.Descendants<Bold>());
        }

        [Fact]
        public void CompareRedlineRestoresTheSecondPictureOfARun() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_redline_second_picture");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            foreach ((string path, string second) in new[] { (source, "EvotecLogo.png"), (target, "Kulek.jpg") }) {
                using (WordDocument document = WordDocument.Create(path)) {
                    WordParagraph paragraph = document.AddParagraph("Both pictures ");
                    paragraph.AddImage(Path.Combine(_directoryWithImages, "Kulek.jpg"));
                    paragraph.AddImage(Path.Combine(_directoryWithImages, second));
                    document.Save();
                }
                using WordprocessingDocument package = WordprocessingDocument.Open(path, true);
                List<Run> runs = package.MainDocumentPart!.Document.Body!.Descendants<Run>().Where(run => run.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Any()).ToList();
                foreach (Run run in runs.Skip(1)) {
                    foreach (var drawing in run.Elements<DocumentFormat.OpenXml.Wordprocessing.Drawing>().ToList()) { drawing.Remove(); runs[0].Append(drawing); }
                }
            }

            WordDocumentComparer.Compare(source, target, output, StoryRedlineOptions);

            Assert.Equal(PictureTypes(source), PictureTypes(ResolveRedline(output, prefix, accept: false)));
            Assert.Equal(PictureTypes(target), PictureTypes(ResolveRedline(output, prefix, accept: true)));

            static string[] PictureTypes(string path) {
                using WordprocessingDocument package = WordprocessingDocument.Open(path, false);
                return package.MainDocumentPart!.Document.Body!.Descendants<DocumentFormat.OpenXml.Drawing.Blip>()
                    .Select(blip => package.MainDocumentPart.GetPartById(blip.Embed!.Value!).ContentType).ToArray();
            }
        }

        [Theory]
        [InlineData("none", "")]
        [InlineData("text", "<w:r><w:t/></w:r>")]
        [InlineData("block", "<w:p><w:r><w:t xml:space='preserve'> </w:t></w:r></w:p>")]
        [InlineData("break", "<w:p><w:r><w:br/></w:r></w:p>")]
        public void CompareRedlineKeepsAnEmptyContentControlThatWasFilledIn(string name, string empty) {
            string prefix = Path.Combine(_directoryWithFiles, "compare_redline_filled_control_" + name);
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            bool block = empty.StartsWith("<w:p>", StringComparison.Ordinal);
            foreach ((string path, string content) in new[] { (source, empty), (target, block ? "<w:p><w:r><w:t>Anna</w:t></w:r></w:p>" : "<w:r><w:t>Anna</w:t></w:r>") }) {
                using (WordDocument document = WordDocument.Create(path)) document.Save();
                using WordprocessingDocument package = WordprocessingDocument.Open(path, true);
                package.MainDocumentPart!.Document.Body = new Body("<w:body xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main'><w:p><w:r><w:t xml:space='preserve'>Name: </w:t></w:r>" + (block ? "</w:p>" : "") +
                    "<w:sdt><w:sdtPr><w:tag w:val='name'/><w:id w:val='77'/></w:sdtPr><w:sdtContent>" + content + "</w:sdtContent></w:sdt>" + (block ? "" : "</w:p>") + "<w:p><w:r><w:t>End</w:t></w:r></w:p></w:body>");
            }

            WordDocumentComparer.Compare(source, target, output, StoryRedlineOptions);

            using WordprocessingDocument rejected = WordprocessingDocument.Open(ResolveRedline(output, prefix, accept: false), false);
            Assert.Equal("", Assert.Single(rejected.MainDocumentPart!.Document.Body!.Descendants<SdtElement>()).InnerText.Trim());
        }

        [Fact]
        public void CompareRedlineGivesAMergedCellItsMergeBack() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_redline_merged_cell");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            static string Cell(string text, string merge = "") => "<w:tc><w:tcPr>" + merge + "</w:tcPr><w:p><w:r><w:t>" + text + "</w:t></w:r></w:p></w:tc>";
            foreach ((string path, string rows) in new[] {
                (source, "<w:tr>" + Cell("Monday") + Cell("Walking", "<w:vMerge w:val='restart'/>") + "</w:tr><w:tr>" + Cell("Tuesday") + Cell("Swimming", "<w:vMerge/>") + "</w:tr>"),
                (target, "<w:tr>" + Cell("Monday") + Cell("Walking") + "</w:tr><w:tr>" + Cell("Tuesday") + "</w:tr>") }) {
                using (WordDocument document = WordDocument.Create(path)) document.Save();
                using WordprocessingDocument package = WordprocessingDocument.Open(path, true);
                package.MainDocumentPart!.Document.Body = new Body("<w:body xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main'><w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w='2000'/><w:gridCol w:w='2000'/></w:tblGrid>" +
                    rows + "</w:tbl><w:p><w:r><w:t>End</w:t></w:r></w:p></w:body>");
            }

            WordDocumentComparer.Compare(source, target, output, StoryRedlineOptions);

            Assert.Equal(Merges(source), Merges(ResolveRedline(output, prefix, accept: false)));

            static string[] Merges(string path) {
                using WordprocessingDocument package = WordprocessingDocument.Open(path, false);
                return package.MainDocumentPart!.Document.Body!.Descendants<TableCell>().Select(cell => cell.InnerText + ":" +
                    (cell.TableCellProperties?.VerticalMerge is { } merge ? merge.Val?.InnerText ?? "continue" : "none")).ToArray();
            }
        }

        [Fact]
        public void CompareRedlineTakesTheTableOfAReplacedFootnoteAway() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_redline_footnote_table");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            foreach ((string path, string text, string note, bool first) in new[] {
                (source, "Human values are part of the early design phases", "Friedman and Hendry, 2019", false), (target, "Municipal waste collection starts on Monday", "Council decision 12", true) }) {
                using (WordDocument document = WordDocument.Create(path)) {
                    if (first) document.AddParagraph(text).AddFootnote(note);
                    document.AddParagraph("Shared closing paragraph of both documents");
                    if (!first) document.AddParagraph(text).AddFootnote(note);
                    document.AddParagraph("End");
                    document.Save();
                }
                if (first) continue;
                using WordprocessingDocument package = WordprocessingDocument.Open(path, true);
                Footnote holder = package.MainDocumentPart!.FootnotesPart!.Footnotes!.Elements<Footnote>().Single(item => item.InnerText.Contains(note));
                holder.PrependChild(new Table("<w:tbl xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main'><w:tblPr/><w:tblGrid><w:gridCol w:w='2000'/></w:tblGrid>" +
                    "<w:tr><w:tc><w:tcPr/><w:p><w:r><w:t>Sources</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"));
            }

            WordDocumentComparer.Compare(source, target, output, StoryRedlineOptions);

            using (WordprocessingDocument accepted = WordprocessingDocument.Open(ResolveRedline(output, prefix, accept: true), false)) {
                Assert.Empty(ShownNote(accepted).Descendants<Table>());
            }
            using WordprocessingDocument rejected = WordprocessingDocument.Open(ResolveRedline(output, prefix, accept: false), false);
            Assert.Equal("Sources", Assert.Single(ShownNote(rejected).Descendants<Table>()).InnerText);

            static Footnote ShownNote(WordprocessingDocument package) {
                MainDocumentPart main = package.MainDocumentPart!;
                long id = main.Document.Body!.Descendants<FootnoteReference>().Single().Id!.Value;
                return main.FootnotesPart!.Footnotes!.Elements<Footnote>().Single(item => item.Id!.Value == id);
            }
        }

        [Fact]
        public void CompareRedlineGivesAReplacedPictureBackInItsOwnParagraph() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_redline_picture_own_paragraph");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            foreach ((string path, string image, string[] texts) in new[] {
                (source, "EvotecLogo.png", new[] { "Scatterplot of practice prevalence", "Each circle is one practice", "", "Correlation of screening" }),
                (target, "Kulek.jpg", new[] { "", "Privacy notice", "How we use pupil information" }) }) {
                using WordDocument document = WordDocument.Create(path);
                foreach (string text in texts) {
                    WordParagraph paragraph = document.AddParagraph(text);
                    if (text.Length == 0) paragraph.AddImage(Path.Combine(_directoryWithImages, image));
                }
                document.Save();
            }

            WordDocumentComparer.Compare(source, target, output, StoryRedlineOptions);

            Assert.Equal(BlocksOf(source), BlocksOf(ResolveRedline(output, prefix, accept: false)));
        }

        [Fact]
        public void CompareRedlineKeepsARemovedFootnoteWhoseNumberTheEditedDocumentUses() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_redline_reused_footnote");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            foreach ((string path, string text, string note, bool first) in new[] {
                (source, "Human values are part of the early design phases", "Friedman and Hendry, 2019", false), (target, "Municipal waste collection starts on Monday", "Council decision 12", true) }) {
                using WordDocument document = WordDocument.Create(path);
                if (first) document.AddParagraph(text).AddFootnote(note);
                document.AddParagraph("Shared closing paragraph of both documents");
                if (!first) document.AddParagraph(text).AddFootnote(note);
                document.AddParagraph("End");
                document.Save();
            }

            WordDocumentComparer.Compare(source, target, output, StoryRedlineOptions);

            Assert.Equal(new[] { "Friedman and Hendry, 2019" }, Notes(ResolveRedline(output, prefix, accept: false)));
            Assert.Equal(new[] { "Council decision 12" }, Notes(ResolveRedline(output, prefix, accept: true)));

            static string[] Notes(string path) {
                using WordprocessingDocument package = WordprocessingDocument.Open(path, false);
                MainDocumentPart main = package.MainDocumentPart!;
                return main.Document.Body!.Descendants<FootnoteReference>().Select(reference =>
                    main.FootnotesPart!.Footnotes!.Elements<Footnote>().Single(note => note.Id!.Value == reference.Id!.Value).InnerText.Trim()).ToArray();
            }
        }

        [Fact]
        public void CompareRedlineKeepsHeadersTheEditedDocumentDoesNotShow() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_redline_hidden_headers");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            foreach ((string path, string text) in new[] { (source, "Annual maintenance plan"), (target, "Annual maintenance schedule") }) {
                using WordDocument document = WordDocument.Create(path);
                document.AddParagraph(text);
                document.Save();
            }
            using (WordprocessingDocument package = WordprocessingDocument.Open(source, true)) {
                MainDocumentPart main = package.MainDocumentPart!;
                SectionProperties section = main.Document.Body!.Elements<SectionProperties>().Single();
                section.RemoveAllChildren<HeaderReference>();
                section.RemoveAllChildren<TitlePage>();
                foreach ((HeaderFooterValues type, string text) in new[] { (HeaderFooterValues.Even, "Even pages"), (HeaderFooterValues.First, "First page") }) {
                    HeaderPart part = main.AddNewPart<HeaderPart>();
                    part.Header = new Header(new Paragraph(new Run(new Text(text))));
                    section.PrependChild(new HeaderReference { Type = type, Id = main.GetIdOfPart(part) });
                }
                Settings settings = main.DocumentSettingsPart!.Settings!;
                settings.RemoveAllChildren<EvenAndOddHeaders>();
                settings.PrependChild(new EvenAndOddHeaders());
            }

            WordDocumentComparer.Compare(source, target, output, StoryRedlineOptions);

            using WordprocessingDocument redline = WordprocessingDocument.Open(output, false);
            MainDocumentPart story = redline.MainDocumentPart!;
            SectionProperties last = story.Document.Body!.Elements<SectionProperties>().Single();
            string Deleted(HeaderFooterValues type) => string.Concat(((HeaderPart)story.GetPartById(
                last.Elements<HeaderReference>().Single(reference => reference.Type!.Value == type).Id!)).Header!.Descendants<DeletedText>().Select(text => text.Text));
            Assert.Equal("Even pages", Deleted(HeaderFooterValues.Even));
            Assert.Equal("First page", Deleted(HeaderFooterValues.First));
            Assert.Single(story.DocumentSettingsPart!.Settings!.Elements<EvenAndOddHeaders>());
            // Word gives a document with any header or footer both default ones.
            Assert.Contains(last.Elements<HeaderReference>(), reference => reference.Type!.Value == HeaderFooterValues.Default);
            Assert.Contains(last.Elements<FooterReference>(), reference => reference.Type!.Value == HeaderFooterValues.Default);
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void CompareRedlineKeepsEachSectionsHeadersOnEvenPages(bool settingsPart) {
            string prefix = Path.Combine(_directoryWithFiles, "compare_redline_even_sections_" + settingsPart);
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            foreach (string path in new[] { source, target }) {
                bool edited = path == target;
                using var package = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document);
                MainDocumentPart main = package.AddMainDocumentPart();
                string Header(string text) {
                    HeaderPart part = main.AddNewPart<HeaderPart>();
                    part.Header = new Header(new Paragraph(new Run(new Text(text))));
                    return main.GetIdOfPart(part);
                }
                SectionProperties Section(string even, string normal) {
                    var section = new SectionProperties(new HeaderReference { Type = HeaderFooterValues.Default, Id = Header(normal) });
                    if (!edited) section.PrependChild(new HeaderReference { Type = HeaderFooterValues.Even, Id = Header(even) });
                    return section;
                }
                main.Document = new Document(new Body(
                    new Paragraph(new ParagraphProperties(Section("Even one", edited ? "New one" : "Odd one")), new Run(new Text("First"))),
                    new Paragraph(new Run(new Text("Second"))), Section("Even two", edited ? "New two" : "Odd two")));
                if (!edited) main.AddNewPart<DocumentSettingsPart>().Settings = new Settings(new EvenAndOddHeaders());
                else if (settingsPart) main.AddNewPart<DocumentSettingsPart>().Settings = new Settings();
            }

            WordDocumentComparer.Compare(source, target, output, StoryRedlineOptions);

            // Separate even pages stay on, so accepting leaves the edited header there and rejecting brings back the original's.
            Assert.Equal(new[] { "New one", "New two" }, EvenHeaders(ResolveRedline(output, prefix, true)));
            Assert.Equal(new[] { "Even one", "Even two" }, EvenHeaders(ResolveRedline(output, prefix, false)));

            static string[] EvenHeaders(string path) {
                using var package = WordprocessingDocument.Open(path, false);
                MainDocumentPart main = package.MainDocumentPart!;
                Assert.Single(main.DocumentSettingsPart!.Settings!.Elements<EvenAndOddHeaders>());
                return main.Document.Body!.Descendants<SectionProperties>().Select(section => ((HeaderPart)main.GetPartById(section.Elements<HeaderReference>()
                    .Single(reference => reference.Type!.Value == HeaderFooterValues.Even).Id!)).Header!.InnerText).ToArray();
            }
        }

        [Theory]
        [InlineData("added section")]
        [InlineData("blank even header")]
        [InlineData("empty table")]
        [InlineData("same text in bold")]
        public void CompareRedlineShowsTheEditedHeaderOnEvenPages(string scenario) {
            string prefix = Path.Combine(_directoryWithFiles, "compare_redline_even_" + scenario.Replace(' ', '_'));
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            foreach (string path in new[] { source, target }) {
                bool edited = path == target;
                using var package = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document);
                MainDocumentPart main = package.AddMainDocumentPart();
                HeaderReference Reference(HeaderFooterValues type, params OpenXmlElement[] content) {
                    HeaderPart part = main.AddNewPart<HeaderPart>();
                    part.Header = new Header(content);
                    return new HeaderReference { Type = type, Id = main.GetIdOfPart(part) };
                }
                static Paragraph Line(string text, bool bold = false) => new(new Run(new RunProperties(bold ? new Bold() : new NoProof()), new Text(text)));
                OpenXmlElement[] normal = !edited ? new OpenXmlElement[] { Line("Odd pages") } : scenario switch {
                    "empty table" => new OpenXmlElement[] {
                        new Table(new TableProperties(new TableBorders(new TopBorder { Val = BorderValues.Single, Size = 8 })),
                            new TableGrid(new GridColumn { Width = "4500" }), new TableRow(new TableCell(new Paragraph()))), new Paragraph() },
                    "same text in bold" => new OpenXmlElement[] { Line("Even pages", bold: true) },
                    _ => new OpenXmlElement[] { Line("Every page") }
                };
                var first = new SectionProperties(Reference(HeaderFooterValues.Default, normal));
                if (!edited) first.PrependChild(Reference(HeaderFooterValues.Even, Line("Even pages")));
                var body = new Body();
                if (scenario == "blank even header" || scenario == "added section" && edited) {
                    var second = new SectionProperties();
                    if (scenario == "blank even header" && edited) second.Append(Reference(HeaderFooterValues.Even, new Paragraph()));
                    body.Append(new Paragraph(new ParagraphProperties(first), new Run(new Text(scenario == "added section" ? "Foreword" : "Opening chapter"))));
                    body.Append(new Paragraph(new Run(new Text("Closing chapter"))), second);
                } else body.Append(new Paragraph(new Run(new Text("Closing chapter"))), first);
                main.Document = new Document(body);
                main.AddNewPart<DocumentSettingsPart>().Settings = edited ? new Settings() : new Settings(new EvenAndOddHeaders());
            }

            WordDocumentComparer.Compare(source, target, output, StoryRedlineOptions);

            Assert.Equal(EvenPages(target, HeaderFooterValues.Default), EvenPages(ResolveRedline(output, prefix, true), HeaderFooterValues.Even));
            Assert.Equal(EvenPages(source, HeaderFooterValues.Even), EvenPages(ResolveRedline(output, prefix, false), HeaderFooterValues.Even));

            // What each section shows, taking over an earlier section's header when it names none.
            static string[] EvenPages(string path, HeaderFooterValues type) {
                using var package = WordprocessingDocument.Open(path, false);
                MainDocumentPart main = package.MainDocumentPart!;
                string shown = string.Empty;
                return main.Document.Body!.Descendants<SectionProperties>().Select(section => {
                    if (section.Elements<HeaderReference>().SingleOrDefault(reference => reference.Type!.Value == type)?.Id is { } id) {
                        Header header = ((HeaderPart)main.GetPartById(id!)).Header!;
                        shown = $"{header.InnerText}, {header.Descendants<Table>().Count()} tables, {header.Descendants<Bold>().Count()} bold";
                    }
                    return shown;
                }).ToArray();
            }
        }

        [Theory]
        [InlineData("table")]
        [InlineData("table and picture")]
        [InlineData("picture")]
        [InlineData("page break")]
        public void CompareRedlineDoesNotPairUnrelatedBlankParagraphs(string beside) {
            string prefix = Path.Combine(_directoryWithFiles, "compare_redline_unrelated_blank_" + beside.Replace(' ', '_'));
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            using (WordDocument document = WordDocument.Create(source)) {
                if (beside.StartsWith("table", StringComparison.Ordinal)) document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text = "Subcontractors";
                if (beside == "picture") document.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "Kulek.jpg"));
                if (beside == "page break") {
                    document.AddParagraph("Visitors reported shorter queues");
                    document.AddPageBreak();
                } else {
                    document.AddParagraph();
                }
                if (!beside.StartsWith("table", StringComparison.Ordinal)) document.AddParagraph("Primary care reaches more people");
                document.Save();
            }
            using (WordDocument document = WordDocument.Create(target)) {
                if (beside == "table and picture") document.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "Kulek.jpg"));
                if (beside == "page break") {
                    document.AddParagraph("Send this form every quarter");
                    document.AddPageBreak();
                } else {
                    document.AddParagraph();
                }
                document.AddParagraph("Ballooning over the lake");
                document.AddParagraph("Winter flights start in December");
                document.Save();
            }

            WordDocumentComparer.Compare(source, target, output);

            // Nothing is alike, so what was added stays together and no break or blank line holds the two documents together.
            string[] blocks = Blocks(output);
            int firstRemoved = Array.FindIndex(blocks, block => block.StartsWith("removed", StringComparison.Ordinal));
            Assert.True(firstRemoved > Array.LastIndexOf(blocks, "added"), string.Join(", ", blocks));
            Assert.DoesNotContain(blocks.Take(blocks.Length - 1), block => block == "kept");
            AssertValidRedline(output);
            Assert.Equal(Texts(source), Texts(ResolveRedline(output, prefix, false)));
            Assert.Equal(Texts(target), Texts(ResolveRedline(output, prefix, true)));

            static string[] Blocks(string path) {
                using WordprocessingDocument package = WordprocessingDocument.Open(path, false);
                return package.MainDocumentPart!.Document.Body!.ChildElements.Where(block => block is Paragraph or Table).Select(block => {
                    if (block is Table table) return table.Descendants<Deleted>().Any() ? "removed table" : "kept";
                    ParagraphMarkRunProperties? mark = ((Paragraph)block).ParagraphProperties?.ParagraphMarkRunProperties;
                    return mark?.GetFirstChild<Inserted>() != null ? "added" : mark?.GetFirstChild<Deleted>() != null ? "removed" : "kept";
                }).ToArray();
            }

            static string[] Texts(string path) {
                using WordprocessingDocument package = WordprocessingDocument.Open(path, false);
                return package.MainDocumentPart!.Document.Body!.ChildElements.Where(block => block is Paragraph or Table)
                    .Select(block => block.LocalName + ":" + block.InnerText + (block.Descendants<Break>().Any() ? "<break>" : "") + (block.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Any() ? "<picture>" : "")).ToArray();
            }
        }

        [Fact]
        public void CompareRedlineFitsRowsOfBothTablesIntoOneGrid() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_redline_table_grid");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            Write(source, new[] { 500, 500, 1000, 2000 }, ("Ladder", 3), ("Portable pump", 2), ("Hose reel", 1), ("Generator", 3));
            Write(target, new[] { 2000, 2000 }, ("Ladder", 1), ("Generator", 1));

            WordDocumentComparer.Compare(source, target, output);

            // The removed rows keep the edges their cells had, at 1000 and 500, beside the rows of the edited table.
            Assert.Equal(new[] { "Ladder 2000", "Portable pump 1000", "Hose reel 500", "Generator 2000" }, Rows(output, 4000));
            AssertValidRedline(output);
            string rejected = ResolveRedline(output, prefix, false);
            Assert.Equal(Rows(source, 4000), Rows(rejected, 4000));
            Assert.Equal(Spans(source), Spans(rejected));
            Assert.Equal(Rows(target, 4000), Rows(ResolveRedline(output, prefix, true), 4000));

            static void Write(string path, int[] columns, params (string Name, int Span)[] rows) {
                using (WordDocument document = WordDocument.Create(path)) {
                    document.AddParagraph("Equipment");
                    document.AddParagraph("Checked in spring");
                    document.Save();
                }
                using WordprocessingDocument package = WordprocessingDocument.Open(path, true);
                var table = new Table(new TableProperties(new TableWidth { Width = "4000", Type = TableWidthUnitValues.Dxa }),
                    new TableGrid(columns.Select(width => new GridColumn { Width = width.ToString() })));
                foreach ((string name, int span) in rows) {
                    table.Append(new TableRow(Cell(name, columns.Take(span)), Cell(name + " store", columns.Skip(span))));
                }
                package.MainDocumentPart!.Document.Body!.Elements<Paragraph>().First().InsertAfterSelf(table);

                static TableCell Cell(string text, IEnumerable<int> covered) {
                    var properties = new TableCellProperties(new TableCellWidth { Width = covered.Sum().ToString(), Type = TableWidthUnitValues.Dxa });
                    if (covered.Count() > 1) properties.Append(new GridSpan { Val = covered.Count() });
                    return new TableCell(properties, new Paragraph(new Run(new Text(text))));
                }
            }

            // Each row's text with the place its second cell starts at by the grid; every row has to end where the grid does.
            static string[] Rows(string path, int width) {
                using WordprocessingDocument package = WordprocessingDocument.Open(path, false);
                Table table = package.MainDocumentPart!.Document.Body!.Elements<Table>().Single();
                int[] columns = table.GetFirstChild<TableGrid>()!.Elements<GridColumn>().Select(column => int.Parse(column.Width!.Value!)).ToArray();
                return table.Elements<TableRow>().Select(row => {
                    int[] spans = row.Elements<TableCell>().Select(cell => cell.TableCellProperties?.GridSpan?.Val?.Value ?? 1).ToArray();
                    Assert.Equal(columns.Length, spans.Sum());
                    Assert.Equal(width, columns.Sum());
                    return row.Elements<TableCell>().First().InnerText + " " + columns.Take(spans[0]).Sum();
                }).ToArray();
            }

            static string[] Spans(string path) {
                using WordprocessingDocument package = WordprocessingDocument.Open(path, false);
                return package.MainDocumentPart!.Document.Body!.Descendants<TableCell>().Select(cell => cell.TableCellProperties?.GridSpan?.Val?.InnerText ?? "1").ToArray();
            }
        }

        [Theory]
        [InlineData("2147483647", "1")]
        [InlineData("2000", "2147483647")]
        public void CompareRedlineAcceptsTablesWithImpossibleColumns(string width, string span) {
            string prefix = Path.Combine(_directoryWithFiles, "compare_redline_table_impossible_" + width);
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            Write(source, "Ladder", "Portable pump", "Generator");
            Write(target, "Ladder", "Generator");

            WordDocumentComparer.Compare(source, target, output);

            using WordprocessingDocument redline = WordprocessingDocument.Open(output, false);
            Assert.Equal(3, redline.MainDocumentPart!.Document.Body!.Descendants<TableRow>().Count());

            void Write(string path, params string[] names) {
                using (WordDocument document = WordDocument.Create(path)) {
                    document.AddParagraph("Equipment");
                    document.Save();
                }
                using WordprocessingDocument package = WordprocessingDocument.Open(path, true);
                var table = new Table(new TableProperties(), new TableGrid(new GridColumn { Width = width }, new GridColumn { Width = width }));
                foreach (string name in names) {
                    table.Append(new TableRow(new[] { name, name + " store" }.Select(text => new TableCell(
                        new TableCellProperties(new GridSpan { Val = int.Parse(span) }), new Paragraph(new Run(new Text(text)))))));
                }
                package.MainDocumentPart!.Document.Body!.Elements<Paragraph>().First().InsertAfterSelf(table);
            }
        }

        [Fact]
        public void CompareRedlineLinesUpRowsThatGetRemovedCellsBack() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_redline_table_removed_cells");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            Write(source, new[] { 1000, 1500, 700, 800 }, TableWidthUnitValues.Pct, 4);
            Write(target, new[] { 1500, 2500 }, TableWidthUnitValues.Dxa, 2);

            WordDocumentComparer.Compare(source, target, output);

            using (WordprocessingDocument package = WordprocessingDocument.Open(output, false)) {
                Table table = package.MainDocumentPart!.Document.Body!.Elements<Table>().Single();
                int[] columns = table.GetFirstChild<TableGrid>()!.Elements<GridColumn>().Select(column => int.Parse(column.Width!.Value!)).ToArray();
                // The cells ask for other widths in every row, but each row keeps the columns the original had.
                foreach (TableRow row in table.Elements<TableRow>()) {
                    int column = 0;
                    var edges = new List<int>();
                    foreach (TableCell cell in row.Elements<TableCell>()) {
                        column += cell.TableCellProperties?.GridSpan?.Val?.Value ?? 1;
                        edges.Add(columns.Take(column).Sum());
                    }
                    Assert.Equal(new[] { 1000, 2500, 3200, 4000 }, edges);
                }
            }
            AssertValidRedline(output);

            static void Write(string path, int[] columns, TableWidthUnitValues unit, int cells) {
                using (WordDocument document = WordDocument.Create(path)) {
                    document.AddParagraph("Stock");
                    document.AddParagraph("Counted in spring");
                    document.Save();
                }
                using WordprocessingDocument package = WordprocessingDocument.Open(path, true);
                var table = new Table(new TableProperties(new TableWidth { Width = "4000", Type = TableWidthUnitValues.Dxa }),
                    new TableGrid(columns.Select(width => new GridColumn { Width = width.ToString() })));
                int asked = 300;
                foreach (string name in new[] { "Ladder", "Portable pump", "Generator" }) {
                    var row = new TableRow();
                    foreach (string part in new[] { "", " store", " shelf", " count" }.Take(cells)) {
                        row.Append(new TableCell(new TableCellProperties(new TableCellWidth { Width = (asked += 170).ToString(), Type = unit }),
                            new Paragraph(new Run(new Text(name + part)))));
                    }
                    table.Append(row);
                }
                package.MainDocumentPart!.Document.Body!.Elements<Paragraph>().First().InsertAfterSelf(table);
            }
        }

        [Theory]
        [InlineData("borders", 1)]
        [InlineData("layout", 3)]
        [InlineData("style", 3)]
        public void CompareRedlineShowsRemovedRowsInTheOriginalsKindOfTable(string difference, int expectedTables) {
            string prefix = Path.Combine(_directoryWithFiles, "compare_redline_table_kind_" + difference);
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            foreach (string path in new[] { source, target }) {
                bool edited = path == target;
                using (WordDocument document = WordDocument.Create(path)) {
                    document.AddParagraph("Equipment");
                    document.AddParagraph("Checked in spring");
                    document.Save();
                }
                using WordprocessingDocument package = WordprocessingDocument.Open(path, true);
                MainDocumentPart main = package.MainDocumentPart!;
                main.StyleDefinitionsPart!.Styles!.Append(new Style(new StyleName { Val = "Inventory" }) { Type = StyleValues.Table, StyleId = "Inventory", CustomStyle = true });
                var properties = new TableProperties();
                if (difference == "style" && !edited) properties.Append(new TableStyle { Val = "Inventory" });
                properties.Append(new TableWidth { Width = "0", Type = TableWidthUnitValues.Auto });
                if (difference == "borders" && !edited) properties.Append(new TableBorders(new TopBorder { Val = BorderValues.Single, Size = 8 }));
                if (difference == "layout" && !edited) properties.Append(new DocumentFormat.OpenXml.Wordprocessing.TableLayout { Type = TableLayoutValues.Fixed });
                var table = new Table(properties, new TableGrid(new GridColumn { Width = edited ? "2000" : "3000" }, new GridColumn { Width = "2000" }));
                foreach (string name in edited ? new[] { "Ladder", "Generator" } : new[] { "Ladder", "Portable pump", "Hose reel", "Generator" }) {
                    table.Append(new TableRow(new TableCell(new Paragraph(new Run(new Text(name)))), new TableCell(new Paragraph(new Run(new Text(name + " store"))))));
                }
                main.Document.Body!.Elements<Paragraph>().First().InsertAfterSelf(table);
            }

            WordDocumentComparer.Compare(source, target, output);

            // Word keeps rows together as long as their tables share the style, the position and the layout.
            Assert.Equal(expectedTables, Tables(output).Length);
            if (expectedTables > 1) Assert.Equal("3000,2000: Portable pumpPortable pump store|Hose reelHose reel store", Tables(output)[1]);
            AssertValidRedline(output);
            Assert.Equal(Tables(source), Tables(ResolveRedline(output, prefix, false)));
            Assert.Equal(Tables(target), Tables(ResolveRedline(output, prefix, true)));
            // The formatting can be settled before the rows.
            foreach (bool accept in new[] { true, false }) {
                string staged = prefix + $"_staged_{accept}.docx";
                File.Copy(output, staged, true);
                foreach (WordRevisionFilter filter in new[] { new WordRevisionFilter { RevisionType = WordReviewRevisionType.TableFormatting }, WordRevisionFilter.All() }) {
                    using WordDocument document = WordDocument.Load(staged);
                    if (accept) document.AcceptRevisions(filter);
                    else document.RejectRevisions(filter);
                    document.Save();
                }
                Assert.Equal(Tables(accept ? target : source), Tables(staged));
            }

            static string[] Tables(string path) {
                using WordprocessingDocument package = WordprocessingDocument.Open(path, false);
                return package.MainDocumentPart!.Document.Body!.Elements<Table>().Select(table =>
                    string.Join(",", table.GetFirstChild<TableGrid>()!.Elements<GridColumn>().Select(column => column.Width!.Value)) + ": " +
                    string.Join("|", table.Elements<TableRow>().Select(row => row.InnerText))).ToArray();
            }
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void ResolvingFormattingKeepsNeighbouringTablesApart(bool accept) {
            string path = Path.Combine(_directoryWithFiles, $"resolve_neighbouring_tables_{accept}.docx");
            using (WordDocument document = WordDocument.Create(path)) {
                document.AddParagraph("Equipment");
                document.Save();
            }
            using (WordprocessingDocument package = WordprocessingDocument.Open(path, true)) {
                Paragraph first = package.MainDocumentPart!.Document.Body!.Elements<Paragraph>().First();
                foreach (string name in new[] { "Ladder", "Generator" }) {
                    var change = new TablePropertiesChange(new PreviousTableProperties(new TableWidth { Width = "0", Type = TableWidthUnitValues.Auto })) { Id = "9" + name.Length, Author = "Editor" };
                    first.InsertAfterSelf(new Table(
                        new TableProperties(new TableWidth { Width = "3000", Type = TableWidthUnitValues.Dxa }, change),
                        new TableGrid(new GridColumn { Width = "3000" }),
                        new TableRow(new TableCell(new Paragraph(new Run(new Text(name))))) { RsidTableRowAddition = "00A12B3C" }));
                }
            }

            using (WordDocument document = WordDocument.Load(path)) {
                if (accept) document.AcceptRevisions();
                else document.RejectRevisions();
                document.Save();
            }

            using WordprocessingDocument resolved = WordprocessingDocument.Open(path, false);
            Assert.Equal(new[] { "Generator", "Ladder" }, resolved.MainDocumentPart!.Document.Body!.Elements<Table>().Select(table => table.InnerText));
        }

        [Fact]
        public void CompareRedlineGivesThePiecesOfASplitTableOneGrid() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_redline_split_table_grid");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            Write(source, 4, "Ladder", "Portable pump", "Generator");
            Write(target, 2, "Ladder", "Generator");

            WordDocumentComparer.Compare(source, target, output);

            AssertValidRedline(output);
            Assert.Equal(new[] { "Ladder|Portable pump|Generator" }, Tables(ResolveRedline(output, prefix, false)));
            Assert.Equal(new[] { "Ladder|Generator" }, Tables(ResolveRedline(output, prefix, true)));

            static void Write(string path, int cells, params string[] names) {
                using (WordDocument document = WordDocument.Create(path)) {
                    document.AddParagraph("Equipment");
                    document.Save();
                }
                using WordprocessingDocument package = WordprocessingDocument.Open(path, true);
                var properties = new TableProperties(new TableWidth { Width = "4000", Type = TableWidthUnitValues.Dxa });
                if (cells == 4) properties.Append(new DocumentFormat.OpenXml.Wordprocessing.TableLayout { Type = TableLayoutValues.Fixed });
                var table = new Table(properties, new TableGrid(Enumerable.Range(0, cells).Select(_ => new GridColumn { Width = (4000 / cells).ToString() })));
                foreach (string name in names) {
                    table.Append(new TableRow(new[] { name, name + " store", name + " shelf", name + " count" }.Take(cells).Select(text =>
                        new TableCell(new Paragraph(new Run(new Text(text)))))));
                }
                package.MainDocumentPart!.Document.Body!.Elements<Paragraph>().First().InsertAfterSelf(table);
            }

            static string[] Tables(string path) {
                using WordprocessingDocument package = WordprocessingDocument.Open(path, false);
                return package.MainDocumentPart!.Document.Body!.Elements<Table>().Select(table =>
                    string.Join("|", table.Elements<TableRow>().Select(row => row.Elements<TableCell>().First().InnerText))).ToArray();
            }
        }

        [Fact]
        public void CompareRedlineKeepsTheCommentOnABlankLineAfterAnOpeningTable() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_redline_blank_comment");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            foreach ((string path, string[] lines) in new[] {
                (source, new[] { "", "Quarterly revenue statement", "Prepared by accounting" }),
                (target, new[] { "", "Visitor parking guide", "Gates open at seven" }) }) {
                using (WordDocument document = WordDocument.Create(path)) {
                    WordTable table = document.AddTable(1, 1);
                    table.Rows[0].Cells[0].Paragraphs[0].Text = "Head office";
                    foreach (string line in lines) {
                        WordParagraph paragraph = document.AddParagraph(line);
                        if (line.Length == 0 && path == source) paragraph.AddComment("Editor", "ED", "Leave room here");
                    }
                    document.Save();
                }
            }

            WordDocumentComparer.Compare(source, target, output);

            using WordprocessingDocument redline = WordprocessingDocument.Open(output, false);
            Assert.Single(redline.MainDocumentPart!.Document.Body!.Descendants<CommentReference>());
        }

        [Fact]
        public void CompareRedlineShowsRemovedTextInTheOriginalsThemeAndFonts() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_redline_original_fonts");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            foreach ((string path, string text) in new[] { (source, "Quarterly statement"), (target, "Visitor guide") }) {
                using (WordDocument document = WordDocument.Create(path)) {
                    document.AddParagraph(text);
                    document.Save();
                }
                using WordprocessingDocument package = WordprocessingDocument.Open(path, true);
                MainDocumentPart main = package.MainDocumentPart!;
                if (path == target) {
                    main.DeletePart(main.ThemePart!);
                    continue;
                }
                main.ThemePart!.Theme!.ThemeElements!.FontScheme!.MinorFont!.LatinFont!.Typeface = "Georgia";
                FontTablePart table = main.FontTablePart ?? main.AddNewPart<FontTablePart>();
                table.Fonts ??= new Fonts();
                table.Fonts.Append(new Font(new AltName { Val = "Arial" }) { Name = "Company Sans" });
            }

            WordDocumentComparer.Compare(source, target, output);

            using WordprocessingDocument redline = WordprocessingDocument.Open(output, false);
            Assert.Equal("Georgia", redline.MainDocumentPart!.ThemePart!.Theme!.ThemeElements!.FontScheme!.MinorFont!.LatinFont!.Typeface!.Value);
            Font font = Assert.Single(redline.MainDocumentPart.FontTablePart!.Fonts!.Elements<Font>(), entry => entry.Name == "Company Sans");
            Assert.Equal("Arial", font.AltName!.Val!.Value);
            AssertValidRedline(output);
        }

        [Fact]
        public void CompareRedlineEndsAHeaderWithOnlyATableInAParagraph() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_redline_table_header");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            foreach ((string path, string text) in new[] { (source, "Chain drive"), (target, "Chain drive, configurable") }) {
                using WordDocument document = WordDocument.Create(path);
                document.AddParagraph(text);
                document.Save();
            }
            using (WordprocessingDocument package = WordprocessingDocument.Open(target, true)) {
                MainDocumentPart main = package.MainDocumentPart!;
                HeaderPart part = main.AddNewPart<HeaderPart>();
                part.Header = new Header(new Table(new TableProperties(new TableWidth { Width = "0", Type = TableWidthUnitValues.Auto }),
                    new TableGrid(new GridColumn { Width = "4500" }), new TableRow(new TableCell(new Paragraph(new Run(new Text("Source")))))));
                SectionProperties section = main.Document.Body!.Elements<SectionProperties>().Single();
                section.RemoveAllChildren<HeaderReference>();
                section.PrependChild(new HeaderReference { Type = HeaderFooterValues.Default, Id = main.GetIdOfPart(part) });
            }

            WordDocumentComparer.Compare(source, target, output, StoryRedlineOptions);

            using WordprocessingDocument redline = WordprocessingDocument.Open(output, false);
            Header header = Assert.Single(redline.MainDocumentPart!.HeaderParts, part => part.Header!.Elements<Table>().Any()).Header!;
            Assert.IsType<Paragraph>(header.LastChild);
        }

        private static string[] BlocksOf(string path) {
            using WordprocessingDocument package = WordprocessingDocument.Open(path, false);
            return package.MainDocumentPart!.Document.Body!.Descendants<Paragraph>().Select(paragraph =>
                (paragraph.Parent is TableCell cell ? "cell " + cell.ElementsBefore().OfType<TableCell>().Count() + ": " : "") +
                string.Concat(paragraph.Descendants().Where(content => content.Parent is Run or Paragraph).Select(content => content switch {
                    Text text => text.Text,
                    { LocalName: "br" } => "<break>",
                    SymbolChar symbol => "<" + symbol.Char!.Value + ">",
                    FieldCode code => "<" + code.Text + ">",
                    DocumentFormat.OpenXml.Wordprocessing.Drawing => "<picture>",
                    _ => ""
                }))).ToArray();
        }
    }
}
