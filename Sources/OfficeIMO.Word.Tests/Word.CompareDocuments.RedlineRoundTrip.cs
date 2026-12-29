using System.IO;
using System.Linq;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        /// <summary>
        /// Replaced paragraphs beside pictures, tables and the end of the story: rejecting every revision gives the original
        /// back and accepting every revision gives the edited document, block by block and picture by picture.
        /// </summary>
        [Theory]
        [InlineData("replace_body_ending_in_blank")]
        [InlineData("replace_entire_text")]
        [InlineData("replace_with_sections")]
        [InlineData("replace_with_pages")]
        [InlineData("remove_opening_picture")]
        [InlineData("replace_with_list")]
        [InlineData("end_with_control")]
        [InlineData("combine_heading")]
        [InlineData("shared_heading")]
        [InlineData("heading_across_table")]
        [InlineData("heading_section")]
        [InlineData("replace_text_before_table")]
        [InlineData("replace_text_with_controls")]
        [InlineData("aligned_control")]
        [InlineData("picture_kept_beside_replaced_text")]
        [InlineData("replaced_paragraph_before_kept_table")]
        [InlineData("replaced_last_paragraph_followed_by_new_one")]
        [InlineData("removed_caption_picture_changed_in_kept_paragraph")]
        [InlineData("last_paragraph_replaced_before_removed_ones")]
        public void CompareRedlineRoundTripsReplacedParagraphs(string scenario) {
            string sourcePath = Path.Combine(_directoryWithFiles, $"compare_redline_roundtrip_{scenario}_source.docx");
            string targetPath = Path.Combine(_directoryWithFiles, $"compare_redline_roundtrip_{scenario}_target.docx");
            string logo = Path.Combine(_directoryWithImages, "EvotecLogo.png");
            string photo = Path.Combine(_directoryWithImages, "Kulek.jpg");
            using (WordDocument source = WordDocument.Create(sourcePath))
            using (WordDocument target = WordDocument.Create(targetPath)) {
                switch (scenario) {
                    case "replace_with_list":
                        for (int index = 0; index < 8; index++) source.AddParagraph("Retired policy");
                        var list = target.AddList(WordListStyle.Bulleted);
                        list.AddItem("First replacement");
                        list.AddItem("Second replacement");
                        list.AddItem("Third replacement");
                        target.AddParagraph().Edit(p => p.RemoveAllChildren());
                        target.AddParagraph().Edit(p => p.RemoveAllChildren());
                        break;
                    case "remove_opening_picture":
                        source.AddParagraph().AddImage(logo, OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                        source.AddParagraph();
                        source.AddParagraph("Old introduction");
                        source.AddParagraph("Old conclusion");
                        source.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text("Archived");
                        source.AddParagraph();
                        source.AddParagraph("Break details");
                        target.AddParagraph("New overview");
                        target.AddParagraph().Edit(p => p.Append(new Run(new Break { Type = BreakValues.Page })));
                        target.AddParagraph("Conclusion");
                        break;
                    case "replace_with_pages":
                        source.AddParagraph("Some text");
                        source.AddParagraph("Break details");
                        target.AddParagraph("Page 1");
                        target.AddParagraph().Edit(p => p.Append(new Run(new Break { Type = BreakValues.Page })));
                        target.AddParagraph("Conclusion");
                        break;
                    case "replace_with_sections":
                        source.AddParagraph("Alpha");
                        source.AddParagraph("Beta");
                        source.AddParagraph("Gamma");
                        target.AddParagraph("Introduction");
                        target.AddParagraph("Background");
                        target.AddParagraph("Findings");
                        target.AddSection();
                        target.AddParagraph("Details");
                        target.AddParagraph("Closing");
                        break;
                    case "end_with_control":
                        source.AddParagraph().Edit(p => p.Append(new Run(new Text("Due ")),
                            CreateRunContentControl("Date", "date", "May"), new Run(new Text(" deadline"))));
                        source.AddParagraph("Details");
                        source.AddParagraph("");
                        source.AddParagraph().Edit(p => p.Append(CreateRunContentControl("End", "end", "Closing")));
                        target.AddParagraph().Edit(p => p.Append(new Run(new Text("From ")),
                            CreateRunContentControl("Date", "date", "June"), new Run(new Text(" onwards"))));
                        break;
                    case "heading_across_table":
                    case "shared_heading":
                        source.AddParagraph("Report 2025");
                        source.AddParagraph("The report covers expenses");
                        if (scenario == "heading_across_table") source.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text("Preserved");
                        source.AddParagraph("1. Annual Operating Budget");
                        source.AddParagraph("Retired item");
                        source.AddParagraph("The report covers the following activities.");
                        source.AddParagraph("Previous capital investments");
                        source.AddParagraph("Approved projects");
                        target.AddParagraph("Report 2025");
                        target.AddParagraph("Revised Operating Budget Summary");
                        if (scenario == "heading_across_table") target.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text("Preserved");
                        target.AddParagraph("The report covers the following expenses.");
                        target.AddParagraph("New requests and plans");
                        break;
                    case "heading_section":
                    case "combine_heading":
                        source.AddParagraph("Kept");
                        source.AddParagraph("Archive/Previous/Projects/2025/Launch/notes.txt");
                        var plans = source.AddParagraph("Archive/Previous/Projects/2025/Plans/budget.csv");
                        if (scenario == "heading_section") plans.Edit(p =>
                            (p.ParagraphProperties ??= new ParagraphProperties()).Append(new SectionProperties()));
                        source.AddParagraph("New alternatives should be reviewed, including partner proposals.");
                        source.AddParagraph("Report available from department 0 next week.");
                        source.AddParagraph("Report available from department 1 next week.");
                        source.AddParagraph("");
                        target.AddParagraph("Kept");
                        target.AddParagraph("Draft Launch Plans Overview");
                        target.AddParagraph("Requests must reach the office tomorrow.");
                        target.AddParagraph("Discuss alternative solutions now.");
                        break;
                    case "replace_text_before_table":
                        source.AddParagraph("Old heading");
                        source.AddParagraph("Obsolete");
                        source.AddParagraph("Last note");
                        target.AddParagraph("First replacement");
                        target.AddParagraph("Inventory");
                        target.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text = "Cell";
                        target.AddParagraph("");
                        break;
                    case "aligned_control":
                        source.AddParagraph("Old heading");
                        source.AddParagraph("Obsolete");
                        source.AddParagraph("");
                        target.AddParagraph("First replacement");
                        target.AddParagraph("Details");
                        target.AddParagraph("");
                        var closing = target.AddParagraph();
                        closing.Alignment = OfficeAlignment.Center;
                        closing.Edit(p => p.Append(CreateRunContentControl("End", "end", "Closing")));
                        break;
                    case "replace_text_with_controls":
                        source.AddParagraph("Old heading");
                        source.AddParagraph("Obsolete");
                        source.AddParagraph("");
                        target.AddParagraph().Edit(p => p.Append(new Run(new Text("First ")),
                            CreateRunContentControl("Title", "title", "replacement")));
                        target.AddParagraph("Details");
                        target.AddParagraph("");
                        target.AddParagraph().Edit(p => p.Append(CreateRunContentControl("End", "end", "Closing")));
                        break;
                    case "replace_entire_text":
                        source.AddParagraph("Product list");
                        source.AddParagraph("Engine temperature");
                        source.AddParagraph("Brake pressure");
                        target.AddParagraph("Library collection");
                        target.AddParagraph("The publisher has provided copies for review by students.");
                        break;
                    case "replace_body_ending_in_blank":
                        source.AddParagraph("");
                        source.AddParagraph("One");
                        source.AddParagraph("Two");
                        source.AddParagraph("Three");
                        source.AddParagraph("");
                        target.AddParagraph("First replacement");
                        target.AddParagraph("Second replacement");
                        target.AddParagraph("Third replacement");
                        target.AddParagraph("Fourth replacement");
                        target.AddParagraph("Final replacement");
                        break;
                    case "picture_kept_beside_replaced_text":
                        source.AddParagraph("aaa").AddImage(logo, OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                        source.AddParagraph("tail");
                        target.AddParagraph("bbb").AddImage(logo, OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                        target.AddParagraph("tail");
                        break;
                    case "replaced_paragraph_before_kept_table":
                        source.AddParagraph("aaa");
                        source.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text = "cell";
                        source.AddParagraph("tail");
                        target.AddParagraph("bbb");
                        target.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text = "cell";
                        target.AddParagraph("tail");
                        break;
                    case "replaced_last_paragraph_followed_by_new_one":
                        source.AddParagraph("aaa");
                        target.AddParagraph("bbb");
                        target.AddParagraph("ccc");
                        break;
                    case "last_paragraph_replaced_before_removed_ones":
                        source.AddParagraph("Kept");
                        source.AddParagraph("Alpha beta gamma");
                        source.AddParagraph("Delta epsilon zeta");
                        source.AddParagraph("Eta theta iota");
                        target.AddParagraph("Kept");
                        target.AddParagraph("Small fonts are used in footnotes.");
                        break;
                    case "removed_caption_picture_changed_in_kept_paragraph":
                        source.AddParagraph("shared");
                        source.AddParagraph("caption").AddImage(logo, OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                        target.AddParagraph("shared").AddImage(photo, OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                        break;
                }
                source.Save();
                target.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, $"compare_redline_roundtrip_{scenario}_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });
            if (scenario == "replace_entire_text") {
                using var comparison = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(outputPath, false);
                var paragraphs = comparison.MainDocumentPart!.Document.Body!.Elements<Paragraph>().ToList();
                Assert.Equal("Library collection", paragraphs[0].InnerText);
                Assert.Equal("The publisher has provided copies for review by students.",
                    string.Concat(paragraphs[1].Descendants<InsertedRun>().Select(run => run.InnerText)));
                Assert.Equal("Product list", string.Concat(paragraphs[1].Descendants<DeletedText>().Select(text => text.Text)));
            }
            if (scenario == "shared_heading") {
                using var comparison = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(outputPath, false);
                var unchanged = comparison.MainDocumentPart!.Document.Body!.Elements<Paragraph>().SelectMany(p => p.Elements<Run>());
                Assert.Contains("Operating Budget", string.Concat(unchanged.Select(run => run.InnerText)));
            }
            if (scenario == "combine_heading") {
                using var comparison = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(outputPath, false);
                var unchanged = comparison.MainDocumentPart!.Document.Body!.Elements<Paragraph>().SelectMany(p => p.Elements<Run>());
                Assert.Contains(unchanged, run => run.InnerText == "Plans");
            }
            if (scenario == "replace_with_pages") {
                using var comparison = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(outputPath, false);
                Paragraph pageBreak = comparison.MainDocumentPart!.Document.Body!.Elements<Paragraph>()
                    .Single(p => p.Descendants<Break>().Any());
                Assert.Empty(pageBreak.Descendants<DeletedText>());
            }
            if (scenario is "replace_body_ending_in_blank" or "replace_with_list" or "replace_text_before_table" or "replace_text_with_controls") {
                using var comparison = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(outputPath, false);
                Paragraph first = comparison.MainDocumentPart!.Document.Body!.Elements<Paragraph>().First();
                Assert.Equal("First replacement", first.InnerText);
            }
            string rejectedPath = Path.Combine(_directoryWithFiles, $"compare_redline_roundtrip_{scenario}_rejected.docx");
            string acceptedPath = Path.Combine(_directoryWithFiles, $"compare_redline_roundtrip_{scenario}_accepted.docx");
            File.Copy(outputPath, rejectedPath, true);
            File.Copy(outputPath, acceptedPath, true);
            using (WordDocument rejected = WordDocument.Load(rejectedPath)) {
                rejected.RejectRevisions();
                rejected.Save();
            }
            using (WordDocument accepted = WordDocument.Load(acceptedPath)) {
                accepted.AcceptRevisions();
                accepted.Save();
            }

            if (scenario == "aligned_control") {
                using var restored = WordDocument.Load(rejectedPath);
                using var edited = WordDocument.Load(acceptedPath);
                Assert.Equal(OfficeAlignment.Center, edited.Paragraphs.Last().Alignment);
                Assert.Null(restored.Paragraphs.First().Alignment);
            }
            if (scenario == "heading_section") {
                using var restored = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(rejectedPath, false);
                var plans = restored.MainDocumentPart!.Document.Body!.Elements<Paragraph>()
                    .Single(p => p.InnerText == "Archive/Previous/Projects/2025/Plans/budget.csv");
                Assert.NotNull(plans.ParagraphProperties?.SectionProperties);
            }
            Assert.Equal(BodyBlocks(sourcePath), BodyBlocks(rejectedPath));
            Assert.Equal(BodyBlocks(targetPath), BodyBlocks(acceptedPath));
        }

        [Theory]
        [InlineData("DUE ", true)]
        [InlineData("Due   ", false)]
        public void CompareRedlineIgnoresExcludedTextDifferencesBesideControls(string prefix, bool ignoreCase) {
            string path = Path.Combine(_directoryWithFiles, $"compare_control_options_{ignoreCase}");
            string source = path + "_source.docx", target = path + "_target.docx", output = path + "_output.docx";
            foreach (string input in new[] { source, target }) {
                using var document = WordDocument.Create(input);
                document.AddParagraph().Edit(p => p.Append(new Run(new Text(input == source ? "Due " : prefix)),
                    CreateRunContentControl("Date", "date", input == source ? "May" : "June")));
                document.Save();
            }
            WordDocumentComparer.Compare(source, target, output, new WordComparisonOptions {
                IgnoreCase = ignoreCase,
                IgnoreWhitespace = !ignoreCase
            });

            using var redline = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(output, false);
            var paragraph = redline.MainDocumentPart!.Document.Body!.Elements<Paragraph>().Single();
            Assert.Equal(prefix, paragraph.Elements<Run>().Single().InnerText);
            Assert.Contains(paragraph.Descendants<DeletedText>(), text => text.Text == "May");
            Assert.Contains(paragraph.Descendants<InsertedRun>(), run => run.InnerText == "June");
        }

        [Theory]
        [InlineData(true, "X + y")]
        [InlineData(false, "x  + y")]
        public void CompareRedlineHonorsIgnoredDisplayEquationText(bool ignoreCase, string replacement) {
            string prefix = Path.Combine(_directoryWithFiles, $"compare_ignored_display_{ignoreCase}");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            foreach (string input in new[] { source, target }) {
                using var document = WordDocument.Create(input);
                document.AddParagraph().Edit(p => p.Append(new DocumentFormat.OpenXml.Math.Paragraph(
                    new DocumentFormat.OpenXml.Math.OfficeMath(new DocumentFormat.OpenXml.Math.Run(
                        new DocumentFormat.OpenXml.Math.Text(input == source ? "x + y" : replacement))))));
                document.Save();
            }
            WordDocumentComparer.Compare(source, target, output, new WordComparisonOptions {
                IgnoreCase = ignoreCase,
                IgnoreWhitespace = !ignoreCase
            });

            using var rejected = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(ResolveRedline(output, prefix, false), false);
            var equation = Assert.Single(rejected.MainDocumentPart!.Document.Body!.Descendants<DocumentFormat.OpenXml.Math.OfficeMath>());
            Assert.Equal(replacement, equation.InnerText);
        }

        [Theory]
        [InlineData("x+y", false)]
        [InlineData("x+y", true)]
        [InlineData("", false)]
        public void CompareRedlineRestoresReplacedFinalDisplayEquation(string original, bool insert) {
            string prefix = Path.Combine(_directoryWithFiles, $"compare_final_display_{original.Length}_{insert}");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            string[] equations = insert ? new[] { "x×y", "x−y" } : new[] { "x−y" };
            Write(source, original);
            Write(target, equations);

            WordDocumentComparer.Compare(source, target, output);

            Assert.Equal(new[] { "Result" }.Concat(equations), Read(ResolveRedline(output, prefix, true)));
            Assert.Equal(new[] { "Result", original }, Read(ResolveRedline(output, prefix, false)));

            static void Write(string path, params string[] equations) {
                using var document = WordDocument.Create(path);
                document.AddParagraph("Result");
                foreach (string value in equations) {
                    var paragraph = document.AddParagraph();
                    if (value.Length == 0) continue;
                    paragraph.Edit(p => p.Append(new DocumentFormat.OpenXml.Math.Paragraph(
                        new DocumentFormat.OpenXml.Math.OfficeMath(new DocumentFormat.OpenXml.Math.Run(
                            new DocumentFormat.OpenXml.Math.Text(value))))));
                }
                document.Save();
            }

            static string[] Read(string path) {
                using var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(path, false);
                return package.MainDocumentPart!.Document.Body!.Elements<Paragraph>()
                    .Select(p => p.InnerText).ToArray();
            }
        }

        [Fact]
        public void CompareRedlineRestoresEquationSectionsWithoutAnExtraFinalParagraph() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_equation_sections");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            using (WordDocument original = WordDocument.Create(source)) {
                original.AddParagraph("Rate old fraction:");
                Equation(original, "q", centered: true);
                original.AddParagraph("Old tax");
                Equation(original, "r");
                original.AddParagraph("Closing remarks");
                original.Save();
            }
            using (WordDocument edited = WordDocument.Create(target)) {
                edited.AddParagraph("Rate update");
                edited.AddParagraph("Change");
                Equation(edited, "x");
                edited.AddParagraph();
                edited.AddParagraph("New fraction");
                Equation(edited, "z");
                edited.AddParagraph();
                edited.AddParagraph("Final");
                Equation(edited, "t");
                edited.Save();
            }

            WordDocumentComparer.Compare(source, target, output);

            Assert.Equal(Paragraphs(target), Paragraphs(ResolveRedline(output, prefix, true)));
            Assert.Equal(Paragraphs(source), Paragraphs(ResolveRedline(output, prefix, false)));

            static void Equation(WordDocument doc, string value, bool centered = false) =>
                doc.AddParagraph().Edit(p => {
                    if (centered) p.ParagraphProperties = new ParagraphProperties(new Justification { Val = JustificationValues.Center });
                    p.Append(new DocumentFormat.OpenXml.Math.Paragraph(
                        new DocumentFormat.OpenXml.Math.OfficeMath(new DocumentFormat.OpenXml.Math.Run(
                            new DocumentFormat.OpenXml.Math.Text(value)))));
                });

            static (string Text, JustificationValues? Alignment)[] Paragraphs(string path) {
                using var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(path, false);
                return package.MainDocumentPart!.Document.Body!.Elements<Paragraph>()
                    .Select(p => (p.InnerText, p.ParagraphProperties?.Justification?.Val?.Value)).ToArray();
            }
        }

        [Theory]
        [InlineData("boxes")]
        [InlineData("retainedBox")]
        [InlineData("emptyRow")]
        [InlineData("box")]
        [InlineData("control")]
        [InlineData("changedControlSides")]
        [InlineData("displayEquations")]
        [InlineData("equation")]
        [InlineData("rows")]
        [InlineData("linkedSuffix")]
        [InlineData("insertBox")]
        [InlineData("cells")]
        public void CompareRedlineRestoresTextInDocumentOrder(string scenario) {
            string prefix = Path.Combine(_directoryWithFiles, $"compare_text_order_{scenario}");
            string source = prefix + "_source.docx";
            string target = prefix + "_target.docx";
            if (scenario == "emptyRow") {
                CreateDocumentWithTables(source, CreateComparisonTable(new[] { "" }, new[] { "A" }, new[] { "B" }, new[] { "C" }));
                CreateDocumentWithTables(target, CreateComparisonTable(new[] { "A" }, new[] { "C" }));
            } else if (scenario == "rows") {
                CreateDocumentWithTables(source, CreateComparisonTable(new[] { "East" }, new[] { "West" }, new[] { "North" }, new[] { "Total" }));
                CreateDocumentWithTables(target, CreateComparisonTable(new[] { "North" }, new[] { "South" }, new[] { "Total" }));
            } else if (scenario == "cells") {
                CreateDocumentWithTables(source, CreateComparisonTable(new[] { "Count", "East" }, new[] { "Net", "Year" }));
                CreateDocumentWithTables(target, CreateComparisonTable(new[] { "Sales total" }, new[] { "Cost" }));
            } else {
                using WordDocument original = WordDocument.Create(source);
                using WordDocument edited = WordDocument.Create(target);
                if (scenario is "boxes" or "retainedBox") {
                    WordParagraph holder = original.AddParagraph();
                    holder.AddTextBox("Alpha old", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
                    holder.AddTextBox("Beta old", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
                    edited.AddParagraph("Alpha new");
                    if (scenario == "retainedBox") edited.AddParagraph().AddTextBox("Beta old", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
                    else edited.AddParagraph("Beta new");
                } else if (scenario == "box") {
                    original.AddTextBox("Caption", new WordTextBoxOptions { Wrapping = WordTextWrapping.InFrontOfText });
                    edited.AddParagraph("Heading");
                    edited.AddParagraph("Body");
                } else if (scenario == "insertBox") {
                    original.AddParagraph();
                    edited.AddParagraph().AddTextBox("Caption", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
                } else if (scenario == "displayEquations") {
                    foreach (string value in new[] { "x+y", "a+b", "c+d" }) {
                        original.AddParagraph().Edit(p => p.Append(new DocumentFormat.OpenXml.Math.Paragraph(
                            new DocumentFormat.OpenXml.Math.OfficeMath(new DocumentFormat.OpenXml.Math.Run(
                                new DocumentFormat.OpenXml.Math.Text(value))))));
                    }
                    edited.AddParagraph("First");
                    edited.AddParagraph("Second");
                } else if (scenario == "changedControlSides") {
                    original.AddParagraph().Edit(p => p.Append(new Run(new Text("Due ")),
                        CreateRunContentControl("Date", "date", "May"), new Run(new Text(" deadline"))));
                    edited.AddParagraph().Edit(p => p.Append(new Run(new Text("From ")),
                        CreateRunContentControl("Date", "date", "June"), new Run(new Text(" onwards"))));
                } else if (scenario is "control" or "linkedSuffix") {
                    original.AddParagraph().Edit(p => p.Append(CreateRunContentControl("Date", "date", "May"), new Run(new Text(" deadline"))));
                    edited.AddParagraph().Edit(p => {
                        p.Append(CreateRunContentControl("Date", "date", "June"));
                        if (scenario == "linkedSuffix") p.Append(new Hyperlink(new Run(new Text(" deadline"))) { Anchor = "due" });
                    });
                } else {
                    original.AddParagraph("Result");
                    edited.AddParagraph("Result");
                    edited.AddParagraph().Edit(p => p.Append(new DocumentFormat.OpenXml.Math.OfficeMath(
                        new DocumentFormat.OpenXml.Math.Run(new DocumentFormat.OpenXml.Math.Text("x+y")))));
                }
                original.Save();
                edited.Save();
            }

            if (scenario == "insertBox") {
                // A direct DrawingML run, without an alternate-content wrapper.
                using var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(target, true);
                var alternate = package.MainDocumentPart!.Document.Body!.Descendants<DocumentFormat.OpenXml.AlternateContent>().Single();
                alternate.InsertBeforeSelf(alternate.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Single().CloneNode(true));
                alternate.Remove();
            }

            static string ReadText(string path) {
                using var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(path, false);
                return package.MainDocumentPart!.Document.Body!.InnerText;
            }

            string output = prefix + "_output.docx";
            WordDocumentComparer.Compare(source, target, output);
            foreach (bool accept in new[] { true, false }) {
                string resolved = ResolveRedline(output, prefix, accept);
                Assert.Equal(ReadText(accept ? target : source), ReadText(resolved));
            }
        }

        [Fact]
        public void CompareRedlineRestoresDeletedCellWhenRowChangesAreExcluded() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_cell_only");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            CreateDocumentWithTables(source, CreateComparisonTable(new[] { "Removed" }, new[] { "Kept" }, new[] { "Anchor", "Old" }));
            CreateDocumentWithTables(target, CreateComparisonTable(new[] { "Kept" }, new[] { "Anchor" }));
            WordDocumentComparer.Compare(source, target, output, new WordComparisonOptions {
                ExcludedScopes = new System.Collections.Generic.HashSet<WordComparisonScope> { WordComparisonScope.TableRow }
            });
            using var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(ResolveRedline(output, prefix, false), false);
            Assert.Equal(new[] { "Kept", "AnchorOld" }, package.MainDocumentPart!.Document.Body!.Descendants<TableRow>().Select(row => row.InnerText));
        }

        [Fact]
        public void CompareRedlineHonorsDisabledTextTrackingForEquations() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_untracked_equation");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            using (WordDocument original = WordDocument.Create(source))
            using (WordDocument edited = WordDocument.Create(target)) {
                original.AddParagraph("Result");
                edited.AddParagraph("Result");
                edited.AddParagraph().Edit(p => p.Append(new DocumentFormat.OpenXml.Math.OfficeMath(
                    new DocumentFormat.OpenXml.Math.Run(new DocumentFormat.OpenXml.Math.Text("x+y")))));
                original.Save();
                edited.Save();
            }
            WordDocumentComparer.Compare(source, target, output, new WordComparisonOptions { TrackTextFindings = false });
            using var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(ResolveRedline(output, prefix, false), false);
            Assert.Equal("Resultx+y", package.MainDocumentPart!.Document.Body!.InnerText);
        }

        private static string ResolveRedline(string output, string prefix, bool accept) {
            string resolved = prefix + $"_{accept}.docx";
            File.Copy(output, resolved, true);
            using WordDocument document = WordDocument.Load(resolved);
            if (accept) document.AcceptRevisions();
            else document.RejectRevisions();
            document.Save();
            return resolved;
        }

        [Theory]
        [InlineData(true, true)]
        [InlineData(false, true)]
        [InlineData(true, false)]
        [InlineData(false, false)]
        [InlineData(true, false, true)]
        [InlineData(true, false, false, true, true)]
        [InlineData(false, false, false, true, true)]
        [InlineData(true, false, false, false)]
        [InlineData(false, false, false, false)]
        public void CompareRedlineRoundTripsWholeTableWithNestedContent(bool insert, bool surroundingText, bool customXml = false, bool trackText = true, bool wrappedRow = false) {
            string prefix = Path.Combine(_directoryWithFiles, $"compare_nested_table_{insert}_{surroundingText}_{customXml}_{trackText}_{wrappedRow}");
            string plain = prefix + "_plain.docx";
            string nested = prefix + "_nested.docx";
            using (WordDocument document = WordDocument.Create(plain)) {
                document.AddParagraph("Introduction");
                document.Save();
            }
            CreateDocumentWithCellParagraphAndNestedTable(nested, nestedTableFirst: false);
            using (var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(nested, true)) {
                TableCell outer = package.MainDocumentPart!.Document.Body!.Descendants<TableCell>().First();
                if (wrappedRow) {
                    // With only table findings enabled, keep the body text identical.
                    package.MainDocumentPart.Document.Body.PrependChild(new Paragraph(new Run(new Text("Introduction"))));
                    var row = (TableRow)outer.Parent!;
                    var wrapper = row.InsertBeforeSelf(new CustomXmlRow { Element = "data" });
                    row.Remove();
                    wrapper.Append(row);
                }
                if (customXml) outer.PrependChild(new CustomXmlBlock(new Paragraph()) { Element = "extra" });
                if (surroundingText) outer.Append(new Paragraph(new Run(new Text("After"))));
                else {
                    outer.Elements<Paragraph>().Single().Remove();
                    outer.Append(new Paragraph());
                }
            }

            string output = prefix + "_output.docx";
            WordDocumentComparer.Compare(insert ? plain : nested, insert ? nested : plain, output,
                new WordComparisonOptions {
                    TrackTextFindings = trackText,
                    IncludedScopes = wrappedRow ? new System.Collections.Generic.HashSet<WordComparisonScope> { WordComparisonScope.Table } : null
                });
            foreach (bool accept in new[] { true, false }) {
                string resolved = ResolveRedline(output, prefix, accept);
                using var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(resolved, false);
                Body body = package.MainDocumentPart!.Document.Body!;
                bool expectTarget = accept || !trackText;
                if (insert == expectTarget) {
                    TableCell cell = body.Elements<Table>().Single().Descendants<TableCell>().First();
                    Assert.Equal("Nested value", cell.Elements<Table>().Single().InnerText);
                    Assert.Equal(surroundingText ? "Cell paragraphNested valueAfter" : "Nested value", cell.InnerText);
                } else {
                    Assert.Empty(body.Elements<Table>());
                    Assert.Equal("Introduction", body.InnerText);
                }
            }
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void CompareRedlineTracksNestedTextWhenOuterTableIsFiltered(bool insert) {
            string prefix = Path.Combine(_directoryWithFiles, $"compare_filtered_table_{insert}");
            string plain = prefix + "_plain.docx", nested = prefix + "_nested.docx", output = prefix + "_output.docx";
            using (WordDocument document = WordDocument.Create(plain)) {
                document.AddParagraph();
                document.Save();
            }
            CreateDocumentWithCellParagraphAndNestedTable(nested, nestedTableFirst: false);
            using (var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(nested, true)) {
                package.MainDocumentPart!.Document.Body!.Descendants<Text>().First().Text = "Formatting";
            }
            WordDocumentComparer.Compare(insert ? plain : nested, insert ? nested : plain, output, new WordComparisonOptions {
                IncludedScopes = new System.Collections.Generic.HashSet<WordComparisonScope> { WordComparisonScope.Table },
                TrackFormattingFindings = false
            });
            foreach (bool accept in new[] { true, false }) {
                using var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(ResolveRedline(output, prefix, accept), false);
                string text = package.MainDocumentPart!.Document.Body!.InnerText;
                if (insert == accept) Assert.Contains("Nested value", text);
                else Assert.DoesNotContain("Nested value", text);
            }
        }

        [Fact]
        public void CompareRedlineRestoresNumberingBeforeRemovedDrawings() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_numbered_drawings");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            using (WordDocument original = WordDocument.Create(source))
            using (WordDocument edited = WordDocument.Create(target)) {
                original.AddList(WordListStyle.Numbered).AddItem("Old form");
                original.AddParagraph().AddTextBox("Address", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
                original.AddParagraph().AddTextBox("Signature", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
                edited.AddParagraph("New report");
                edited.AddParagraph("Details");
                original.Save();
                edited.Save();
            }

            WordDocumentComparer.Compare(source, target, output);

            using var rejected = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(ResolveRedline(output, prefix, false), false);
            var main = rejected.MainDocumentPart!;
            Paragraph heading = main.Document.Body!.Elements<Paragraph>().First();
            Assert.Equal("Old form", heading.InnerText);
            int id = heading.ParagraphProperties!.NumberingProperties!.NumberingId!.Val!.Value;
            var numbering = main.NumberingDefinitionsPart?.Numbering;
            Assert.NotNull(numbering);
            var list = Assert.Single(numbering.Elements<NumberingInstance>(), item => item.NumberID!.Value == id);
            Assert.Contains(numbering.Elements<AbstractNum>(), item => item.AbstractNumberId!.Value == list.AbstractNumId!.Val!.Value);
        }

        [Fact]
        public void CompareRedlineKeepsTheFinalSectionBreakAfterRemovingDrawings() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_drawings_before_section");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            using (WordDocument original = WordDocument.Create(source))
            using (WordDocument edited = WordDocument.Create(target)) {
                original.AddParagraph().AddTextBox("Address", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
                original.AddParagraph().AddTextBox("Signature", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
                edited.AddParagraph("Report").Edit(p => p.ParagraphProperties = new ParagraphProperties(new SectionProperties()));
                original.Save();
                edited.Save();
            }
            WordDocumentComparer.Compare(source, target, output);

            using var accepted = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(ResolveRedline(output, prefix, true), false);
            var report = Assert.Single(accepted.MainDocumentPart!.Document.Body!.Elements<Paragraph>());
            Assert.Equal("Report", report.InnerText);
            Assert.NotNull(report.ParagraphProperties?.SectionProperties);
            using var rejected = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(ResolveRedline(output, prefix, false), false);
            var paragraphs = rejected.MainDocumentPart!.Document.Body!.Elements<Paragraph>();
            Assert.Equal(new[] { "Address", "Signature" }, paragraphs.Select(p => p.Descendants<TextBoxContent>().First().InnerText));
            Assert.All(paragraphs, p => Assert.Null(p.ParagraphProperties?.SectionProperties));
        }

        [Theory]
        [InlineData(false, false)]
        [InlineData(true, false)]
        [InlineData(true, true)]
        [InlineData(true, false, false, true)]
        [InlineData(true, false, true, false)]
        public void CompareRedlineRestoresSeparateDrawingParagraphs(bool heading, bool matchingCaption, bool effective = true, bool track = true) {
            string prefix = Path.Combine(_directoryWithFiles, $"compare_drawing_paragraphs_{heading}_{matchingCaption}_{effective}_{track}");
            string lastText = matchingCaption ? "Signature" : "Details";
            var alignment = matchingCaption ? JustificationValues.Center : JustificationValues.Right;
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            using (WordDocument original = WordDocument.Create(source))
            using (WordDocument edited = WordDocument.Create(target)) {
                if (heading) original.AddParagraph("Old form").Edit(p => p.ParagraphProperties =
                    new ParagraphProperties(new Justification { Val = JustificationValues.Center },
                        new ParagraphMarkRunProperties(new FontSize { Val = "32" })));
                var first = original.AddParagraph();
                first.AddTextBox("Address", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
                if (!heading) first.Edit(p => p.Append(new Run(new Break { Type = BreakValues.Page })));
                original.AddParagraph().AddTextBox("Signature", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
                edited.AddParagraph("New report");
                edited.AddParagraph(lastText).Edit(p => p.ParagraphProperties =
                    new ParagraphProperties(new Justification { Val = alignment },
                        new ParagraphMarkRunProperties(new FontSize { Val = "22" })));
                original.Save();
                edited.Save();
            }

            WordDocumentComparer.Compare(source, target, output, new WordComparisonOptions {
                CompareEffectiveFormatting = effective,
                TrackFormattingFindings = track
            });

            using var input = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(source, false);
            using var rejected = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(ResolveRedline(output, prefix, false), false);
            var expected = input.MainDocumentPart!.Document.Body!.Elements<Paragraph>();
            var restored = rejected.MainDocumentPart!.Document.Body!.Elements<Paragraph>();
            if (heading && effective && track) {
                Assert.Equal(JustificationValues.Center, restored.First().ParagraphProperties!.Justification!.Val!.Value);
                Assert.Equal("32", restored.First().ParagraphProperties!.ParagraphMarkRunProperties?.GetFirstChild<FontSize>()?.Val?.Value);
            }
            Assert.Equal(expected.Select(p => p.InnerText), restored.Select(p => p.InnerText));
            Assert.Equal(expected.SelectMany(p => p.Descendants<Break>()).Select(br => br.Type?.Value),
                restored.SelectMany(p => p.Descendants<Break>()).Select(br => br.Type?.Value));
            Assert.Equal(expected.Select(p => string.Join("|", p.Descendants<TextBoxContent>().Select(box => box.InnerText))),
                restored.Select(p => string.Join("|", p.Descendants<TextBoxContent>().Select(box => box.InnerText))));
            using var accepted = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(ResolveRedline(output, prefix, true), false);
            Assert.Equal(new[] { "New report", lastText }, accepted.MainDocumentPart!.Document.Body!.Elements<Paragraph>().Select(p => p.InnerText));
            Assert.Empty(accepted.MainDocumentPart.Document.Body.Descendants<TextBoxContent>());
            Assert.Equal(alignment, accepted.MainDocumentPart.Document.Body.Elements<Paragraph>().Last()
                .ParagraphProperties!.Justification!.Val!.Value);
            Assert.Equal("22", accepted.MainDocumentPart.Document.Body.Elements<Paragraph>().Last()
                .ParagraphProperties!.ParagraphMarkRunProperties?.GetFirstChild<FontSize>()?.Val?.Value);
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void CompareRedlineRestoresTextBoxesOnTheirSharedParagraph(bool replacePicture) {
            string prefix = Path.Combine(_directoryWithFiles, $"compare_replaced_text_boxes_{replacePicture}");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            using (WordDocument original = WordDocument.Create(source))
            using (WordDocument edited = WordDocument.Create(target)) {
                var holder = original.AddParagraph();
                holder.AddTextBox("Address", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
                holder.AddTextBox("Signature", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
                var heading = edited.AddParagraph("New heading");
                if (replacePicture) {
                    holder.AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"), OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                    heading.AddImage(Path.Combine(_directoryWithImages, "Kulek.jpg"), OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                }
                edited.AddParagraph("Details");
                original.Save();
                edited.Save();
            }
            using (var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(source, true)) {
                var boxes = package.MainDocumentPart!.Document.Body!.Descendants<TextBoxContent>();
                foreach (var box in boxes.Where(box => box.InnerText == "Address").ToList()) {
                    box.Append(new Paragraph(new Run(new Text("City"))));
                }
            }

            WordDocumentComparer.Compare(source, target, output);

            using var rejected = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(ResolveRedline(output, prefix, false), false);
            var restored = Assert.Single(rejected.MainDocumentPart!.Document.Body!.Elements<Paragraph>());
            using var input = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(source, false);
            Assert.Equal(input.MainDocumentPart!.Document.Body!.Descendants<TextBoxContent>().Select(box => box.InnerText),
                restored.Descendants<TextBoxContent>().Select(box => box.InnerText));
            if (replacePicture) Assert.Single(restored.Descendants<DocumentFormat.OpenXml.Drawing.Blip>());
            using var accepted = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(ResolveRedline(output, prefix, true), false);
            Assert.Equal(new[] { "New heading", "Details" }, accepted.MainDocumentPart!.Document.Body!.Elements<Paragraph>().Select(p => p.InnerText));
            Assert.Empty(accepted.MainDocumentPart.Document.Body.Descendants<TextBoxContent>());
            if (replacePicture) Assert.Single(accepted.MainDocumentPart.Document.Body.Descendants<DocumentFormat.OpenXml.Drawing.Blip>());
        }

        [Theory]
        [InlineData(true, true)]
        [InlineData(true, false)]
        [InlineData(false, true)]
        public void CompareRedlineRejectsBothRepresentationsOfAnAddedTextBox(bool moved, bool heading) {
            string prefix = Path.Combine(_directoryWithFiles, $"compare_added_box_{moved}_{heading}");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            using (WordDocument original = WordDocument.Create(source))
            using (WordDocument edited = WordDocument.Create(target)) {
                if (heading) original.AddParagraph("Report");
                if (moved) original.AddParagraph("Address");
                edited.AddParagraph(heading ? "Report" : "").AddTextBox("Address", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
                original.Save();
                edited.Save();
            }

            using (var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(target, true)) {
                var alternate = package.MainDocumentPart!.Document.Descendants<DocumentFormat.OpenXml.AlternateContent>().Single();
                var content = new TextBoxContent(new Paragraph(new Run(new Text("Address"))));
                var shape = new DocumentFormat.OpenXml.Vml.Shape(new DocumentFormat.OpenXml.Vml.TextBox(content)) {
                    Id = "AddressBox", Style = "width:120pt;height:72pt"
                };
                alternate.Append(new DocumentFormat.OpenXml.AlternateContentFallback(new Picture(shape)));
            }

            WordDocumentComparer.Compare(source, target, output);

            using var rejected = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(ResolveRedline(output, prefix, false), false);
            var body = rejected.MainDocumentPart!.Document.Body!;
            Assert.Empty(body.Descendants<TextBoxContent>());
            Assert.Equal(!heading ? new[] { "Address" } : moved ? new[] { "Report", "Address" } : new[] { "Report" },
                body.Elements<Paragraph>().Select(paragraph => paragraph.InnerText));
            using var input = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(target, false);
            using var accepted = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(ResolveRedline(output, prefix, true), false);
            Assert.Equal(new[] { "Address", "Address" }, input.MainDocumentPart!.Document.Body!.Descendants<TextBoxContent>().Select(box => box.InnerText));
            Assert.Equal(input.MainDocumentPart!.Document.Body!.Descendants<TextBoxContent>().Select(box => box.InnerText),
                accepted.MainDocumentPart!.Document.Body!.Descendants<TextBoxContent>().Select(box => box.InnerText));
        }

        [Theory]
        [InlineData("centered")]
        [InlineData("picture")]
        [InlineData("several")]
        [InlineData("retained")]
        [InlineData("gap")]
        [InlineData("section")]
        [InlineData("blank")]
        [InlineData("comment")]
        [InlineData("final_section")]
        [InlineData("section_logo")]
        [InlineData("section_removed_logo")]
        [InlineData("first_logo")]
        public void CompareRedlineRestoresBodyParagraphsMovedIntoTextBox(string scenario) {
            string prefix = Path.Combine(_directoryWithFiles, $"compare_box_move_{scenario}");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            bool retained = scenario is "retained" or "section_logo" or "first_logo";
            bool hasSection = scenario is "section" or "final_section" or "section_logo" or "section_removed_logo";
            string[] lines = scenario switch {
                "several" => new[] { "One", "Two", "Three" },
                "first_logo" => new[] { "One", "Two" },
                "gap" => new[] { "One", "Removed", "Three" },
                "blank" => new[] { "One", "", "Two" },
                "section" or "section_logo" or "section_removed_logo" => new[] { "Address", "Tail" },
                _ => new[] { "Address" }
            };
            var boxed = lines.Where(line => line != "Removed" && line != "Tail").ToArray();
            using (WordDocument original = WordDocument.Create(source))
            using (WordDocument edited = WordDocument.Create(target)) {
                foreach (string line in lines) {
                    var paragraph = original.AddParagraph(retained && line == lines[0] ? "" : line);
                    if (retained && line == lines[0]) {
                        paragraph.AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"), OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                        paragraph.AddText(line);
                    }
                    if (scenario == "comment") paragraph.AddComment("Verify address", "Ann Reviewer", "AR");
                    if (scenario == "blank" && line.Length == 0) paragraph.Edit(p => p.ParagraphProperties =
                        new ParagraphProperties(new Justification { Val = JustificationValues.Right }));
                    if (line != "Tail" && scenario is ("picture" or "section_removed_logo")) paragraph.AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"),
                        OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                }
                var anchor = edited.AddParagraph();
                if (retained) anchor.AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"),
                    OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                anchor.AddTextBox(lines[0], new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
                if (lines.Last() == "Tail") edited.AddParagraph("Tail");
                original.Save();
                edited.Save();
            }
            if (scenario == "centered") {
                using var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(source, true);
                package.MainDocumentPart!.Document.Body!.Elements<Paragraph>().Single().ParagraphProperties =
                    new ParagraphProperties(new Justification { Val = JustificationValues.Center });
            }
            if (hasSection) {
                using var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(source, true);
                package.MainDocumentPart!.Document.Body!.Elements<Paragraph>().First().ParagraphProperties =
                    new ParagraphProperties(new SectionProperties(new SectionType { Val = SectionMarkValues.NextPage }));
            }
            if (boxed.Length > 1) {
                using var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(target, true);
                var box = package.MainDocumentPart!.Document.Descendants<TextBoxContent>().Single();
                box.RemoveAllChildren();
                foreach (string line in boxed) box.Append(new Paragraph(new Run(new Text(line))));
            }

            WordDocumentComparer.Compare(source, target, output);

            using var rejected = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(ResolveRedline(output, prefix, false), false);
            var body = rejected.MainDocumentPart!.Document.Body!;
            Assert.Empty(body.Descendants<TextBoxContent>());
            Assert.Equal(lines, body.Elements<Paragraph>().Select(p => p.InnerText));
            if (scenario == "centered") Assert.Equal(JustificationValues.Center,
                body.Elements<Paragraph>().Single().ParagraphProperties?.Justification?.Val?.Value);
            if (hasSection) Assert.Equal(SectionMarkValues.NextPage,
                body.Elements<Paragraph>().First().ParagraphProperties?.SectionProperties?.GetFirstChild<SectionType>()?.Val?.Value);
            if (scenario == "blank") Assert.Equal(JustificationValues.Right,
                body.Elements<Paragraph>().ElementAt(1).ParagraphProperties?.Justification?.Val?.Value);
            if (scenario == "comment") {
                var paragraph = body.Elements<Paragraph>().Single();
                var id = Assert.Single(paragraph.Descendants<CommentReference>()).Id!.Value;
                Assert.Equal(id, Assert.Single(paragraph.Descendants<CommentRangeStart>()).Id!.Value);
                Assert.Equal(id, Assert.Single(paragraph.Descendants<CommentRangeEnd>()).Id!.Value);
                Assert.Contains(rejected.MainDocumentPart!.WordprocessingCommentsPart!.Comments!.Elements<Comment>(),
                    comment => comment.Id!.Value == id && comment.InnerText == "Verify address");
            }
            if (scenario is "picture" or "section_removed_logo" || retained) {
                var image = Assert.Single(body.Descendants<DocumentFormat.OpenXml.Drawing.Blip>());
                Assert.Same(body.Elements<Paragraph>().First(), image.Ancestors<Paragraph>().First());
            }
            using var accepted = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(ResolveRedline(output, prefix, true), false);
            var editedBody = accepted.MainDocumentPart!.Document.Body!;
            Assert.Equal(boxed, editedBody.Descendants<TextBoxContent>().Single().Elements<Paragraph>().Select(p => p.InnerText));
            Assert.Equal(lines.Last() == "Tail" ? new[] { string.Concat(boxed), "Tail" } : new[] { string.Concat(boxed) },
                editedBody.Elements<Paragraph>().Select(p => string.Concat(p.Descendants<Text>().Select(t => t.Text))));
            Assert.Null(editedBody.Elements<Paragraph>().First().ParagraphProperties?.Justification);
            Assert.Empty(editedBody.Elements<Paragraph>().SelectMany(p => p.Descendants<SectionProperties>()));
            if (retained) Assert.Single(editedBody.Descendants<DocumentFormat.OpenXml.Drawing.Blip>());
            else Assert.Empty(editedBody.Descendants<DocumentFormat.OpenXml.Drawing.Blip>());
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void CompareRedlineKeepsOneBookmarkWhenTextMovesIntoBox(bool retained) {
            string prefix = Path.Combine(_directoryWithFiles, $"compare_box_bookmark_{retained}");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            string editedText = retained ? "Address" : "Address extra";
            using (WordDocument original = WordDocument.Create(source))
            using (WordDocument edited = WordDocument.Create(target)) {
                original.AddParagraph("Address");
                edited.AddParagraph().AddTextBox(editedText, new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
                original.Save();
                edited.Save();
            }
            static void Mark(Paragraph paragraph, string id) {
                paragraph.InsertBefore(new BookmarkStart { Name = "Destination", Id = id }, paragraph.Elements<Run>().First());
                paragraph.Append(new BookmarkEnd { Id = id });
            }
            using (var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(source, true)) {
                Mark(package.MainDocumentPart!.Document.Body!.Elements<Paragraph>().Single(), "1");
            }
            if (retained) {
                using var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(target, true);
                Mark(package.MainDocumentPart!.Document.Descendants<TextBoxContent>().Single().Elements<Paragraph>().First(), "8");
            }
            WordDocumentComparer.Compare(source, target, output);

            static Body ReadBody(string path, string? expectedText = null) {
                using var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(path, false);
                var body = package.MainDocumentPart!.Document.Body!;
                var start = Assert.Single(body.Descendants<BookmarkStart>());
                Assert.Equal("Destination", start.Name!.Value);
                var end = Assert.Single(body.Descendants<BookmarkEnd>());
                Assert.Equal(start.Id!.Value, end.Id!.Value);
                if (expectedText != null) {
                    var range = body.Descendants().SkipWhile(node => node != start).TakeWhile(node => node != end);
                    Assert.Equal(expectedText, string.Concat(range.OfType<Text>().Select(text => text.Text)));
                }
                return body;
            }
            ReadBody(output);
            var rejected = ReadBody(ResolveRedline(output, prefix, false), "Address");
            Assert.Empty(rejected.Descendants<TextBoxContent>());
            Assert.Equal("Address", Assert.Single(rejected.Descendants<BookmarkStart>()).Parent!.InnerText);
            var accepted = ReadBody(ResolveRedline(output, prefix, true), editedText);
            Assert.Equal(editedText, Assert.Single(accepted.Descendants<TextBoxContent>()).InnerText);
        }

        [Fact]
        public void CompareRedlineRestoresBoxedTable() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_box_table");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            foreach (string file in new[] { source, target }) {
                using var document = WordDocument.Create(file);
                if (file == target) document.AddParagraph().AddTextBox("", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
                document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text = "Schedule";
                document.AddParagraph("Tail");
                document.Save();
            }
            using (var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(target, true)) {
                var body = package.MainDocumentPart!.Document.Body!;
                var table = body.Elements<Table>().Single();
                table.Remove();
                body.Descendants<TextBoxContent>().Single().PrependChild(table);
            }
            WordDocumentComparer.Compare(source, target, output);
            foreach (bool accept in new[] { false, true }) {
                using var result = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(ResolveRedline(output, prefix, accept), false);
                var body = result.MainDocumentPart!.Document.Body!;
                var table = Assert.Single(body.Descendants<Table>());
                Assert.Equal(accept, table.Parent is TextBoxContent);
                Assert.Equal("Schedule", Assert.Single(table.Descendants<TableCell>()).InnerText);
                Assert.Equal("ScheduleTail", string.Concat(body.Descendants<Text>().Select(text => text.Text)));
                Assert.Equal(accept ? new[] { "p", "p", "sectPr" } : new[] { "tbl", "p", "sectPr" }, body.ChildElements.Select(node => node.LocalName));
                Assert.Equal(accept, body.Descendants<TextBoxContent>().Any());
            }
        }

        [Theory]
        [InlineData("together")]
        [InlineData("emptyRun")]
        [InlineData("repeatedAnchor")]
        [InlineData("heading")]
        [InlineData("separate")]
        [InlineData("deletedBetween")]
        [InlineData("nested")]
        [InlineData("paragraphBookmark")]
        [InlineData("cellBookmark")]
        [InlineData("nestedBookmark")]
        [InlineData("spanningBookmark")]
        public void CompareRedlineRestoresBoxedTableGroups(string scenario) {
            string prefix = Path.Combine(_directoryWithFiles, "compare_box_tables_" + scenario);
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            bool bookmark = scenario.EndsWith("Bookmark", System.StringComparison.Ordinal);
            bool nested = scenario is "nested" or "nestedBookmark";
            bool multiple = !bookmark || scenario == "spanningBookmark";
            foreach (string file in new[] { source, target }) {
                bool edited = file == target;
                using (var document = WordDocument.Create(file)) {
                    if (scenario == "repeatedAnchor") document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text = "C";
                    if (scenario == "heading" && !edited) document.AddParagraph("Schedule");
                    if (edited) {
                        var holder = scenario == "heading" ? document.AddParagraph("Schedule") :
                            scenario == "emptyRun" ? document.AddParagraph("") : document.AddParagraph();
                        holder.AddTextBox("", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
                        if (scenario == "separate") document.AddParagraph().AddTextBox("", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
                    }
                    document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text = "A";
                    if (!edited && scenario == "deletedBetween") document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text = "Removed";
                    if (multiple) document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text = "B";
                    document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text = "C";
                    document.Save();
                }
                using var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(file, true);
                var body = package.MainDocumentPart!.Document.Body!;
                var tables = body.Elements<Table>().Skip(scenario == "repeatedAnchor" ? 1 : 0).ToArray();
                var cell = tables[0].Descendants<TableCell>().Single();
                if (nested) {
                    var inner = (Table)tables[0].CloneNode(true);
                    inner.Descendants<Text>().Single().Text = "Inner";
                    cell.Append(inner, new Paragraph());
                    cell = inner.Descendants<TableCell>().Single();
                }
                if (bookmark) {
                    var first = cell.Elements<Paragraph>().First();
                    var last = multiple ? tables[1].Descendants<Paragraph>().First() : first;
                    string id = edited ? "17" : "4";
                    var start = new BookmarkStart { Name = "Schedule", Id = id };
                    var end = new BookmarkEnd { Id = id };
                    if (scenario == "cellBookmark") {
                        first.InsertBeforeSelf(start);
                        last.InsertAfterSelf(end);
                    } else {
                        first.Elements<Run>().First().InsertBeforeSelf(start);
                        last.Append(end);
                    }
                }
                if (edited) {
                    var boxes = body.Descendants<TextBoxContent>().ToArray();
                    foreach (var table in tables.Take(tables.Length - 1)) {
                        table.Remove();
                        var box = table == tables[0] ? boxes.First() : boxes.Last();
                        box.InsertBefore(table, box.Elements<Paragraph>().First());
                    }
                }
            }

            WordDocumentComparer.Compare(source, target, output);
            foreach (bool accept in new[] { false, true }) {
                using var input = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(accept ? target : source, false);
                using var result = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(ResolveRedline(output, prefix, accept), false);
                var expected = input.MainDocumentPart!.Document.Body!;
                var actual = result.MainDocumentPart!.Document.Body!;
                Assert.Equal(expected.ChildElements.Select(e => e.LocalName), actual.ChildElements.Select(e => e.LocalName));
                Assert.Equal(expected.Descendants<Table>().Select(t => (t.Parent!.LocalName, t.InnerText)),
                    actual.Descendants<Table>().Select(t => (t.Parent!.LocalName, t.InnerText)));
                Assert.Equal(expected.Descendants<TextBoxContent>().Select(b => b.InnerText), actual.Descendants<TextBoxContent>().Select(b => b.InnerText));
                if (!bookmark) continue;
                var start = Assert.Single(actual.Descendants<BookmarkStart>());
                var end = Assert.Single(actual.Descendants<BookmarkEnd>());
                Assert.Equal("Schedule", start.Name!.Value);
                Assert.Equal(start.Id!.Value, end.Id!.Value);
                Assert.Equal(accept, start.Ancestors<TextBoxContent>().Any());
                Assert.Equal(accept, end.Ancestors<TextBoxContent>().Any());
                var range = actual.Descendants().SkipWhile(node => node != start).TakeWhile(node => node != end);
                Assert.Equal(nested ? "Inner" : multiple ? "AB" : "A", string.Concat(range.OfType<Text>().Select(t => t.Text)));
            }
        }

        [Theory]
        [InlineData("BackgroundImage.png")]
        [InlineData("EvotecLogo.png")]
        public void CompareRedlineRestoresBoxedPicture(string replacement) {
            string prefix = Path.Combine(_directoryWithFiles, "compare_box_image_" + replacement);
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            foreach (string file in new[] { source, target }) {
                using var document = WordDocument.Create(file);
                var holder = document.AddParagraph();
                holder.AddImage(Path.Combine(_directoryWithImages, file == target ? replacement : "EvotecLogo.png"),
                    OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                if (file == target) holder.AddTextBox("", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
                document.Save();
            }
            using (var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(target, true)) {
                var body = package.MainDocumentPart!.Document.Body!;
                var picture = body.Descendants<DocumentFormat.OpenXml.Drawing.Blip>().Single().Ancestors<DocumentFormat.OpenXml.Wordprocessing.Drawing>().First();
                picture.Remove();
                body.Descendants<TextBoxContent>().Single().Elements<Paragraph>().First().Append(new Run(picture));
            }
            WordDocumentComparer.Compare(source, target, output);
            foreach (bool accept in new[] { false, true }) {
                using var result = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(ResolveRedline(output, prefix, accept), false);
                var main = result.MainDocumentPart!;
                var body = main.Document.Body!;
                var image = Assert.Single(body.Descendants<DocumentFormat.OpenXml.Drawing.Blip>());
                Assert.Equal(accept, image.Ancestors<TextBoxContent>().Any());
                Assert.Equal(accept, body.Descendants<TextBoxContent>().Any());
                using var stream = main.GetPartById(image.Embed!.Value!).GetStream();
                using var bytes = new MemoryStream();
                stream.CopyTo(bytes);
                Assert.Equal(File.ReadAllBytes(Path.Combine(_directoryWithImages, accept ? replacement : "EvotecLogo.png")), bytes.ToArray());
            }
        }

        [Theory]
        [InlineData("outside", "OneTwo")]
        [InlineData("spanning", "OneTwo")]
        [InlineData("first", "One")]
        [InlineData("suffix", "Address")]
        public void CompareRedlineKeepsMovedBookmarkEndpoints(string scenario, string expected) {
            string prefix = Path.Combine(_directoryWithFiles, $"compare_box_range_{scenario}");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            using (WordDocument original = WordDocument.Create(source))
            using (WordDocument edited = WordDocument.Create(target)) {
                original.AddParagraph();
                edited.AddParagraph().AddTextBox("Address", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
                original.Save();
                edited.Save();
            }
            void Populate(string file, bool inBox) {
                using var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(file, true);
                var body = package.MainDocumentPart!.Document.Body!;
                DocumentFormat.OpenXml.OpenXmlCompositeElement story = inBox ? body.Descendants<TextBoxContent>().Single() : body;
                foreach (var paragraph in story.Elements<Paragraph>().ToArray()) paragraph.Remove();
                var first = story.PrependChild(new Paragraph())!;
                string id = inBox ? "19" : "2";
                if (scenario == "suffix") first.Append(new Run(new Text("Prefix ") { Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve }));
                first.Append(new BookmarkStart { Name = "Destination", Id = id }, new Run(new Text(scenario == "suffix" ? "Address" : "One")));
                var last = scenario == "suffix" ? first : story.InsertAfter(new Paragraph(new Run(new Text("Two"))), first)!;
                if (scenario == "outside" && inBox) {
                    last.Remove();
                    body.InsertAfter(last, body.Elements<Paragraph>().First());
                }
                (scenario == "spanning" || (scenario == "outside" && !inBox) ? last : first).Append(new BookmarkEnd { Id = id });
            }
            Populate(source, false);
            Populate(target, true);
            WordDocumentComparer.Compare(source, target, output);

            foreach (bool accept in new[] { false, true }) {
                using var result = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(ResolveRedline(output, prefix, accept), false);
                var body = result.MainDocumentPart!.Document.Body!;
                var start = Assert.Single(body.Descendants<BookmarkStart>());
                var end = Assert.Single(body.Descendants<BookmarkEnd>());
                Assert.Equal("Destination", start.Name!.Value);
                Assert.Equal(start.Id!.Value, end.Id!.Value);
                Assert.Equal(accept, start.Ancestors<TextBoxContent>().Any());
                Assert.Equal(accept, end.Ancestors<TextBoxContent>().Any());
                var range = body.Descendants().SkipWhile(node => node != start).TakeWhile(node => node != end);
                Assert.Equal(accept && scenario == "outside" ? "One" : expected, string.Concat(range.OfType<Text>().Select(text => text.Text)));
                Assert.Equal(scenario == "suffix" ? "Prefix Address" : "OneTwo", string.Concat(body.Descendants<Text>().Select(t => t.Text)));
            }
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void CompareRedlineKeepsRetainedCommentOnMovedText(bool linkedSource) {
            string prefix = Path.Combine(_directoryWithFiles, $"compare_box_retained_comment_{linkedSource}");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            using (WordDocument original = WordDocument.Create(source))
            using (WordDocument edited = WordDocument.Create(target)) {
                original.AddParagraph("Address").AddComment("Verify address", "Ann Reviewer", "AR");
                edited.AddParagraph("Address").AddComment("Verify address", "Ann Reviewer", "AR");
                edited.AddParagraph().AddTextBox("Address", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
                original.Save();
                edited.Save();
            }
            static CommentReference WrapReference(Paragraph paragraph) {
                var reference = paragraph.Descendants<CommentReference>().Single();
                var referenceRun = reference.Ancestors<Run>().First();
                var link = referenceRun.InsertBeforeSelf(new Hyperlink { Anchor = "Review" });
                referenceRun.Remove();
                link!.Append(referenceRun);
                return reference;
            }
            if (linkedSource) {
                using var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(source, true);
                WrapReference(package.MainDocumentPart!.Document.Body!.Elements<Paragraph>().Single());
            }
            using (var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(target, true)) {
                var body = package.MainDocumentPart!.Document.Body!;
                var paragraph = body.Elements<Paragraph>().First();
                paragraph.Remove();
                var box = body.Descendants<TextBoxContent>().Single();
                box.RemoveAllChildren();
                box.Append(paragraph);
                WrapReference(paragraph).Id = "42";
                paragraph.Descendants<CommentRangeStart>().Single().Id = "42";
                paragraph.Descendants<CommentRangeEnd>().Single().Id = "42";
                package.MainDocumentPart.WordprocessingCommentsPart!.Comments!.Elements<Comment>().Single().Id = "42";
            }
            WordDocumentComparer.Compare(source, target, output);
            foreach (bool accept in new[] { false, true }) {
                using var result = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(ResolveRedline(output, prefix, accept), false);
                var body = result.MainDocumentPart!.Document.Body!;
                var reference = Assert.Single(body.Descendants<CommentReference>());
                var comment = Assert.Single(result.MainDocumentPart.WordprocessingCommentsPart!.Comments!.Elements<Comment>());
                Assert.Equal("Verify address", comment.InnerText);
                Assert.Equal(comment.Id!.Value, reference.Id!.Value);
                Assert.Equal(accept, reference.Ancestors<TextBoxContent>().Any());
                Assert.Equal(accept || linkedSource, reference.Ancestors<Hyperlink>().Any());
                var start = Assert.Single(body.Descendants<CommentRangeStart>());
                var end = Assert.Single(body.Descendants<CommentRangeEnd>());
                Assert.Equal(reference.Id.Value, start.Id!.Value);
                Assert.Equal(reference.Id.Value, end.Id!.Value);
                Assert.Equal("Address", string.Concat(body.Descendants().SkipWhile(node => node != start)
                    .TakeWhile(node => node != end).OfType<Text>().Select(t => t.Text)));
            }
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void CompareRedlineKeepsOneLinkedLogoBesideMovedText(bool trailingBreak) {
            string prefix = Path.Combine(_directoryWithFiles, $"compare_box_linked_logo_{trailingBreak}");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            foreach (string file in new[] { source, target }) {
                using (WordDocument document = WordDocument.Create(file)) {
                    var paragraph = document.AddParagraph();
                    paragraph.AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"), OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                    if (file == source) paragraph.AddText("Address");
                    else paragraph.AddTextBox("Address", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
                    document.Save();
                }
                using var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(file, true);
                var run = package.MainDocumentPart!.Document.Body!.Descendants<DocumentFormat.OpenXml.Drawing.Blip>().Single().Ancestors<Run>().First();
                var shape = run.Elements<DocumentFormat.OpenXml.AlternateContent>().SingleOrDefault();
                if (shape != null) {
                    if (!trailingBreak) {
                        foreach (var lineBreak in shape.Descendants<Break>().ToArray()) lineBreak.Remove();
                    }
                    shape.Remove();
                    run.InsertAfterSelf(new Run(shape));
                }
                var link = run.InsertBeforeSelf(new Hyperlink { Anchor = "Logo" });
                run.Remove();
                link!.Append(run);
            }
            WordDocumentComparer.Compare(source, target, output);
            foreach (bool accept in new[] { false, true }) {
                using var result = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(ResolveRedline(output, prefix, accept), false);
                var body = result.MainDocumentPart!.Document.Body!;
                var logo = Assert.Single(body.Descendants<DocumentFormat.OpenXml.Drawing.Blip>());
                Assert.Equal("Logo", Assert.Single(logo.Ancestors<Hyperlink>()).Anchor!.Value);
                Assert.Equal(accept, body.Descendants<TextBoxContent>().Any());
                Assert.Equal(accept && trailingBreak, body.Descendants<Break>().Any());
                Assert.Equal("Address", string.Concat(body.Descendants<Text>().Select(t => t.Text)));
            }
        }

        [Fact]
        public void CompareRedlineKeepsADeletedCaptionInsideItsTextBox() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_removed_caption");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            using (WordDocument original = WordDocument.Create(source))
            using (WordDocument edited = WordDocument.Create(target)) {
                original.AddParagraph("Report").AddTextBox("Appendix", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
                original.AddParagraph();
                original.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text = "Owner";
                original.AddParagraph();
                edited.AddParagraph("Replacement");
                original.Save();
                edited.Save();
            }

            WordDocumentComparer.Compare(source, target, output);

            using var input = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(source, false);
            using var rejected = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(ResolveRedline(output, prefix, false), false);
            var expected = input.MainDocumentPart!.Document.Body!;
            var actual = rejected.MainDocumentPart!.Document.Body!;
            Assert.Equal(expected.Descendants<TextBoxContent>().Select(box => box.InnerText),
                actual.Descendants<TextBoxContent>().Select(box => box.InnerText));
            Assert.Equal(expected.InnerText, actual.InnerText);
            using var accepted = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(ResolveRedline(output, prefix, true), false);
            Assert.Equal("Replacement", accepted.MainDocumentPart!.Document.Body!.InnerText);
        }

        [Fact]
        public void CompareRedlineRestoresWrappedParagraphBesideTextBox() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_wrapped_paragraph_beside_box");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            using (WordDocument original = WordDocument.Create(source))
            using (WordDocument edited = WordDocument.Create(target)) {
                original.AddParagraph().AddTextBox("Address", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
                edited.AddParagraph("New heading");
                original.Save();
                edited.Save();
            }
            using (var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(source, true)) {
                var holder = package.MainDocumentPart!.Document.Body!.Elements<Paragraph>().Single();
                holder.InsertAfterSelf(new CustomXmlBlock(new Paragraph(new Run(new Text("Delivery instructions")))) { Element = "item" });
            }

            WordDocumentComparer.Compare(source, target, output);

            static string ReadParagraphText(string path) {
                using var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(path, false);
                return string.Concat(package.MainDocumentPart!.Document.Body!.Descendants<Text>().Select(text => text.Text));
            }

            Assert.Equal(ReadParagraphText(source), ReadParagraphText(ResolveRedline(output, prefix, false)));
            Assert.Equal(ReadParagraphText(target), ReadParagraphText(ResolveRedline(output, prefix, true)));
        }

        [Fact]
        public void CompareRedlineRestoresPictureInsideDeletedTextBoxOnce() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_picture_in_removed_box");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            using (WordDocument original = WordDocument.Create(source))
            using (WordDocument edited = WordDocument.Create(target)) {
                original.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"),
                    OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                edited.AddParagraph("New heading");
                original.Save();
                edited.Save();
            }
            using (var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(source, true)) {
                var holder = package.MainDocumentPart!.Document.Body!.Elements<Paragraph>().Single();
                var picture = holder.Elements<Run>().Single(run => run.Descendants<DocumentFormat.OpenXml.Drawing.Blip>().Any());
                picture.Remove();
                var content = new TextBoxContent(new Paragraph(new Run(new Text("Logo"))), new Paragraph(picture));
                var shape = new DocumentFormat.OpenXml.Vml.Shape(new DocumentFormat.OpenXml.Vml.TextBox(content)) {
                    Id = "LogoBox", Style = "width:120pt;height:72pt"
                };
                holder.Append(new Run(new Picture(shape)));
            }

            WordDocumentComparer.Compare(source, target, output);

            using var rejected = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(ResolveRedline(output, prefix, false), false);
            var image = Assert.Single(rejected.MainDocumentPart!.Document.Body!.Descendants<DocumentFormat.OpenXml.Drawing.Blip>());
            Assert.NotEmpty(image.Ancestors<TextBoxContent>());
        }

        [Fact]
        public void CompareRedlineRejectsOnlyTheInsertedDrawingInASharedRun() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_shared_drawing_run");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            using (WordDocument original = WordDocument.Create(source))
            using (WordDocument edited = WordDocument.Create(target)) {
                original.AddParagraph();
                original.AddParagraph().AddTextBox("Kept", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
                WordParagraph holder = edited.AddParagraph();
                holder.AddTextBox("New", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
                holder.AddTextBox("Kept", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
                original.Save();
                edited.Save();
            }
            using (var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(target, true)) {
                var body = package.MainDocumentPart!.Document.Body!;
                var drawings = body.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Select(node => node.CloneNode(true)).ToArray();
                body.Elements<Paragraph>().Single().RemoveAllChildren();
                body.Elements<Paragraph>().Single().Append(new Run(drawings));
            }
            WordDocumentComparer.Compare(source, target, output);
            foreach (bool accept in new[] { true, false }) {
                using var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(ResolveRedline(output, prefix, accept), false);
                var text = package.MainDocumentPart!.Document.Body!.Descendants<Text>().Select(node => node.Text);
                Assert.Equal(accept ? new[] { "New", "Kept" } : new[] { "Kept" }, text);
            }
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void CompareRedlineLeavesEquationRowsUntrackedWhenTextTrackingIsDisabled(bool insert) {
            string prefix = Path.Combine(_directoryWithFiles, $"compare_equation_row_{insert}");
            string plain = prefix + "_plain.docx", equation = prefix + "_math.docx", output = prefix + "_output.docx";
            CreateDocumentWithTables(plain, CreateComparisonTable(new[] { "A" }, new[] { "B" }));
            Table table = CreateComparisonTable(new[] { "A" }, new[] { "" }, new[] { "B" });
            table.Elements<TableRow>().ElementAt(1).Descendants<Paragraph>().Single().Append(
                new DocumentFormat.OpenXml.Math.OfficeMath(new DocumentFormat.OpenXml.Math.Run(new DocumentFormat.OpenXml.Math.Text("x+y"))));
            CreateDocumentWithTables(equation, table);
            WordDocumentComparer.Compare(insert ? plain : equation, insert ? equation : plain, output,
                new WordComparisonOptions { TrackTextFindings = false });
            using var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(ResolveRedline(output, prefix, false), false);
            var rows = package.MainDocumentPart!.Document.Body!.Descendants<TableRow>().Select(row => row.InnerText);
            Assert.Equal(insert ? new[] { "A", "x+y", "B" } : new[] { "A", "B" }, rows);
        }

        [Fact]
        public void CompareRedlinePlacesDeletedRowsAfterFilteredInsertions() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_filtered_insert");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            CreateDocumentWithTables(source, CreateComparisonTable(new[] { "A" }, new[] { "B" }, new[] { "C" }));
            CreateDocumentWithTables(target, CreateComparisonTable(new[] { "Formatting" }, new[] { "A" }, new[] { "C" }));
            WordDocumentComparer.Compare(source, target, output, new WordComparisonOptions { TrackFormattingFindings = false });
            using var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(ResolveRedline(output, prefix, false), false);
            Assert.Equal(new[] { "Formatting", "A", "B", "C" }, package.MainDocumentPart!.Document.Body!.Descendants<TableRow>().Select(row => row.InnerText));
        }

        [Fact]
        public void CompareRedlineRejectsAnInsertedEmptyTableAfterARetainedTable() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_inserted_empty_table");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            CreateDocumentWithTables(source, CreateComparisonTable(new[] { "Terms" }));
            CreateDocumentWithTables(target, CreateComparisonTable(new[] { "Terms" }), CreateComparisonTable(new[] { "" }));

            WordDocumentComparer.Compare(source, target, output);

            Assert.Equal(new[] { "Terms" }, TableTexts(ResolveRedline(output, prefix, false)));
            Assert.Equal(new[] { "Terms", "" }, TableTexts(ResolveRedline(output, prefix, true)));

            static string[] TableTexts(string path) {
                using var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(path, false);
                return package.MainDocumentPart!.Document.Body!.Elements<Table>().Select(table => table.InnerText).ToArray();
            }
        }

        [Fact]
        public void CompareRedlinePlacesDeletedTableBeforeTailAcrossAnEmptyDeletedTable() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_empty_table_anchor");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            using (WordDocument original = WordDocument.Create(source))
            using (WordDocument edited = WordDocument.Create(target)) {
                original.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text = "A";
                original.AddTable(1, 1);
                original.AddParagraph("Tail");
                edited.AddParagraph("Tail");
                original.Save();
                edited.Save();
            }
            WordDocumentComparer.Compare(source, target, output, new WordComparisonOptions {
                IncludedScopes = new System.Collections.Generic.HashSet<WordComparisonScope> { WordComparisonScope.Table }
            });
            using var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(ResolveRedline(output, prefix, false), false);
            Assert.Equal("ATail", package.MainDocumentPart!.Document.Body!.InnerText);
        }

        [Theory]
        [InlineData(true, false, true)]
        [InlineData(false, false, true)]
        [InlineData(true, true, true)]
        [InlineData(false, true, true)]
        [InlineData(true, true, false)]
        [InlineData(false, true, false)]
        public void CompareRedlineChangesOneLogicalRow(bool insert, bool nested, bool rowsOnly) {
            string prefix = Path.Combine(_directoryWithFiles, $"compare_logical_row_{insert}_{nested}_{rowsOnly}");
            string plain = prefix + "_plain.docx", extra = prefix + "_extra.docx", output = prefix + "_output.docx";
            Table before = CreateComparisonTable(new[] { "A" }, new[] { "C" });
            Table after = CreateComparisonTable(new[] { "A" }, new[] { nested ? "" : "B" }, new[] { "C" });
            if (nested) {
                TableCell middle = after.Elements<TableRow>().ElementAt(1).Elements<TableCell>().Single();
                middle.PrependChild(CreateComparisonTable(new[] { "B" }));
            } else {
                foreach (Table table in new[] { before, after }) {
                    TableRow first = table.Elements<TableRow>().First();
                    var wrapper = first.InsertBeforeSelf(new CustomXmlRow { Element = "data" });
                    first.Remove();
                    wrapper.Append(first);
                }
            }
            CreateDocumentWithTables(plain, before);
            CreateDocumentWithTables(extra, after);
            WordDocumentComparer.Compare(insert ? plain : extra, insert ? extra : plain, output, new WordComparisonOptions {
                IncludedScopes = rowsOnly ? new System.Collections.Generic.HashSet<WordComparisonScope> { WordComparisonScope.TableRow } : null
            });
            foreach (bool accept in new[] { true, false }) {
                using var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(ResolveRedline(output, prefix, accept), false);
                Assert.Equal(insert == accept ? "ABC" : "AC", package.MainDocumentPart!.Document.Body!.InnerText);
            }
        }

        [Fact]
        public void CompareRedlineKeepsTheFinalBlankAfterADeletedTable() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_table_ending");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            using (WordDocument original = WordDocument.Create(source))
            using (WordDocument edited = WordDocument.Create(target)) {
                original.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text = "Old schedule";
                original.AddParagraph();
                edited.AddParagraph();
                edited.AddParagraph("New schedule");
                edited.AddParagraph();
                original.Save();
                edited.Save();
            }

            WordDocumentComparer.Compare(source, target, output);

            using (var result = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(output, false)) {
                var blocks = result.MainDocumentPart!.Document.Body!.ChildElements
                    .Where(block => block is Paragraph or Table && block.InnerText.Length > 0);
                Assert.Equal(new[] { "New schedule", "Old schedule" }, blocks.Select(block => block.InnerText));
            }
            Assert.Equal(BodyBlocks(target), BodyBlocks(ResolveRedline(output, prefix, true)));
            Assert.Equal(BodyBlocks(source), BodyBlocks(ResolveRedline(output, prefix, false)));
        }

        // Each body paragraph as its text and picture count, and each table as "table".
        [Fact]
        public void CompareRedlineKeepsDeletedTablesTogetherAcrossBlankSeparators() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_replaced_table_group");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            using (WordDocument original = WordDocument.Create(source))
            using (WordDocument edited = WordDocument.Create(target)) {
                original.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text = "Morning";
                original.AddParagraph();
                original.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text = "Evening";
                original.AddParagraph();
                edited.AddParagraph();
                edited.AddHyperlink("Revised schedule", new System.Uri("https://example.org/schedule"));
                edited.AddParagraph();
                original.Save();
                edited.Save();
            }

            WordDocumentComparer.Compare(source, target, output);

            using (var result = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(output, false)) {
                var blocks = result.MainDocumentPart!.Document.Body!.ChildElements
                    .Where(block => block is Paragraph or Table && block.InnerText.Length > 0);
                Assert.Equal(new[] { "Revised schedule", "Morning", "Evening" },
                    blocks.Select(block => string.Concat(block.Descendants().Where(node => node is Text or DeletedText).Select(node => node.InnerText))));
            }
            Assert.Equal(BodyBlocks(target), BodyBlocks(ResolveRedline(output, prefix, true)));
            Assert.Equal(BodyBlocks(source), BodyBlocks(ResolveRedline(output, prefix, false)));
        }

        private static string[] BodyBlocks(string path) {
            using var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(path, false);
            return package.MainDocumentPart!.Document.Body!.ChildElements
                .Where(element => element is Paragraph or Table)
                .Select(element => element is Table ? "table"
                    : string.Concat(element.Descendants<Text>().Select(text => text.Text)) + " +" + element.Descendants<DocumentFormat.OpenXml.Drawing.Blip>().Count())
                .ToArray();
        }
    }
}
