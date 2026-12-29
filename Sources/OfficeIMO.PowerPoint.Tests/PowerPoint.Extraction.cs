using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using OfficeIMO.PowerPoint;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;

namespace OfficeIMO.Tests {
    public class PowerPointExtractionTests {
        [Fact]
        public void ExtractMarkdownChunks_IncludesTablesAndAllNotesText() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");

            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    slide.AddTitle("Quarterly Review");
                    slide.AddTextBox("Agenda");

                    PowerPointTable table = slide.AddTable(2,2);
                    table.GetRow(0).GetCell(0).Text = "Region";
                    table.GetRow(0).GetCell(1).Text = "Revenue";
                    table.GetRow(1).GetCell(0).Text = "North";
                    table.GetRow(1).GetCell(1).Text = "120";

                    slide.Notes.Text = "Presenter reminder";
                    presentation.Save();
                }

                AppendNotesParagraph(filePath, "Second note paragraph");

                using (PowerPointDocument presentation = PowerPointDocument.Load(filePath, new PowerPointLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                    PowerPointExtractChunk chunk = presentation.ExtractMarkdownChunks(
                        sourcePath: filePath).Single();

                    Assert.Contains("## Slide 1", chunk.Markdown);
                    Assert.Contains("Agenda", chunk.Markdown);
                    Assert.Contains("### Table 1", chunk.Markdown);
                    Assert.Contains("| Region | Revenue |", chunk.Markdown);
                    Assert.Contains("| North | 120 |", chunk.Markdown);
                    Assert.Contains("### Notes", chunk.Markdown);
                    Assert.Contains("Presenter reminder", chunk.Markdown);
                    Assert.Contains("Second note paragraph", chunk.Markdown);
                    Assert.Null(chunk.Warnings);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void ExtractMarkdownChunks_RespectsOptionsAndContinuesLongSlides() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");

            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    slide.AddTextBox(new string('A', 400));

                    PowerPointTable table = slide.AddTable(2,1);
                    table.GetRow(0).GetCell(0).Text = "Header";
                    table.GetRow(1).GetCell(0).Text = "Value";

                    slide.Notes.Text = "Private note";
                    presentation.Save();
                }

                using (PowerPointDocument presentation = PowerPointDocument.Load(filePath, new PowerPointLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                    PowerPointExtractChunk[] chunks = presentation.ExtractMarkdownChunks(
                        new PowerPointExtractionExtensions.PowerPointExtractOptions {
                            IncludeNotes = false,
                            IncludeTables = false
                        },
                        new PowerPointExtractChunkingOptions { MaxChars = 256 },
                        sourcePath: filePath).ToArray();

                    string markdown = string.Concat(chunks.Select(chunk => chunk.Markdown));
                    Assert.DoesNotContain("### Table", markdown);
                    Assert.DoesNotContain("### Notes", markdown);
                    Assert.Equal(400, markdown.Count(character => character == 'A'));
                    Assert.All(chunks, chunk => {
                        Assert.InRange(chunk.Markdown!.Length, 1, 256);
                        Assert.Equal(1, chunk.Location.Slide);
                    });
                    Assert.Equal(chunks.Length, chunks.Select(chunk => chunk.Id).Distinct().Count());
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void ExtractMarkdownChunks_DoesNotSplitSurrogatePairAtLimit() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            const string Emoji = "\U0001F600";
            slide.AddTextBox(new string('A', 400) + Emoji + " after");
            string complete = presentation.ExtractMarkdownChunks()
                .Single().Markdown;
            int emojiOffset = complete.IndexOf(Emoji,
                StringComparison.Ordinal);
            Assert.True(emojiOffset >= 0);

            string[] parts = presentation.ExtractMarkdownChunks(
                chunking: new PowerPointExtractChunkingOptions {
                    // The long line starts a chunk of its own, so the limit falls inside the emoji.
                    MaxChars = emojiOffset - complete.LastIndexOf('\n', emojiOffset)
                }).Select(chunk => chunk.Markdown!).ToArray();

            Assert.Single(parts, part => part.Contains(Emoji, StringComparison.Ordinal));
            Assert.All(parts, part => Assert.False(char.IsHighSurrogate(part[part.Length - 1]) || char.IsLowSurrogate(part[0])));
        }

        [Theory]
        [InlineData("Row")]
        [InlineData("---Row")]
        public void ExtractMarkdownChunks_RepeatsTheHeaderWhereALongTableContinues(string prefix) {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointTable table = presentation.AddSlide().AddTable(60, 1);
            table.GetRow(0).GetCell(0).Text = "Header";
            for (int row = 1; row < 60; row++) table.GetRow(row).GetCell(0).Text = prefix + row;

            string[] parts = presentation.ExtractMarkdownChunks(chunking: new PowerPointExtractChunkingOptions { MaxChars = 300 })
                .Select(chunk => chunk.Markdown!).ToArray();

            Assert.True(parts.Length > 1);
            Assert.All(parts.Skip(1), part => Assert.StartsWith("| Header |\n| --- |\n| " + prefix, part));
            Assert.Equal(Enumerable.Range(1, 59).Select(row => "| " + prefix + row + " |"),
                parts.SelectMany(part => part.Split('\n')).Where(line => line.StartsWith("| " + prefix, StringComparison.Ordinal)));
        }

        [Fact]
        public void ExtractMarkdownChunks_KeepsATableHeaderWithItsSeparator() {
            foreach (int length in Enumerable.Range(180, 70)) {
                using PowerPointDocument presentation = PowerPointDocument.Create();
                PowerPointSlide slide = presentation.AddSlide();
                slide.AddTextBox(new string('A', length));
                PowerPointTable table = slide.AddTable(2, 1);
                table.GetRow(0).GetCell(0).Text = "Header";
                table.GetRow(1).GetCell(0).Text = "Value";

                string[] parts = presentation.ExtractMarkdownChunks(chunking: new PowerPointExtractChunkingOptions { MaxChars = 256 })
                    .Select(chunk => chunk.Markdown!).ToArray();
                Assert.All(parts, part => Assert.InRange(part.Length, 1, 256));
                string value = Assert.Single(parts, part => part.Contains("| Value |", StringComparison.Ordinal));
                Assert.Contains("| Header |\n| --- |\n| Value |", value, StringComparison.Ordinal);
                Assert.All(parts, part => Assert.False(part.EndsWith("| Header |", StringComparison.Ordinal)));
            }
        }

        [Fact]
        public void ExtractMarkdownChunks_SkipsLongRunsOfBlankLines() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            presentation.AddSlide().Notes.SetParagraphs(new[] { "first" + new string('\n', 600) + "last" });
            string[] parts = presentation.ExtractMarkdownChunks(chunking: new PowerPointExtractChunkingOptions { MaxChars = 256 })
                .Select(chunk => chunk.Markdown!).ToArray();
            Assert.Contains("first", parts[0], StringComparison.Ordinal);
            Assert.Equal("last", parts[parts.Length - 1]);
            Assert.All(parts, part => Assert.False(string.IsNullOrWhiteSpace(part)));
        }

        [Fact]
        public void ExtractMarkdownChunks_PreservesParagraphSemanticsLinksAndShapeOrder() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            slide.AddTitle("Extraction contract");

            PowerPointTextBox list = slide.AddTextBox(string.Empty);
            list.SetBullets(new[] { "Parent bullet" });
            list.AddList(new[] { "Nested bullet" }, level: 1);
            list.AddNumberedList(new[] { "Third item", "Fourth item" },
                PowerPointNumberingScheme.AlphaLowerCharacterParenR,
                start: 3);
            PowerPointParagraph closing = list.AddParagraph("Closing paragraph");
            closing.ClearBullet();

            PowerPointTextBox prose = slide.AddTextBox(string.Empty);
            prose.SetParagraphs(new[] { "First paragraph", "Second paragraph" });

            PowerPointTextBox wideNumber = slide.AddTextBox(string.Empty);
            wideNumber.SetNumberedList(new[] { "Hundredth item" },
                PowerPointNumberingScheme.ArabicPeriod, start: 100);
            wideNumber.AddList(new[] { "Arrow child" }, level: 1,
                bulletChar: '\u2192');

            PowerPointTable table = slide.AddTable(2,2);
            table.GetCell(0, 0).Text = "Region";
            table.GetCell(0, 1).Text = "Revenue";
            table.GetCell(1, 0).Text = "North";
            table.GetCell(1, 1).Text = "120";

            PowerPointTextBox afterTable = slide.AddTextBox("Read ");
            afterTable.Paragraphs[0].AddText("the guide")
                .Hyperlink("https://example.test/guide");
            afterTable.Paragraphs[0].AddText(" and ");
            afterTable.Paragraphs[0].AddText("roadmap")
                .Hyperlink("Quarter 1.pptx");
            slide.Notes.Text = "Speaker reminder";

            string markdown = presentation.ExtractMarkdownChunks().Single().Markdown;

            Assert.DoesNotContain("\r", markdown, StringComparison.Ordinal);
            Assert.Contains("### Extraction contract", markdown, StringComparison.Ordinal);
            Assert.Contains("- • Parent bullet", markdown, StringComparison.Ordinal);
            Assert.Contains("    - • Nested bullet", markdown, StringComparison.Ordinal);
            Assert.Contains("3. c) Third item", markdown, StringComparison.Ordinal);
            Assert.Contains("4. d) Fourth item", markdown, StringComparison.Ordinal);
            Assert.Contains("4. d) Fourth item\n\nClosing paragraph", markdown, StringComparison.Ordinal);
            Assert.Contains("First paragraph\n\nSecond paragraph", markdown, StringComparison.Ordinal);
            Assert.Contains("100. Hundredth item\n     - → Arrow child",
                markdown, StringComparison.Ordinal);
            Assert.Contains("| Region | Revenue |", markdown, StringComparison.Ordinal);
            Assert.Contains("Read [the guide](<https://example.test/guide>)", markdown, StringComparison.Ordinal);
            Assert.Contains("[roadmap](<Quarter%201.pptx>)", markdown, StringComparison.Ordinal);
            Assert.Contains("### Notes", markdown, StringComparison.Ordinal);
            Assert.Contains("Speaker reminder", markdown, StringComparison.Ordinal);

            int listPosition = markdown.IndexOf("- • Parent bullet", StringComparison.Ordinal);
            int tablePosition = markdown.IndexOf("### Table 1", StringComparison.Ordinal);
            int afterTablePosition = markdown.IndexOf("Read [the guide]", StringComparison.Ordinal);
            Assert.True(listPosition >= 0 && listPosition < tablePosition,
                "The list textbox should be emitted before the table.");
            Assert.True(tablePosition < afterTablePosition,
                "The table should be emitted before the following textbox.");
        }

        [Fact]
        public void ExtractMarkdownChunks_RestartsNumberingAtListBoundaries() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointTextBox text = slide.AddTextBox(string.Empty);
            text.SetNumberedList(new[] { "Before one", "Before two" });
            text.AddParagraph("Plain boundary").ClearBullet();
            PowerPointParagraph restarted = text.AddParagraph("After one");
            restarted.Numbered(PowerPointNumberingScheme.ArabicPeriod);
            PowerPointParagraph parentOne = text.AddParagraph("Parent one");
            parentOne.Numbered(PowerPointNumberingScheme.ArabicPeriod);
            PowerPointParagraph childOne = text.AddParagraph("Child one");
            childOne.Numbered(PowerPointNumberingScheme.ArabicPeriod);
            childOne.Level = 1;
            PowerPointParagraph parentTwo = text.AddParagraph("Parent two");
            parentTwo.Numbered(PowerPointNumberingScheme.ArabicPeriod);
            PowerPointParagraph childTwo = text.AddParagraph("Child restart");
            childTwo.Numbered(PowerPointNumberingScheme.ArabicPeriod);
            childTwo.Level = 1;

            string markdown = presentation.ExtractMarkdownChunks()
                .Single().Markdown;

            Assert.Contains("2. Before two\n\nPlain boundary\n\n1. After one",
                markdown, StringComparison.Ordinal);
            Assert.Contains("2. Parent one\n    1. Child one\n3. Parent two\n    1. Child restart",
                markdown, StringComparison.Ordinal);
        }

        [Fact]
        public void ExtractMarkdownChunks_ClampsMalformedListLevelsBeforeIndentAllocation() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointTextBox text = presentation.AddSlide().AddTextBox(string.Empty);
            PowerPointParagraph paragraph = text.AddParagraph("Bounded child");
            paragraph.Bullet();
            paragraph.EditFixtureParagraph(markup => markup.ParagraphProperties!.Level = 1_000_000);

            string markdown = presentation.ExtractMarkdownChunks().Single().Markdown;

            Assert.Contains(new string(' ', 32) + "-", markdown, StringComparison.Ordinal);
            Assert.DoesNotContain(new string(' ', 36) + "-", markdown, StringComparison.Ordinal);
        }

        private static void AppendNotesParagraph(string filePath, string text) {
            using PresentationDocument document = PresentationDocument.Open(filePath, true);
            NotesSlidePart notesPart = document.PresentationPart!.SlideParts.First().NotesSlidePart!;
            Shape notesShape = notesPart.NotesSlide!.CommonSlideData!.ShapeTree!.Elements<Shape>().First();
            var textBody = notesShape.TextBody!;
            textBody.Append(new A.Paragraph(
                new A.Run(new A.Text(text)),
                new A.EndParagraphRunProperties { Language = "en-US" }));
            notesPart.NotesSlide.Save();
        }
    }
}
