using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        private const string CaptionEquation = "<m:oMath xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:r><m:t>x</m:t></m:r></m:oMath>";

        [Fact]
        public void Test_AddCaption_NumbersTablesPicturesAndEquations() {
            string filePath = Path.Combine(_directoryWithFiles, "Captions.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                WordTableOfContents figures = document.AddTableOfContents();
                WordTable table = document.AddTable(2, 2);
                WordImage network = document.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"));
                WordImage latency = document.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"));
                WordEquation equation = document.AddEquation(CaptionEquation);

                document.AddCaption(table, new WordCaptionOptions { Text = "Signals" });
                // The later picture is captioned first, so its number is only right after a field update.
                document.AddCaption(latency, new WordCaptionOptions { Text = "Latency" });
                document.AddCaption(network, new WordCaptionOptions { Text = "Network", Position = WordCaptionPosition.Above });
                document.AddCaption(equation);

                Assert.Equal(new[] { "Table 1: Signals", "Figure 1: Network", "Figure 1: Latency", "Equation 1" }, CaptionTexts(document));

                document.UpdateFields();
                WordCaptionListRefreshReport list = figures.RefreshCaptionList(new WordCaptionListRefreshOptions { SequenceIdentifier = "Figure" });

                Assert.Equal(new[] { "Figure 1: Network", "Figure 2: Latency" }, list.Entries.Select(entry => entry.Text).ToArray());
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Body body = WordPartXml.Body(document);
                Paragraph[] captions = body.Elements<Paragraph>()
                    .Where(paragraph => paragraph.ParagraphProperties?.ParagraphStyleId?.Val?.Value == "Caption").ToArray();
                Assert.Equal(new[] { "Table 1: Signals", "Figure 1: Network", "Figure 2: Latency", "Equation 1" },
                    captions.Select(paragraph => string.Concat(paragraph.Descendants<Text>().Select(text => text.Text))).ToArray());
                Assert.Equal(new[] { " SEQ Table \\* ARABIC ", " SEQ Figure \\* ARABIC ", " SEQ Figure \\* ARABIC ", " SEQ Equation \\* ARABIC " },
                    captions.Select(paragraph => paragraph.Descendants<FieldCode>().Single().Text).ToArray());
                Assert.IsType<Table>(captions[0].NextSibling());
                Assert.True(captions[1].NextSibling()!.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Any());
                Assert.True(captions[2].PreviousSibling()!.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Any());

                Style style = Assert.Single(WordPartXml.Styles(document).Elements<Style>(), item => item.StyleId == "Caption");
                Assert.Equal("caption", style.StyleName!.Val!.Value);
            }
        }

        [Fact]
        public void Test_AddCaption_ChapterNumbersRestartAfterEachHeading() {
            string filePath = Path.Combine(_directoryWithFiles, "CaptionsChapters.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                WordList chapters = document.AddList(WordListStyle.Headings111);
                chapters.AddItem("Introduction").Style = WordParagraphStyle.Heading1;
                WordImage first = document.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"));
                WordImage second = document.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"));
                chapters.AddItem("Results").Style = WordParagraphStyle.Heading1;
                WordImage third = document.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"));

                var options = new WordCaptionOptions { ChapterHeadingLevel = 1 };
                document.AddCaption(third, options);
                document.AddCaption(first, options);
                document.AddCaption(second, options);
                Assert.Equal(new[] { "Figure 1-1", "Figure 1-2", "Figure 2-1" }, CaptionTexts(document));

                WordFieldUpdateReport report = document.UpdateFields();
                Assert.All(report.Results, result => Assert.Equal(WordFieldUpdateStatus.Updated, result.Status));
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Paragraph[] captions = WordPartXml.Body(document).Elements<Paragraph>()
                    .Where(paragraph => paragraph.ParagraphProperties?.ParagraphStyleId?.Val?.Value == "Caption").ToArray();
                Assert.Equal(new[] { "Figure 1-1", "Figure 1-2", "Figure 2-1" },
                    captions.Select(paragraph => string.Concat(paragraph.Descendants<Text>().Select(text => text.Text))).ToArray());
                Assert.All(captions, paragraph => Assert.Equal(new[] { " STYLEREF 1 \\s ", " SEQ Figure \\* ARABIC \\s 1 " },
                    paragraph.Descendants<FieldCode>().Select(code => code.Text).ToArray()));
            }
        }

        private static string[] CaptionTexts(WordDocument document) => WordPartXml.Body(document).Elements<Paragraph>()
            .Where(paragraph => paragraph.ParagraphProperties?.ParagraphStyleId?.Val?.Value == "Caption")
            .Select(paragraph => string.Concat(paragraph.Descendants<Text>().Select(text => text.Text)))
            .ToArray();
    }
}
