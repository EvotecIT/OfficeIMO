using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests;

public partial class Word {
    // A heading set smaller than its style takes its line height from its text, as body text does,
    // so the next paragraph starts where it would after a plain paragraph of the same text.
    [Fact]
    public void SaveAsPdf_HeadingSetSmallerThanItsStyleTakesTheLineHeightOfItsText() {
        Assert.Equal(ReadGapToNextLine("Normal"), ReadGapToNextLine("Heading1"), 2);

        static double ReadGapToNextLine(string styleId) {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("Placeholder").Style = WordParagraphStyles.Heading1;
            // The heading style asks for 24 pt text; both runs of the paragraph are 10 pt.
            WordPartXml.EditStyles(document, styles => {
                var heading = styles.Elements<W.Style>().Single(item => item.StyleId == "Heading1");
                var runProperties = heading.StyleRunProperties ??= new W.StyleRunProperties();
                runProperties.RemoveAllChildren<W.FontSize>();
                runProperties.Append(new W.FontSize { Val = "48" });
            });
            WordPartXml.EditBody(document, body => {
                body.RemoveAllChildren<W.Paragraph>();
                body.InsertAt(Paragraph(styleId, "Caption", " text"), 0);
                body.InsertAt(Paragraph("Normal", "Following"), 1);
            });
            using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
                IncludePageNumbers = false,
                PdfOptions = { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() }
            }).ToBytes());
            var words = pdf.GetPage(1).GetWords().ToList();
            return words.Single(word => word.Text == "Caption").Letters[0].StartBaseLine.Y -
                words.Single(word => word.Text == "Following").Letters[0].StartBaseLine.Y;
        }

        static W.Paragraph Paragraph(string styleId, params string[] runs) {
            var paragraph = new W.Paragraph(new W.ParagraphProperties(new W.ParagraphStyleId { Val = styleId },
                new W.SpacingBetweenLines { Before = "0", After = "0", Line = "276", LineRule = W.LineSpacingRuleValues.Auto }));
            // A bookmark ahead of the text, as Word leaves for a heading's navigation target.
            paragraph.Append(new W.BookmarkStart { Id = "1", Name = "_Toc1" }, new W.BookmarkEnd { Id = "1" });
            foreach (string text in runs)
                paragraph.Append(new W.Run(new W.RunProperties(new W.RunFonts { Ascii = "Arial", HighAnsi = "Arial" }, new W.FontSize { Val = "20" }),
                    new W.Text(text) { Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve }));
            return paragraph;
        }
    }
}
