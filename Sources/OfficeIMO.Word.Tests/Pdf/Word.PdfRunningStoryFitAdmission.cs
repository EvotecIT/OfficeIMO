using OfficeIMO.Word;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Theory]
        [InlineData(false, false)]
        [InlineData(false, true)]
        [InlineData(true, false)]
        [InlineData(true, true)]
        public void SaveAsPdf_OrdinaryRunningStoriesRequireTheCompleteWrappedHeightToFit(bool footer, bool largeRun) {
            using WordDocument document = CreateJoinedParagraphDocument();
            WordHeaderFooter story = footer ? document.PageSetup.Footer : document.PageSetup.Header;
            WordParagraph paragraph = story.AddParagraph("Small ");
            paragraph.FontSize = global::OfficeIMO.OfficeLength.Points(8);
            if (largeRun) {
                paragraph.AddText("Large").FontSize = global::OfficeIMO.OfficeLength.Points(800);
            } else {
                paragraph.AddText(string.Concat(Enumerable.Repeat("ALPHA BETA ", 600)));
            }
            document.AddParagraph("BODY");

            using var pdf = OpenJoinedParagraphPdf(document);
            Assert.Equal(1, pdf.NumberOfPages);
            Assert.Contains("BODY", pdf.GetPage(1).Text);
        }

        [Theory]
        [InlineData(false, false)]
        [InlineData(false, true)]
        [InlineData(true, false)]
        [InlineData(true, true)]
        public void SaveAsPdf_OrdinaryRunningStoriesReserveTheOppositePhysicalFrame(bool footer, bool oppositeTable) {
            using WordDocument document = CreateJoinedParagraphDocument();
            document.Sections[0].PageSetup.Size.PaperSize = WordPaperSize.Letter;
            document.Sections[0].PageSetup.Margins.Top = document.Sections[0].PageSetup.Margins.Bottom = global::OfficeIMO.OfficeLength.Points(72D);
            document.Sections[0].PageSetup.Margins.HeaderDistance = document.Sections[0].PageSetup.Margins.FooterDistance = global::OfficeIMO.OfficeLength.Points(36D);
            WordHeaderFooter story = footer ? document.PageSetup.Footer : document.PageSetup.Header;
            WordParagraph paragraph = story.AddParagraph("STORY");
            paragraph.Edit(xml => xml.ParagraphProperties = new W.ParagraphProperties(new W.SpacingBetweenLines {
                Before = "0", After = "0", Line = "14600", LineRule = W.LineSpacingRuleValues.Exact }));
            if (oppositeTable) {
                WordHeaderFooter opposite = footer ? document.PageSetup.Header : document.PageSetup.Footer;
                opposite.AddTable(1, 1).Rows[0].Cells[0].AddParagraph("REQUIRED");
            }
            document.AddParagraph("BODY");

            using var pdf = OpenJoinedParagraphPdf(document);
            Assert.Equal(1, pdf.NumberOfPages);
            Assert.Contains("BODY", pdf.GetPage(1).Text);
            Assert.Contains("STORY", pdf.GetPage(1).Text);
            if (oppositeTable) Assert.Contains("REQUIRED", pdf.GetPage(1).Text);
        }

        [Theory]
        [InlineData(false, 1)]
        [InlineData(false, 10)]
        [InlineData(true, 1)]
        [InlineData(true, 10)]
        public void SaveAsPdf_OrdinaryRunningStoryFitUsesTheActualPageNumber(bool footer, int start) {
            using WordDocument document = CreateJoinedParagraphDocument();
            document.Sections[0].PageSetup.Size.PaperSize = WordPaperSize.Letter;
            WordPartXml.EditSectionProperties(document.Sections[0], properties => properties.AddChild(new W.PageNumberType { Start = start }, true));
            WordHeaderFooter story = footer ? document.PageSetup.Footer : document.PageSetup.Header;
            WordParagraph paragraph = story.AddParagraph();
            paragraph.AddField(WordFieldType.Page);
            paragraph.Edit(xml => {
                foreach (W.Run run in xml.Descendants<W.Run>()) {
                    run.RunProperties = new W.RunProperties(new W.RunFonts { Ascii = "Arial", HighAnsi = "Arial" },
                        new W.FontSize { Val = "900" }, new W.FontSizeComplexScript { Val = "900" });
                }
            });
            document.AddParagraph("BODY");

            using var pdf = OpenJoinedParagraphPdf(document);
            Assert.Equal(1, pdf.NumberOfPages);
            Assert.Contains("BODY", pdf.GetPage(1).Text);
            Assert.Contains(start.ToString(), pdf.GetPage(1).Text);
        }

        [Theory]
        [InlineData(false, 13000, 40)]
        [InlineData(true, 13000, 40)]
        // The page has 56 points below this header, which hold only the smaller line.
        [InlineData(false, 14000, 40)]
        [InlineData(false, 14000, 90)]
        [InlineData(true, 14000, 90)]
        public void SaveAsPdf_OrdinaryRunningHeaderRetainsRoomForTheFirstBodyLine(bool afterPageBreak, int headerLine, int fontSize) {
            using WordDocument document = CreateJoinedParagraphDocument();
            document.Sections[0].PageSetup.Size.PaperSize = WordPaperSize.Letter;
            document.Sections[0].PageSetup.Margins.Bottom = global::OfficeIMO.OfficeLength.Points(72D);
            document.Sections[0].PageSetup.Margins.HeaderDistance = global::OfficeIMO.OfficeLength.Points(36D);
            WordParagraph header = document.PageSetup.Header.AddParagraph("HEADER");
            header.Edit(xml => xml.ParagraphProperties = new W.ParagraphProperties(new W.SpacingBetweenLines {
                Before = "0", After = "0", Line = headerLine.ToString(), LineRule = W.LineSpacingRuleValues.Exact }));
            if (afterPageBreak) document.AddParagraph("FIRST").AddBreak(WordBreakType.Page);
            document.AddParagraph("BODY").FontSize = global::OfficeIMO.OfficeLength.Points(fontSize);

            using var pdf = OpenJoinedParagraphPdf(document);
            Assert.Equal(afterPageBreak ? 2 : 1, pdf.NumberOfPages);
            if (afterPageBreak) Assert.Contains("FIRST", pdf.GetPage(1).Text);
            Assert.Contains("HEADER", pdf.GetPage(pdf.NumberOfPages).Text);
            Assert.Contains("BODY", pdf.GetPage(pdf.NumberOfPages).Text);
        }
    }
}
