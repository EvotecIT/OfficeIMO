using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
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
            // The second digit of 10 goes to a line of its own, for which the page has no room.
            Assert.Contains("1", pdf.GetPage(1).Text);
        }

        // The second section goes on in Roman numerals. No numbering style writes zero, so that label is plain text.
        [Theory]
        [InlineData(0, "0||A-0|", "1|D|A-|1", "2|r|A-|2")]
        [InlineData(5, "0|D|A-|5", "2|r|A-|7")]
        public void SaveAsPdf_PageLabelsMatchTheNumbersInTheFooter(int start, params string[] expected) {
            using WordDocument document = WordDocument.Create();
            document.Sections[0].AddPageNumbering(start);
            document.AddParagraph("FIRST").AddBreak(WordBreakType.Page);
            document.AddParagraph("SECOND");
            WordSection section = document.AddSection();
            section.AddPageNumbering(null, WordNumberFormat.LowerRoman);
            section.AddParagraph("THIRD");

            byte[] bytes = document.ToPdf(new WordPdfExportOptions {
                PdfOptions = new OfficeIMO.Pdf.PdfCreateOptions { IncludePageLabels = true, PageLabelPrefix = "A-" }
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

            Assert.Equal(expected, OfficeIMO.Pdf.PdfInspector.Inspect(bytes).PageLabels
                .Select(label => label.StartPageIndex + "|" + label.Style + "|" + label.Prefix + "|" + label.StartNumber));
        }

        // The section's dashes belong to its page number; a field with its own format and the page count have none.
        [Fact]
        public void SaveAsPdf_PageNumberStandsBetweenTheDashesOfItsSection() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("BODY");
            WordPartXml.EditSectionProperties(document.Sections[0], section => section.AddChild(new W.PageNumberType { Start = 7, Format = W.NumberFormatValues.NumberInDash }));
            foreach (string field in new[] { "PAGE", "PAGE \\* Arabic", "NUMPAGES" })
                document.PageSetup.Footer.AddParagraph("F:").Edit(paragraph =>
                    paragraph.Append(new W.SimpleField(new W.Run(new W.Text("0"))) { Instruction = field }));

            using var pdf = OpenJoinedParagraphPdf(document);
            string text = string.Concat(pdf.GetPage(1).Letters.Select(letter => letter.Value)).Replace(" ", "");
            Assert.Contains("F:-7-F:7F:1", text);
        }

        // Character spacing and a footer font of the export take the field through other routes, where its own format counts too.
        // Fields without spacing keep theirs as well, also where only one of them has a format or both stand in one paragraph.
        [Theory]
        [InlineData(false, 20, "PAGE|PAGE \\* Arabic|PAGE \\* ROMAN", "F:-7-F:7F:VII")]
        [InlineData(true, 20, "PAGE|PAGE \\* Arabic|PAGE \\* ROMAN", "F:-7-F:7F:VII")]
        [InlineData(true, 0, "PAGE|PAGE \\* Arabic|PAGE \\* ROMAN", "F:-7-F:7F:VII")]
        [InlineData(true, 0, "PAGE|PAGE \\* Arabic", "F:-7-F:7")]
        [InlineData(true, 0, "PAGE \\* Arabic", "F:7")]
        [InlineData(true, 0, "PAGE,PAGE \\* Arabic", "F:-7-7")]
        public void SaveAsPdf_PageNumberWithItsOwnFormatHasNoDashes(bool footerFont, int spacing, string fields, string expected) {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("BODY");
            WordPartXml.EditSectionProperties(document.Sections[0], section => section.AddChild(new W.PageNumberType { Start = 7, Format = W.NumberFormatValues.NumberInDash }));
            foreach (string line in fields.Split('|'))
                document.PageSetup.Footer.AddParagraph("F:").Edit(paragraph => {
                    foreach (string field in line.Split(','))
                        paragraph.Append(new W.SimpleField(new W.Run(new W.RunProperties(new W.Spacing { Val = spacing }), new W.Text("0"))) { Instruction = field });
                });

            var options = new OfficeIMO.Pdf.PdfCreateOptions();
            if (footerFont) options.FooterFontSize = global::OfficeIMO.OfficeLength.Points(11D);
            using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToPdf(new WordPdfExportOptions { PdfOptions = options, IncludePageNumbers = false })
                .ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
            string text = string.Concat(pdf.GetPage(1).Letters.Select(letter => letter.Value)).Replace(" ", "");
            Assert.Contains(expected, text);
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
