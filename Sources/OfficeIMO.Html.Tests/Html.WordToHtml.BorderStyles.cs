using OfficeIMO.Html;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class HtmlWordToHtml {
        // The CSS width of a Word border is every line and gap of its stack, so a compound border
        // keeps its two or three lines in a browser.
        [Theory]
        [InlineData(WordBorderStyle.Single, 0.5, "0.5pt solid")]
        [InlineData(WordBorderStyle.Double, 0.5, "1.5pt double")]
        [InlineData(WordBorderStyle.Triple, 0.5, "2.5pt double")]
        [InlineData(WordBorderStyle.ThickThinSmallGap, 3, "4.5pt double")]
        [InlineData(WordBorderStyle.ThinThickMediumGap, 3, "6pt double")]
        [InlineData(WordBorderStyle.ThinThickLargeGap, 3, "5.25pt double")]
        [InlineData(WordBorderStyle.ThinThickThinSmallGap, 3, "6pt double")]
        [InlineData(WordBorderStyle.ThreeDEngrave, 0.75, "2.25pt groove")]
        [InlineData(WordBorderStyle.ThreeDEmboss, 3, "6pt ridge")]
        [InlineData(WordBorderStyle.Inset, 1, "1pt inset")]
        [InlineData(WordBorderStyle.Outset, 1, "1pt outset")]
        [InlineData(WordBorderStyle.DotDash, 1, "1pt dashed")]
        [InlineData(WordBorderStyle.DashSmallGap, 1, "1pt dashed")]
        [InlineData(WordBorderStyle.Dotted, 1, "1pt dotted")]
        public void Test_WordToHtml_BorderStyles_UseNearestCssStyleAndWholeWidth(WordBorderStyle style, double linePoints, string expected) {
            using var document = WordDocument.Create();
            var paragraph = document.AddParagraph("Bordered");
            paragraph.Borders.LeftStyle = style;
            paragraph.Borders.LeftSize = OfficeLength.Points(linePoints);
            paragraph.Borders.LeftColorValue = "112233";
            var cell = document.AddTable(1, 1).Rows[0].Cells[0];
            cell.Borders.TopStyle = style;
            cell.Borders.TopSize = OfficeLength.Points(linePoints);
            cell.Borders.TopColorValue = "112233";

            var html = new AngleSharp.Html.Parser.HtmlParser().ParseDocument(document.ToHtml());

            var paragraphStyle = html.QuerySelectorAll("p").Single(_ => _.TextContent == "Bordered").GetAttribute("style");
            Assert.Contains($"border-left:{expected} #112233", paragraphStyle);
            Assert.Contains($"border-top:{expected} #112233", html.QuerySelector("td")!.GetAttribute("style"));
        }

        [Theory]
        [InlineData(WordBorderStyle.Single, 0.5)]
        [InlineData(WordBorderStyle.Double, 0.5)]
        [InlineData(WordBorderStyle.Double, 0.75)]
        [InlineData(WordBorderStyle.ThreeDEngrave, 0.75)]
        [InlineData(WordBorderStyle.ThreeDEmboss, 3)]
        [InlineData(WordBorderStyle.Inset, 1)]
        [InlineData(WordBorderStyle.Outset, 1)]
        public void Test_WordToHtml_BorderStyles_RoundTripKeepsStyleAndLineWidth(WordBorderStyle style, double linePoints) {
            using var document = WordDocument.Create();
            var paragraph = document.AddParagraph("Bordered");
            paragraph.Borders.LeftStyle = style;
            paragraph.Borders.LeftSize = OfficeLength.Points(linePoints);
            var cell = document.AddTable(1, 1).Rows[0].Cells[0];
            cell.Borders.TopStyle = style;
            cell.Borders.TopSize = OfficeLength.Points(linePoints);

            using var roundTrip = HtmlConversionDocument.Parse(document.ToHtml(new WordHtmlExportOptions { DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None } })).ToWord(new HtmlWordExportOptions());

            var roundTripParagraph = roundTrip.Paragraphs.Single(_ => _.Text == "Bordered");
            Assert.Equal(style, roundTripParagraph.Borders.LeftStyle);
            Assert.Equal(OfficeLength.Points(linePoints), roundTripParagraph.Borders.LeftSize);
            var roundTripCell = roundTrip.Tables[0].Rows[0].Cells[0];
            Assert.Equal(style, roundTripCell.Borders.TopStyle);
            Assert.Equal(OfficeLength.Points(linePoints), roundTripCell.Borders.TopSize);
        }

        [Fact]
        public void Test_HtmlToWord_BevelWidthsBetweenFlankRangesNeverNarrowTheLine() {
            double[] cssWidths = { 4.25, 4.375, 4.5, 5, 5.125, 5.25, 5.5, 5.875, 6, 6.5 };
            foreach (string css in new[] { "groove", "ridge" }) {
                double previous = 0;
                foreach (double width in cssWidths) {
                    string value = width.ToString(System.Globalization.CultureInfo.InvariantCulture);
                    using var document = HtmlConversionDocument.Parse($"<p style=\"border-left:{value}pt {css} #000000\">Bevel</p>").ToWord(new HtmlWordExportOptions());
                    double line = Math.Round(document.Paragraphs.Single(_ => _.Text == "Bevel").Borders.LeftSize!.Value.ToPoints() * 8) / 8;
                    Assert.True(line >= previous, $"{width}pt {css} gave a {line}pt line, narrower than {previous}pt.");
                    Assert.True(line == 2.875 || line == 3 || width < 4.5 || width >= 6, $"{width}pt {css} gave {line}pt.");
                    previous = line;
                }
            }
        }

        // A zero-width border draws nothing whatever its style, and it replaces an earlier border.
        [Theory]
        [InlineData("0px groove red")]
        [InlineData("0 ridge red")]
        [InlineData("0pt inset red")]
        [InlineData("0px outset red")]
        [InlineData("0px solid red")]
        public void Test_HtmlToWord_BorderStyles_ZeroWidthTableCellBorderIsInvisible(string border) {
            string html = $"<table style=\"border-collapse:collapse\"><tr><td style=\"border:2px solid blue;border:{border}\">A</td></tr></table>";

            using var document = HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());

            var cell = document.Tables.Single().Rows[0].Cells[0];
            Assert.All(new[] { cell.Borders.LeftStyle, cell.Borders.RightStyle, cell.Borders.TopStyle, cell.Borders.BottomStyle },
                _ => Assert.True(_ is null or WordBorderStyle.None or WordBorderStyle.Nil, $"Border style {_} is visible."));
        }

        // Bevel styles have CSS styles of their own, so they are not approximations; a compound
        // border drawn as CSS double still is. Without cell spacing the table's borders collapse,
        // where CSS draws inset and outset as ridge and groove but Word draws a single line.
        [Theory]
        [InlineData(WordBorderStyle.Inset, false, false)]
        [InlineData(WordBorderStyle.Outset, false, false)]
        [InlineData(WordBorderStyle.Inset, true, true)]
        [InlineData(WordBorderStyle.Outset, true, true)]
        [InlineData(WordBorderStyle.ThreeDEngrave, true, false)]
        [InlineData(WordBorderStyle.ThreeDEmboss, true, false)]
        [InlineData(WordBorderStyle.Triple, false, true)]
        public void Test_WordToHtml_BorderStyles_OnlyApproximatedTableBordersAreReported(WordBorderStyle style, bool collapsed, bool reported) {
            using var document = WordDocument.Create();
            var table = document.AddTable(1, 1, WordTableStyle.TableNormal);
            if (!collapsed) {
                table.StyleDetails!.CellSpacing = OfficeLength.Points(2);
            }
            table.Rows[0].Cells[0].Borders.TopStyle = style;
            table.Rows[0].Cells[0].Borders.TopSize = OfficeLength.Points(1);

            document.ToHtml(new WordHtmlExportOptions(), out var report);

            Assert.Equal(reported, report.Diagnostics.Any(_ => _.Code == "word-table-border-pattern-approximated"));
        }
}
}
