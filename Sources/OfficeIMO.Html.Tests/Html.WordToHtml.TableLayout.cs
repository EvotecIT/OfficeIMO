using AngleSharp.Dom;
using AngleSharp.Html.Parser;
using OfficeIMO.Html;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using OfficeIMO.Word.OpenXml;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class HtmlWordToHtml {
        // A centred or right-aligned Word table came out against the left margin.
        [Theory]
        [InlineData(WordTableAlignment.Center, "margin-left:auto;margin-right:auto")]
        [InlineData(WordTableAlignment.Right, "margin-left:auto")]
        public void Test_WordToHtml_AlignedTableSitsWhereWordPutsIt(WordTableAlignment alignment, string margins) {
            using WordDocument document = WordDocument.Create();
            WordTable table = document.AddTable(1, 2);
            table.Alignment = alignment;

            string? style = SingleTable(document).GetAttribute("style");

            Assert.Contains(margins + ";", style, StringComparison.Ordinal);
            if (alignment == WordTableAlignment.Right) {
                Assert.DoesNotContain("margin-right", style, StringComparison.Ordinal);
            }
        }

        [Fact]
        public void Test_WordToHtml_CentredTableIgnoresItsIndent() {
            using WordDocument document = WordDocument.Create();
            WordTable table = document.AddTable(1, 2);
            table.Alignment = WordTableAlignment.Center;
            var properties = table.PropertiesNode();
            var indent = properties.Append(properties.CreateElement(WordXml.W, "tblInd"));
            indent.SetAttribute(WordXml.W, "w", "720");
            indent.SetAttribute(WordXml.W, "type", "dxa");

            string style = SingleTable(document).GetAttribute("style")!;

            Assert.StartsWith("margin-left:auto;margin-right:auto;", style.Substring(style.IndexOf("margin-left", StringComparison.Ordinal)), StringComparison.Ordinal);
            Assert.DoesNotContain("margin-left:36pt", style, StringComparison.Ordinal);
        }

        [Fact]
        public void Test_WordToHtml_AlignedTableRoundTripsItsAlignment() {
            using WordDocument document = WordDocument.Create();
            document.AddTable(1, 2).Alignment = WordTableAlignment.Center;

            using WordDocument roundTrip = HtmlConversionDocument.Parse(document.ToHtml()).ToWord(new HtmlWordExportOptions());

            Assert.Equal(WordTableAlignment.Center, Assert.Single(roundTrip.Tables).Alignment);
        }

        // The share was of the first section's text column, so a table in a landscape section was too wide.
        [Fact]
        public void Test_WordToHtml_FixedWidthTableIsAShareOfItsOwnSectionsTextColumn() {
            using WordDocument document = WordDocument.Create();
            document.Sections[0].PageSetup.Size.PageSize = WordPageSize.Letter;
            document.AddTable(1, 2).Width = WordTableWidth.Length(OfficeLength.Points(234));
            WordSection landscape = document.AddSection(WordSectionBreakType.NextPage);
            landscape.PageSetup.Size.PageSize = WordPageSize.Letter;
            landscape.PageSetup.Orientation = OfficePageOrientation.Landscape;
            document.AddTable(1, 2).Width = WordTableWidth.Length(OfficeLength.Points(324));

            IElement[] tables = new HtmlParser().ParseDocument(document.ToHtml()).QuerySelectorAll("table").ToArray();

            // Portrait Letter leaves 468pt between 1in margins and landscape 648pt.
            Assert.Equal(new[] { "width:50%", "width:50%" },
                tables.Select(_ => _.GetAttribute("style")!.Split(';')[0]).ToArray());
        }

        [Fact]
        public void Test_WordToHtml_RowKeepsItsHeight() {
            using WordDocument document = WordDocument.Create();
            WordTable table = document.AddTable(3, 1);
            table.Rows[0].MinimumHeight = OfficeLength.Points(20);
            table.Rows[1].Height = OfficeLength.Points(30);

            Assert.Equal(
                new[] { "height:20pt", "height:30pt", null },
                SingleTable(document).QuerySelectorAll("tr").Select(_ => _.GetAttribute("style")).ToArray());
        }

        [Fact]
        public void Test_WordToHtml_RowHeightRoundTripsUnderStrictCss() {
            using WordDocument document = WordDocument.Create();
            WordTable table = document.AddTable(3, 1);
            table.Rows[0].MinimumHeight = OfficeLength.Points(20);
            table.Rows[1].Height = OfficeLength.Points(30);

            HtmlToWordResult conversion = HtmlConversionDocument.Parse(document.ToHtml(new WordHtmlExportOptions { IncludeDefaultCss = false }))
                .ConvertToWordWithEvidence(new HtmlWordExportOptions { UnsupportedCssHandling = WordHtmlUnsupportedCssHandling.Error });
            using WordDocument roundTrip = conversion.Value;

            // HTML has no exact row height, so both come back as Word's at-least height.
            Assert.Equal(
                new OfficeLength?[] { OfficeLength.Points(20), OfficeLength.Points(30), null },
                Assert.Single(roundTrip.Tables).Rows.Select(_ => _.MinimumHeight).ToArray());
            Assert.DoesNotContain(conversion.Report.Diagnostics, _ => _.Code.StartsWith("unsupported-css-", StringComparison.Ordinal));
        }

        // Cells had the browser's default padding instead of Word's cell margins.
        [Fact]
        public void Test_WordToHtml_CellPaddingIsWordsCellMargin() {
            using WordDocument document = WordDocument.Create();
            WordTable table = document.AddTable(1, 3);
            table.StyleDetails!.MarginDefaultTop = OfficeLength.Points(2);
            table.StyleDetails.MarginDefaultLeft = OfficeLength.Points(10);
            table.Rows[0].Cells[2].MarginLeft = OfficeLength.Points(15);
            table.Rows[0].Cells[2].MarginBottom = OfficeLength.Points(0);
            using WordDocument plain = WordDocument.Create();
            plain.AddTable(1, 1);

            Assert.Equal("padding:0 5.4pt 0 5.4pt", CellPadding(Assert.Single(SingleTable(plain).QuerySelectorAll("td"))));
            Assert.Equal(
                new[] { "padding:2pt 5.4pt 0 10pt", "padding:2pt 5.4pt 0 10pt", "padding:2pt 5.4pt 0 15pt" },
                SingleTable(document).QuerySelectorAll("td").Select(CellPadding).ToArray());

            static string CellPadding(IElement cell) =>
                Assert.Single(cell.GetAttribute("style")!.Split(';'), _ => _.StartsWith("padding:", StringComparison.Ordinal));
        }

        [Fact]
        public void Test_WordToHtml_CellMarginRoundTrips() {
            using WordDocument document = WordDocument.Create();
            document.AddTable(1, 1).Rows[0].Cells[0].MarginLeft = OfficeLength.Points(15);

            using WordDocument roundTrip = HtmlConversionDocument.Parse(document.ToHtml()).ToWord(new HtmlWordExportOptions());

            WordTableCell cell = Assert.Single(Assert.Single(roundTrip.Tables).Rows[0].Cells);
            Assert.Equal(OfficeLength.Points(15), cell.MarginLeft);
        }

        // In a right-to-left table the start margin is on the right and the end margin on the left.
        [Fact]
        public void Test_WordToHtml_RightToLeftTableCellMarginsUseStartAndEndSides() {
            using WordDocument document = WordDocument.Create();
            WordTable table = document.AddTable(1, 1);
            var properties = table.PropertiesNode();
            properties.Append(properties.CreateElement(WordXml.W, "bidiVisual"));
            var margins = properties.Append(properties.CreateElement(WordXml.W, "tblCellMar"));
            foreach (var (side, twips) in new[] { ("start", "300"), ("end", "100") }) {
                var margin = margins.Append(margins.CreateElement(WordXml.W, side));
                margin.SetAttribute(WordXml.W, "w", twips);
                margin.SetAttribute(WordXml.W, "type", "dxa");
            }

            string style = Assert.Single(SingleTable(document).QuerySelectorAll("td")).GetAttribute("style")!;

            Assert.Contains("padding:0 15pt 0 5pt", style.Split(';'));
        }

        [Fact]
        public void Test_WordToHtml_DefaultCellMarginsRoundTripWithoutCellMargins() {
            using WordDocument document = WordDocument.Create();
            document.AddTable(1, 2);

            using WordDocument roundTrip = HtmlConversionDocument.Parse(document.ToHtml()).ToWord(new HtmlWordExportOptions());

            Assert.All(Assert.Single(roundTrip.Tables).Rows[0].Cells,
                cell => Assert.Equal(new OfficeLength?[] { null, null, null, null },
                    new[] { cell.MarginTop, cell.MarginRight, cell.MarginBottom, cell.MarginLeft }));
        }

        // A rotated header cell lay flat.
        [Theory]
        [InlineData(WordTextDirection.BottomToTopLeftToRight, "sideways-lr")]
        [InlineData(WordTextDirection.TopToBottomRightToLeft, "vertical-rl")]
        [InlineData(WordTextDirection.TopToBottomRightToLeftRotated, "vertical-rl")]
        [InlineData(WordTextDirection.TopToBottomLeftToRightRotated, "vertical-lr")]
        public void Test_WordToHtml_CellTextDirectionIsAWritingMode(WordTextDirection direction, string writingMode) {
            using WordDocument document = WordDocument.Create();
            document.AddTable(1, 2).Rows[0].Cells[0].TextDirection = direction;

            IElement[] cells = SingleTable(document).QuerySelectorAll("td").ToArray();

            Assert.Contains("writing-mode:" + writingMode, cells[0].GetAttribute("style")!.Split(';'));
            Assert.DoesNotContain("writing-mode", cells[1].GetAttribute("style"), StringComparison.Ordinal);
        }

        [Theory]
        [InlineData(WordTextDirection.BottomToTopLeftToRight)]
        [InlineData(WordTextDirection.TopToBottomRightToLeft)]
        public void Test_WordToHtml_CellTextDirectionRoundTrips(WordTextDirection direction) {
            using WordDocument document = WordDocument.Create();
            document.AddTable(1, 1).Rows[0].Cells[0].TextDirection = direction;

            HtmlToWordResult conversion = HtmlConversionDocument.Parse(document.ToHtml(new WordHtmlExportOptions { IncludeDefaultCss = false }))
                .ConvertToWordWithEvidence(new HtmlWordExportOptions { UnsupportedCssHandling = WordHtmlUnsupportedCssHandling.Error });
            using WordDocument roundTrip = conversion.Value;

            Assert.Equal(direction, Assert.Single(Assert.Single(roundTrip.Tables).Rows[0].Cells).TextDirection);
        }

        private static IElement SingleTable(WordDocument document) =>
            Assert.Single(new HtmlParser().ParseDocument(document.ToHtml()).QuerySelectorAll("table"));
    }
}
