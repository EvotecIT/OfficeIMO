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
        [InlineData(OfficeHorizontalAlignment.Center, "margin-left:auto;margin-right:auto")]
        [InlineData(OfficeHorizontalAlignment.Right, "margin-left:auto")]
        public void Test_WordToHtml_AlignedTableSitsWhereWordPutsIt(OfficeHorizontalAlignment alignment, string margins) {
            using WordDocument document = WordDocument.Create();
            WordTable table = document.AddTable(1, 2);
            table.Alignment = alignment;

            string? style = SingleTable(document).GetAttribute("style");

            Assert.Contains(margins + ";", style, StringComparison.Ordinal);
            if (alignment == OfficeHorizontalAlignment.Right) {
                Assert.DoesNotContain("margin-right", style, StringComparison.Ordinal);
            }
        }

        [Fact]
        public void Test_WordToHtml_CentredTableIgnoresItsIndent() {
            using WordDocument document = WordDocument.Create();
            WordTable table = document.AddTable(1, 2);
            table.Alignment = OfficeHorizontalAlignment.Center;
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
            document.AddTable(1, 2).Alignment = OfficeHorizontalAlignment.Center;

            using WordDocument roundTrip = HtmlConversionDocument.Parse(document.ToHtml()).ToWord(new HtmlWordExportOptions());

            Assert.Equal(OfficeHorizontalAlignment.Center, Assert.Single(roundTrip.Tables).Alignment);
        }

        // The share was of the first section's text column, so a table in a landscape section was too wide.
        [Fact]
        public void Test_WordToHtml_FixedWidthTableIsAShareOfItsOwnSectionsTextColumn() {
            using WordDocument document = WordDocument.Create();
            document.Sections[0].PageSetup.Size.PaperSize = WordPaperSize.Letter;
            document.AddTable(1, 2).Width = WordTableWidth.Length(OfficeLength.Points(234));
            WordSection landscape = document.AddSection(WordSectionBreakType.NextPage);
            landscape.PageSetup.Size.PaperSize = WordPaperSize.Letter;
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

            HtmlToWordResult conversion = HtmlConversionDocument.Parse(document.ToHtml(new WordHtmlExportOptions { DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None } }))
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
            table.Rows[0].Cells[2].PaddingLeft = OfficeLength.Points(15);
            table.Rows[0].Cells[2].PaddingBottom = OfficeLength.Points(0);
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
            document.AddTable(1, 1).Rows[0].Cells[0].PaddingLeft = OfficeLength.Points(15);

            using WordDocument roundTrip = HtmlConversionDocument.Parse(document.ToHtml()).ToWord(new HtmlWordExportOptions());

            WordTableCell cell = Assert.Single(Assert.Single(roundTrip.Tables).Rows[0].Cells);
            Assert.Equal(OfficeLength.Points(15), cell.PaddingLeft);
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
                    new[] { cell.PaddingTop, cell.PaddingRight, cell.PaddingBottom, cell.PaddingLeft }));
        }

        // A rotated header cell lay flat.
        [Theory]
        [InlineData(WordTextDirection.BottomToTopLeftToRight, "sideways-lr")]
        [InlineData(WordTextDirection.TopToBottomRightToLeft, "vertical-rl")]
        [InlineData(WordTextDirection.TopToBottomRightToLeftRotated, "vertical-rl")]
        [InlineData(WordTextDirection.TopToBottomLeftToRightRotated, "vertical-lr")]
        [InlineData(WordTextDirection.TopToBottomLeftToRightRotated2010, "vertical-lr")]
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

            HtmlToWordResult conversion = HtmlConversionDocument.Parse(document.ToHtml(new WordHtmlExportOptions { DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None } }))
                .ConvertToWordWithEvidence(new HtmlWordExportOptions { UnsupportedCssHandling = WordHtmlUnsupportedCssHandling.Error });
            using WordDocument roundTrip = conversion.Value;

            Assert.Equal(direction, Assert.Single(Assert.Single(roundTrip.Tables).Rows[0].Cells).TextDirection);
        }

        // A row's exception to the table's cell margins applies to that row's cells.
        [Fact]
        public void Test_WordToHtml_RowCellMarginExceptionPadsThatRow() {
            using WordDocument document = WordDocument.Create();
            WordTable table = document.AddTable(2, 1);
            var row = table.Rows[0].RowNode;
            var exception = row.InsertBefore(row.CreateElement(WordXml.W, "tblPrEx"), row.FirstChild);
            var margins = exception.Append(exception.CreateElement(WordXml.W, "tblCellMar"));
            var margin = margins.Append(margins.CreateElement(WordXml.W, "top"));
            margin.SetAttribute(WordXml.W, "w", "240");
            margin.SetAttribute(WordXml.W, "type", "dxa");

            Assert.Equal(new[] { "padding:12pt 5.4pt 0 5.4pt", "padding:0 5.4pt 0 5.4pt" }, CellPaddings(document));
        }

        // A table style's first-row cell margin pads the first row.
        [Fact]
        public void Test_WordToHtml_TableStyleConditionalCellMarginPadsItsRegion() {
            using WordDocument document = WordDocument.Create();
            WordTable table = document.AddTable(2, 1);
            UseTableStyleWithRegionTopMargin(document, table, "firstRow");
            table.ConditionalFormattingFirstRow = true;

            Assert.Equal(new[] { "padding:12pt 5.4pt 0 5.4pt", "padding:0 5.4pt 0 5.4pt" }, CellPaddings(document));
        }

        // Word applies a conditional cell margin to the whole row, so a first-column margin pads every cell.
        [Fact]
        public void Test_WordToHtml_ConditionalCellMarginPadsTheWholeRow() {
            using WordDocument document = WordDocument.Create();
            WordTable table = document.AddTable(1, 2);
            UseTableStyleWithRegionTopMargin(document, table, "firstCol");
            table.ConditionalFormattingFirstRow = false;
            table.ConditionalFormattingFirstColumn = true;

            Assert.Equal(new[] { "padding:12pt 5.4pt 0 5.4pt", "padding:12pt 5.4pt 0 5.4pt" }, CellPaddings(document));
        }

        private static void UseTableStyleWithRegionTopMargin(WordDocument document, WordTable table, string regionType) {
            var styles = WordRunFormatting.GetStylesRoot(document);
            var style = styles.Append(styles.CreateElement(WordXml.W, "style"));
            style.SetAttribute(WordXml.W, "type", "table");
            style.SetAttribute(WordXml.W, "styleId", "PaddedRegion");
            style.Append(style.CreateElement(WordXml.W, "name")).SetAttribute(WordXml.W, "val", "Padded Region");
            var region = style.Append(style.CreateElement(WordXml.W, "tblStylePr"));
            region.SetAttribute(WordXml.W, "type", regionType);
            var cellProperties = region.Append(region.CreateElement(WordXml.W, "tcPr"));
            var margins = cellProperties.Append(cellProperties.CreateElement(WordXml.W, "tcMar"));
            var margin = margins.Append(margins.CreateElement(WordXml.W, "top"));
            margin.SetAttribute(WordXml.W, "w", "240");
            margin.SetAttribute(WordXml.W, "type", "dxa");
            var properties = table.PropertiesNode();
            var styleReference = properties.WChild("tblStyle");
            if (styleReference.IsNone) styleReference = properties.InsertBefore(properties.CreateElement(WordXml.W, "tblStyle"), properties.FirstChild);
            styleReference.SetAttribute(WordXml.W, "val", "PaddedRegion");
        }

        // When a margin element has start or end, it wins over the transitional left or right, at every level.
        [Theory]
        [InlineData("cell")]
        [InlineData("rowException")]
        [InlineData("tableStyleRegion")]
        [InlineData("table")]
        public void Test_WordToHtml_StartCellMarginWinsOverLeft(string level) {
            using WordDocument document = WordDocument.Create();
            WordTable table = document.AddTable(1, 1);
            AddCellMargins(document, table, level, ("left", 120), ("start", 240), ("right", 60), ("end", 180));

            Assert.Equal(new[] { "padding:0 9pt 0 12pt" }, CellPaddings(document));
        }

        // ECMA-376 defines the transitional left and right as the leading and trailing edges, so in a
        // right-to-left table left is the cell's right side.
        [Theory]
        [InlineData("cell")]
        [InlineData("rowException")]
        [InlineData("tableStyleRegion")]
        [InlineData("table")]
        public void Test_WordToHtml_RightToLeftTableLeftCellMarginIsTheLeadingEdge(string level) {
            using WordDocument document = WordDocument.Create();
            WordTable table = document.AddTable(1, 1);
            var properties = table.PropertiesNode();
            properties.Append(properties.CreateElement(WordXml.W, "bidiVisual"));
            AddCellMargins(document, table, level, ("left", 240), ("right", 60));

            Assert.Equal(new[] { "padding:0 12pt 0 3pt" }, CellPaddings(document));
        }

        private static void AddCellMargins(WordDocument document, WordTable table, string level, params (string Side, int Twips)[] sides) {
            if (level == "tableStyleRegion") {
                UseTableStyleWithRegionTopMargin(document, table, "firstRow");
                table.ConditionalFormattingFirstRow = true;
            }
            var row = table.Rows[0].RowNode;
            var properties = table.PropertiesNode();
            var margins = level switch {
                "cell" => table.Rows[0].Cells[0].Node().GetOrPrependChild(WordXml.W, "tcPr")
                    .Append(table.Rows[0].Cells[0].Node().CreateElement(WordXml.W, "tcMar")),
                "rowException" => row.InsertBefore(row.CreateElement(WordXml.W, "tblPrEx"), row.FirstChild)
                    .Append(row.CreateElement(WordXml.W, "tblCellMar")),
                "tableStyleRegion" => WordRunFormatting.GetStylesRoot(document).WElements("style")
                    .Single(style => style.WAttr("styleId") == "PaddedRegion")
                    .WChild("tblStylePr").WChild("tcPr").WChild("tcMar"),
                _ => properties.Append(properties.CreateElement(WordXml.W, "tblCellMar"))
            };
            margins.WChild("top").Remove();
            foreach (var (side, twips) in sides) {
                var margin = margins.Append(margins.CreateElement(WordXml.W, side));
                margin.SetAttribute(WordXml.W, "w", twips.ToString(System.Globalization.CultureInfo.InvariantCulture));
                margin.SetAttribute(WordXml.W, "type", "dxa");
            }
        }

        // A nil cell margin is not a margin, so the table's applies.
        [Fact]
        public void Test_WordToHtml_NilCellMarginTakesTheTablesMargin() {
            using WordDocument document = WordDocument.Create();
            WordTable table = document.AddTable(1, 1);
            var properties = table.PropertiesNode();
            var margins = properties.Append(properties.CreateElement(WordXml.W, "tblCellMar"));
            var margin = margins.Append(margins.CreateElement(WordXml.W, "left"));
            margin.SetAttribute(WordXml.W, "w", "240");
            margin.SetAttribute(WordXml.W, "type", "dxa");
            WordTableCell cell = table.Rows[0].Cells[0];
            cell.PaddingLeft = OfficeLength.Points(0);
            cell.Node().WChild("tcPr").WChild("tcMar").WChild("left").SetAttribute(WordXml.W, "type", "nil");

            Assert.Equal(new[] { "padding:0 5.4pt 0 12pt" }, CellPaddings(document));
        }

        [Fact]
        public void Test_HtmlToWord_CellWritingModeUsesTheWinningDeclaration() {
            using WordDocument document = HtmlConversionDocument.Parse(
                "<table><tr><td style=\"writing-mode:vertical-rl !important\">a</td>" +
                "<td style=\"writing-mode:vertical-rl;writing-mode:horizontal-tb\">b</td></tr></table>").ToWord(new HtmlWordExportOptions());

            Assert.Equal(new WordTextDirection?[] { WordTextDirection.TopToBottomRightToLeft, null },
                Assert.Single(document.Tables).Rows[0].Cells.Select(_ => _.TextDirection).ToArray());
        }

        // Word has no right-to-left sideways direction; the cell is read as vertical-rl and the loss reported.
        [Fact]
        public void Test_HtmlToWord_SidewaysRightToLeftCellIsReported() {
            HtmlToWordResult conversion = HtmlConversionDocument.Parse("<table><tr><td style=\"writing-mode:sideways-rl\">a</td></tr></table>")
                .ConvertToWordWithEvidence(new HtmlWordExportOptions());
            using WordDocument document = conversion.Value;

            Assert.Equal(WordTextDirection.TopToBottomRightToLeft, Assert.Single(document.Tables).Rows[0].Cells[0].TextDirection);
            Assert.Contains(conversion.Report.Diagnostics, _ => _.Code.StartsWith("unsupported-css-", StringComparison.Ordinal));
        }

        [Fact]
        public void Test_HtmlToWord_RowHeightUsesTheWinningDeclaration() {
            using WordDocument document = HtmlConversionDocument.Parse(
                "<table><tr style=\"height:20pt;height:auto\"><td>a</td></tr><tr style=\"height:auto;height:20pt\"><td>b</td></tr></table>")
                .ToWord(new HtmlWordExportOptions());

            Assert.Equal(new OfficeLength?[] { null, OfficeLength.Points(20) },
                Assert.Single(document.Tables).Rows.Select(_ => _.MinimumHeight).ToArray());
        }

        // The winning declaration, by priority and skipping invalid values, decides both the value and its diagnostic.
        [Theory]
        [InlineData("writing-mode:sideways-rl !important;writing-mode:vertical-rl", WordTextDirection.TopToBottomRightToLeft, true)]
        [InlineData("writing-mode:vertical-rl !important;writing-mode:sideways-rl", WordTextDirection.TopToBottomRightToLeft, false)]
        [InlineData("writing-mode:vertical-rl;writing-mode:garbage", WordTextDirection.TopToBottomRightToLeft, false)]
        [InlineData("writing-mode:sideways-lr;writing-mode:horizontal-tb", null, false)]
        public void Test_HtmlToWord_CellWritingModeDiagnosticFollowsTheWinningDeclaration(string style, WordTextDirection? direction, bool reported) {
            HtmlToWordResult conversion = HtmlConversionDocument.Parse("<table><tr><td style=\"" + style + "\">a</td></tr></table>")
                .ConvertToWordWithEvidence(new HtmlWordExportOptions());
            using WordDocument document = conversion.Value;

            Assert.Equal(direction, Assert.Single(document.Tables).Rows[0].Cells[0].TextDirection);
            Assert.Equal(reported, conversion.Report.Diagnostics.Any(_ => _.Code.StartsWith("unsupported-css-", StringComparison.Ordinal)));
        }

        [Theory]
        [InlineData("height:20pt;height:garbage", 20D)]
        [InlineData("height:30pt !important;height:10pt", 30D)]
        public void Test_HtmlToWord_RowHeightSkipsInvalidAndHonoursPriority(string style, double points) {
            HtmlToWordResult conversion = HtmlConversionDocument.Parse("<table><tr style=\"" + style + "\"><td>a</td></tr></table>")
                .ConvertToWordWithEvidence(new HtmlWordExportOptions { UnsupportedCssHandling = WordHtmlUnsupportedCssHandling.Error });
            using WordDocument document = conversion.Value;

            Assert.Equal(OfficeLength.Points(points), Assert.Single(document.Tables).Rows[0].MinimumHeight);
        }

        private static string[] CellPaddings(WordDocument document) =>
            SingleTable(document).QuerySelectorAll("td, th")
                .Select(cell => Assert.Single(cell.GetAttribute("style")!.Split(';'), _ => _.StartsWith("padding:", StringComparison.Ordinal)))
                .ToArray();

        private static IElement SingleTable(WordDocument document) =>
            Assert.Single(new HtmlParser().ParseDocument(document.ToHtml()).QuerySelectorAll("table"));
    }
}
