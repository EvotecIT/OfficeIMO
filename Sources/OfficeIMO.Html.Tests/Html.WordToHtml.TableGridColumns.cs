using System.IO.Compression;
using AngleSharp.Dom;
using AngleSharp.Html.Parser;
using OfficeIMO.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class HtmlWordToHtml {
        // gridBefore leaves the row's first grid column without a cell. HTML places a row's cells
        // from the first column, so the row needs a blank cell there to keep X and Y under B and C.
        [Fact]
        public void Test_WordToHtml_TableRowGridBeforeKeepsCellsInTheirColumns() {
            using WordDocument document = LoadTableDocument(
                Grid(2000, 2000, 2000) +
                Row(Cell("A") + Cell("B") + Cell("C")) +
                Row(Cell("X") + Cell("Y"), "<w:gridBefore w:val=\"1\"/><w:wBefore w:w=\"2000\" w:type=\"dxa\"/>"));

            IElement[] rows = ExportTableRows(document.ToHtml());

            IElement[] cells = rows[1].Children.ToArray();
            Assert.Equal(3, cells.Length);
            Assert.Equal("td", cells[0].LocalName);
            Assert.Equal(string.Empty, cells[0].InnerHtml);
            Assert.Null(cells[0].GetAttribute("colspan"));
            Assert.Equal("width:133.33px;border:none;padding:0", cells[0].GetAttribute("style"));
            Assert.Equal("X", cells[1].TextContent);
            Assert.Equal("Y", cells[2].TextContent);
        }

        [Fact]
        public void Test_WordToHtml_TableRowGridAfterKeepsTheRowAsWideAsTheGrid() {
            using WordDocument document = LoadTableDocument(
                Grid(2000, 2000, 2000, 2000) +
                Row(Cell("A") + Cell("B") + Cell("C") + Cell("D")) +
                Row(Cell("X") + Cell("Y"), "<w:gridAfter w:val=\"2\"/><w:wAfter w:w=\"4000\" w:type=\"dxa\"/>"));

            IElement[] rows = ExportTableRows(document.ToHtml());

            IElement[] cells = rows[1].Children.ToArray();
            Assert.Equal(3, cells.Length);
            Assert.Equal("X", cells[0].TextContent);
            Assert.Equal("Y", cells[1].TextContent);
            Assert.Equal(string.Empty, cells[2].InnerHtml);
            Assert.Equal("2", cells[2].GetAttribute("colspan"));
            Assert.Equal("width:266.67px;border:none;padding:0", cells[2].GetAttribute("style"));
        }

        [Fact]
        public void Test_WordToHtml_TableRowGridBeforeWithoutAWidthLeavesTheBlankCellUnsized() {
            using WordDocument document = LoadTableDocument(
                Grid(2000, 2000) +
                Row(Cell("A") + Cell("B")) +
                Row(Cell("Y"), "<w:gridBefore w:val=\"1\"/>"));

            IElement[] rows = ExportTableRows(document.ToHtml());

            IElement blank = rows[1].Children.First();
            Assert.Equal(string.Empty, blank.InnerHtml);
            Assert.Equal("border:none;padding:0", blank.GetAttribute("style"));
        }

        // The shared document shell pads every cell 9px by 11px. The blank cell's own padding wins,
        // so a 1px skipped column is not held 22px wide.
        [Fact]
        public void Test_WordToHtml_TableRowGridAfterBlankCellHasNoPaddingInTheSharedShell() {
            using WordDocument document = LoadTableDocument(
                Grid(1500, 3000, 15) +
                Row(Cell("A") + Cell("B"), "<w:gridAfter w:val=\"1\"/><w:wAfter w:w=\"15\" w:type=\"dxa\"/>") +
                Row(Cell("C") + Cell("D", span: 2)));

            string html = document.ToHtml(new WordHtmlExportOptions { Style = OfficeVisualThemeKind.Report });

            Assert.Contains("padding: 9px 11px", html, StringComparison.Ordinal);
            IElement blank = ExportTableRows(html)[0].Children.Last();
            Assert.Equal(string.Empty, blank.InnerHtml);
            Assert.Equal("width:1px;border:none;padding:0", blank.GetAttribute("style"));
        }

        // The middle column is only ever inside a wider cell, so a browser can't tell its width from
        // the cells and splits A and D between the columns as it likes, putting B's and D's left
        // edges in different places. The grid gives each column its width.
        [Fact]
        public void Test_WordToHtml_TableColumnOnlyInsideWiderCellsTakesItsWidthFromTheGrid() {
            using WordDocument document = LoadTableDocument(
                Grid(2000, 1000, 2000) +
                Row(Cell("A", span: 2) + Cell("B")) +
                Row(Cell("C") + Cell("D", span: 2)));

            string html = document.ToHtml();

            Assert.Equal(new[] { "width:133.33px", "width:66.67px", "width:133.33px" }, ExportColumnStyles(html));
        }

        // The shape of a form whose rows end a hair short of the grid: most rows leave the last, very
        // narrow column to gridAfter, and one row's last cell covers it. Only the first column has a
        // cell of its own.
        [Fact]
        public void Test_WordToHtml_TableColumnOnlyAfterRowsOrInsideWiderCellsTakesItsWidthFromTheGrid() {
            const string after = "<w:gridAfter w:val=\"1\"/><w:wAfter w:w=\"15\" w:type=\"dxa\"/>";
            using WordDocument document = LoadTableDocument(
                Grid(1500, 15, 3000, 15) +
                Row(Cell("A") + Cell("B", span: 2), after) +
                Row(Cell("C", span: 2) + Cell("D", span: 2)));

            string html = document.ToHtml();

            Assert.Equal(new[] { "width:100px", "width:1px", "width:200px", "width:1px" }, ExportColumnStyles(html));
            IElement[] rows = ExportTableRows(html);
            Assert.Equal(3, rows[0].Children.Length);
            Assert.Equal(2, rows[1].Children.Length);
        }

        [Fact]
        public void Test_WordToHtml_TableWhoseColumnsAllHaveCellsOfTheirOwnHasNoColumnGroupWhenGroupsAreOff() {
            using WordDocument document = LoadTableDocument(
                Grid(2000, 1000, 2000) +
                Row(Cell("A", span: 2) + Cell("B")) +
                Row(Cell("C") + Cell("D") + Cell("E")));

            Assert.Empty(ExportColumnStyles(document.ToHtml(new WordHtmlExportOptions { IncludeTableColumnGroups = false })));
        }

        // A first row of one cell across the table says nothing about the columns' widths.
        [Fact]
        public void Test_WordToHtml_TableColumnGroupsUseTheGridWhenTheFirstRowSpansColumns() {
            using WordDocument document = LoadTableDocument(
                Grid(2000, 1000, 2000) +
                Row(Cell("Title", span: 3, width: 5000)) +
                Row(Cell("C") + Cell("D", width: 1000) + Cell("E")));

            string html = document.ToHtml(new WordHtmlExportOptions { IncludeTableColumnGroups = true });

            Assert.Equal(new[] { "width:133.33px", "width:66.67px", "width:133.33px" }, ExportColumnStyles(html));
        }

        [Fact]
        public void Test_WordToHtml_TableColumnGroupsUseTheGridWhenTheFirstRowSkipsColumns() {
            using WordDocument document = LoadTableDocument(
                Grid(2000, 1000, 2000) +
                Row(Cell("A", width: 2000) + Cell("B", width: 1000), "<w:gridAfter w:val=\"1\"/>") +
                Row(Cell("C") + Cell("D", width: 1000) + Cell("E")));

            string html = document.ToHtml(new WordHtmlExportOptions { IncludeTableColumnGroups = true });

            Assert.Equal(new[] { "width:133.33px", "width:66.67px", "width:133.33px" }, ExportColumnStyles(html));
        }

        // A first row that stops short of the grid with no gridAfter has widths for only some columns.
        // The third column has no cell of its own, so the default export writes a column group too.
        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void Test_WordToHtml_TableColumnGroupsUseTheGridWhenTheFirstRowStopsShort(bool includeTableColumnGroups) {
            using WordDocument document = LoadTableDocument(
                Grid(2000, 1000, 2000) +
                Row(Cell("A", width: 2000) + Cell("B", width: 1000)) +
                Row(Cell("C", width: 2000) + Cell("D", span: 2, width: 3000)));

            string html = document.ToHtml(new WordHtmlExportOptions { IncludeTableColumnGroups = includeTableColumnGroups });

            Assert.Equal(new[] { "width:133.33px", "width:66.67px", "width:133.33px" }, ExportColumnStyles(html));
        }

        // A grid the reader can't give every column a width keeps the table as it was.
        [Theory]
        [InlineData("<w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"0\"/><w:gridCol w:w=\"2000\"/>")]
        [InlineData("<w:gridCol w:w=\"2000\"/><w:gridCol/><w:gridCol w:w=\"2000\"/>")]
        [InlineData("<w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/>")]
        public void Test_WordToHtml_TableColumnOnlyInsideWiderCellsKeepsTheTableWithoutAUsableGrid(string gridColumns) {
            using WordDocument document = LoadTableDocument(
                "<w:tblGrid>" + gridColumns + "</w:tblGrid>" +
                Row(Cell("A", span: 2) + Cell("B")) +
                Row(Cell("C") + Cell("D", span: 2)));

            string html = document.ToHtml(new WordHtmlExportOptions { IncludeTableColumnGroups = false });

            Assert.Empty(ExportColumnStyles(html));
            Assert.Contains("D", html, StringComparison.Ordinal);
        }

        private static string Grid(params int[] widths) =>
            "<w:tblGrid>" + string.Concat(widths.Select(width => "<w:gridCol w:w=\"" + width + "\"/>")) + "</w:tblGrid>";

        private static string Row(string cells, string properties = "") =>
            "<w:tr>" + (properties.Length == 0 ? string.Empty : "<w:trPr>" + properties + "</w:trPr>") + cells + "</w:tr>";

        private static string Cell(string text, int span = 1, int? width = null) =>
            "<w:tc><w:tcPr>" +
            (width is int twips ? "<w:tcW w:w=\"" + twips + "\" w:type=\"dxa\"/>" : string.Empty) +
            (span > 1 ? "<w:gridSpan w:val=\"" + span + "\"/>" : string.Empty) +
            "</w:tcPr><w:p><w:r><w:t>" + text + "</w:t></w:r></w:p></w:tc>";

        private static WordDocument LoadTableDocument(string tableContent) {
            var package = new MemoryStream();
            using (WordDocument template = WordDocument.Create()) {
                template.AddParagraph("placeholder");
                template.Save(package);
            }

            using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
                archive.GetEntry("word/document.xml")!.Delete();
                using var writer = new StreamWriter(archive.CreateEntry("word/document.xml").Open());
                writer.Write(
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body>" +
                    "<w:tbl><w:tblPr/>" + tableContent + "</w:tbl><w:p/>" +
                    "<w:sectPr><w:pgSz w:w=\"12240\" w:h=\"15840\"/>" +
                    "<w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/>" +
                    "</w:sectPr></w:body></w:document>");
            }

            package.Position = 0;
            return WordDocument.Load(package);
        }

        private static IElement[] ExportTableRows(string html) {
            var table = Assert.Single(new HtmlParser().ParseDocument(html).QuerySelectorAll("table"));
            return table.QuerySelectorAll("tr").ToArray();
        }

        private static string?[] ExportColumnStyles(string html) {
            var table = Assert.Single(new HtmlParser().ParseDocument(html).QuerySelectorAll("table"));
            return table.QuerySelectorAll("colgroup > col").Select(column => column.GetAttribute("style")).ToArray();
        }
    }
}
