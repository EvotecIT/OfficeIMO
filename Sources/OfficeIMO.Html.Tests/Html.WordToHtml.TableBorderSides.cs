using AngleSharp.Html.Parser;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using OfficeIMO.Word.OpenXml;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class HtmlWordToHtml {
        // When a borders element has start or end, it wins over the transitional left or right, at every level.
        [Theory]
        [InlineData("cell")]
        [InlineData("tableStyleRegion")]
        [InlineData("table")]
        public void Test_WordToHtml_StartCellBorderWinsOverLeft(string level) {
            using WordDocument document = WordDocument.Create();
            WordTable table = document.AddTable(1, 1);
            AddCellBorders(document, table, level, ("left", "0000FF"), ("start", "FF0000"), ("right", "0000FF"), ("end", "00FF00"));

            Assert.Equal(("#ff0000", "#00ff00"), SideBorderColors(document));
        }

        // ECMA-376 defines the transitional left and right as the leading and trailing edges, so in a
        // right-to-left table the left border is the cell's right side.
        [Theory]
        [InlineData("cell")]
        [InlineData("tableStyleRegion")]
        [InlineData("table")]
        public void Test_WordToHtml_RightToLeftTableLeftCellBorderIsTheLeadingEdge(string level) {
            using WordDocument document = WordDocument.Create();
            WordTable table = document.AddTable(1, 1);
            var properties = table.PropertiesNode();
            properties.Append(properties.CreateElement(WordXml.W, "bidiVisual"));
            AddCellBorders(document, table, level, ("left", "FF0000"), ("right", "00FF00"));

            Assert.Equal(("#00ff00", "#ff0000"), SideBorderColors(document));
        }

        private static void AddCellBorders(WordDocument document, WordTable table, string level, params (string Side, string Color)[] sides) {
            var properties = table.PropertiesNode();
            // Only the sides under test carry a border, so no style or default border competes with them.
            properties.WChild("tblStyle").Remove();
            properties.WChild("tblBorders").Remove();
            if (level == "tableStyleRegion") {
                var styles = WordRunFormatting.GetStylesRoot(document);
                var style = styles.Append(styles.CreateElement(WordXml.W, "style"));
                style.SetAttribute(WordXml.W, "type", "table");
                style.SetAttribute(WordXml.W, "styleId", "BorderedRegion");
                style.Append(style.CreateElement(WordXml.W, "name")).SetAttribute(WordXml.W, "val", "Bordered Region");
                var region = style.Append(style.CreateElement(WordXml.W, "tblStylePr"));
                region.SetAttribute(WordXml.W, "type", "firstRow");
                region.Append(region.CreateElement(WordXml.W, "tcPr")).Append(region.CreateElement(WordXml.W, "tcBorders"));
                properties.InsertBefore(properties.CreateElement(WordXml.W, "tblStyle"), properties.FirstChild).SetAttribute(WordXml.W, "val", "BorderedRegion");
                table.ConditionalFormattingFirstRow = true;
            }
            var cell = table.Rows[0].Cells[0].Node();
            var borders = level switch {
                "cell" => cell.GetOrPrependChild(WordXml.W, "tcPr").Append(cell.CreateElement(WordXml.W, "tcBorders")),
                "tableStyleRegion" => WordRunFormatting.GetStylesRoot(document).WElements("style")
                    .Single(style => style.WAttr("styleId") == "BorderedRegion")
                    .WChild("tblStylePr").WChild("tcPr").WChild("tcBorders"),
                _ => properties.Append(properties.CreateElement(WordXml.W, "tblBorders"))
            };
            foreach (var (side, color) in sides) {
                var border = borders.Append(borders.CreateElement(WordXml.W, side));
                border.SetAttribute(WordXml.W, "val", "single");
                border.SetAttribute(WordXml.W, "sz", "8");
                border.SetAttribute(WordXml.W, "color", color);
            }
        }

        private static (string? Left, string? Right) SideBorderColors(WordDocument document) {
            string[] declarations = Assert.Single(new HtmlParser().ParseDocument(document.ToHtml()).QuerySelectorAll("td"))
                .GetAttribute("style")!.Split(';');
            return (Color("border-left:"), Color("border-right:"));

            string? Color(string property) =>
                declarations.FirstOrDefault(_ => _.StartsWith(property, StringComparison.Ordinal))?.Split(' ').Last();
        }
    }
}
