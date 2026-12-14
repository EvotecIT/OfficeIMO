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

        private static IElement SingleTable(WordDocument document) =>
            Assert.Single(new HtmlParser().ParseDocument(document.ToHtml()).QuerySelectorAll("table"));
    }
}
