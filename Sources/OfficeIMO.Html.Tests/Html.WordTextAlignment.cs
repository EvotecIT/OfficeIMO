using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Html {
        [Theory]
        [InlineData("<p align='justify'>Aligned</p>", OfficeAlignment.Justify)]
        [InlineData("<h2 align='center'>Aligned</h2>", OfficeAlignment.Center)]
        [InlineData("<p align='right' style='text-align:left'>Aligned</p>", OfficeAlignment.Left)]
        // A CSS reset still outranks the presentational attribute.
        [InlineData("<p align='right' style='text-align:initial'>Aligned</p>", null)]
        // A div applies its alignment to its own text as well as to its children.
        [InlineData("<div align='center'>Aligned</div>", OfficeAlignment.Center)]
        [InlineData("<div style='text-align:right'>Aligned</div>", OfficeAlignment.Right)]
        [InlineData("<div align='center'><p>Aligned</p></div>", OfficeAlignment.Center)]
        // A paragraph's own declaration, a reset included, outranks container and cell alignment,
        // and its align attribute outranks an alignment the container passed down.
        [InlineData("<div style='text-align:right'><p style='text-align:initial'>Aligned</p></div>", null)]
        [InlineData("<table><tr><td style='text-align:center'><p style='text-align:initial'>Aligned</p></td></tr></table>", null)]
        [InlineData("<div style='text-align:center'><p align='left'>Aligned</p></div>", OfficeAlignment.Left)]
        [InlineData("<p style='text-align:-webkit-center'>Aligned</p>", OfficeAlignment.Center)]
        [InlineData("<p style='text-align:justify-all'>Aligned</p>", OfficeAlignment.Justify)]
        [InlineData("<table><tr><td style='text-align:justify'><p>Aligned</p></td></tr></table>", OfficeAlignment.Justify)]
        [InlineData("<table><tr><td style='text-align:justify'><p style='text-align:left'>Aligned</p></td></tr></table>", OfficeAlignment.Left)]
        // inherit and unset take the cell's or container's alignment; initial resets it for the element's own text.
        [InlineData("<table><tr><td style='text-align:center'><p style='text-align:inherit'>Aligned</p></td></tr></table>", OfficeAlignment.Center)]
        [InlineData("<table><tr><td style='text-align:right'><p style='text-align:unset'>Aligned</p></td></tr></table>", OfficeAlignment.Right)]
        [InlineData("<div style='text-align:right'><div style='text-align:initial'>Aligned</div></div>", null)]
        // An inner container's align attribute outranks alignment inherited from an outer one.
        [InlineData("<div style='text-align:right'><div align='left'>Aligned</div></div>", OfficeAlignment.Left)]
        // text-align is inherited by descendants that become their own paragraphs.
        [InlineData("<body style='text-align:center'><p>Aligned</p></body>", OfficeAlignment.Center)]
        [InlineData("<div style='text-align:justify'><ul><li>Aligned</li></ul></div>", OfficeAlignment.Justify)]
        [InlineData("<div align='right'><ol><li>Aligned</li></ol></div>", OfficeAlignment.Right)]
        [InlineData("<div style='text-align:center'><ul><li style='text-align:left'>Aligned</li></ul></div>", OfficeAlignment.Left)]
        // unset inherits like inherit, on the item and on the containers in between.
        [InlineData("<body style='text-align:center'><ul style='text-align:unset'><li>Aligned</li></ul></body>", OfficeAlignment.Center)]
        [InlineData("<body style='text-align:center'><ul><li style='text-align:unset'>Aligned</li></ul></body>", OfficeAlignment.Center)]
        // An inner div's align attribute outranks the alignment an outer container passed down to it.
        [InlineData("<div style='text-align:right'><div align='left'><ul><li>Aligned</li></ul></div></div>", OfficeAlignment.Left)]
        public void HtmlToWord_MapsParagraphAlignmentSources(string html, OfficeAlignment? expected) {
            using WordDocument document = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());
            WordParagraph paragraph = Assert.Single(document.Paragraphs
                .Concat(document.Tables.SelectMany(table => table.Rows).SelectMany(row => row.Cells).SelectMany(cell => cell.Paragraphs)),
                item => item.Text == "Aligned");

            Assert.Equal(expected, paragraph.Alignment);
        }
    }
}
