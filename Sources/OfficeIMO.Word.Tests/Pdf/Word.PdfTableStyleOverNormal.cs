using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    private const string Eight = "<w:rPr><w:sz w:val=\"16\"/></w:rPr>", Bold = "<w:rPr><w:b/></w:rPr>";

    // The document default is 11 points. Word 2010 and older layouts let a table style replace a Normal size of 12 points,
    // also with that default when the style formats text but names no size. A result of 10 points replaces nothing.
    [Theory]
    [InlineData(24, Eight, 14, null, 8D)]
    [InlineData(24, Bold, 14, null, 11D)]
    [InlineData(24, "<w:tblStylePr w:type=\"lastRow\"><w:rPr><w:b/></w:rPr></w:tblStylePr>", 14, null, 11D)]
    [InlineData(24, "<w:tblPr><w:tblInd w:w=\"0\" w:type=\"dxa\"/></w:tblPr>", 14, null, 12D)]
    [InlineData(24, "<w:rPr><w:sz w:val=\"20\"/></w:rPr>", 14, null, 12D)]
    [InlineData(28, Eight, 14, null, 14D)]
    [InlineData(24, Eight, 15, null, 12D)]
    [InlineData(24, Eight, 15, "0", 8D)]
    [InlineData(24, Eight, 14, "1", 12D)]
    public void SaveAsPdf_TableStyleReplacesTheTwelvePointsOfTheNormalStyle(int normal, string tableStyle, int layout, string? setting, double expected) {
        using PdfPigDocument pdf = RenderOverNormal("<w:rPr><w:sz w:val=\"" + normal + "\"/></w:rPr>", tableStyle, layout, setting);
        Assert.Equal(expected, pdf.GetPage(1).Letters.First(letter => letter.Value == "x").PointSize, 2);
    }

    // The size of the paragraph's own style stays, whatever it is.
    [Fact]
    public void SaveAsPdf_TableStyleKeepsTheTwelvePointsOfAnotherParagraphStyle() {
        using PdfPigDocument pdf = RenderOverNormal("", Eight, 14, null, "<w:pStyle w:val=\"Own\"/>");
        Assert.Equal(12D, pdf.GetPage(1).Letters.First(letter => letter.Value == "x").PointSize, 2);
    }

    // The same setting decides whether a table style replaces the left alignment of the Normal style.
    [Theory]
    [InlineData("left", 14, null, true)]
    [InlineData("left", 15, null, false)]
    [InlineData("left", 15, "0", true)]
    [InlineData("both", 14, null, false)]
    public void SaveAsPdf_TableStyleReplacesTheLeftAlignmentOfTheNormalStyle(string normal, int layout, string? setting, bool right) {
        using PdfPigDocument pdf = RenderOverNormal("<w:pPr><w:jc w:val=\"" + normal + "\"/></w:pPr>", "<w:pPr><w:jc w:val=\"right\"/></w:pPr>", layout, setting);
        Assert.Equal(right, pdf.GetPage(1).Letters.First(letter => letter.Value == "x").StartBaseLine.X > 150D);
    }

    private static PdfPigDocument RenderOverNormal(string normal, string tableStyle, int layout, string? setting, string paragraph = "") {
        static string Setting(string name, string value) =>
            "<w:compatSetting w:name=\"" + name + "\" w:uri=\"http://schemas.microsoft.com/office/word\" w:val=\"" + value + "\"/>";
        return RenderTextFlow("<w:tbl><w:tblPr><w:tblStyle w:val=\"Sized\"/><w:tblW w:w=\"3000\" w:type=\"dxa\"/><w:tblLayout w:type=\"fixed\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"3000\"/></w:tblGrid>" +
            "<w:tr><w:tc><w:tcPr><w:tcW w:w=\"3000\" w:type=\"dxa\"/></w:tcPr><w:p><w:pPr>" + paragraph + "</w:pPr><w:r><w:t>x</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>",
            "<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val=\"22\"/></w:rPr></w:rPrDefault></w:docDefaults>" +
            "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/>" + normal + "</w:style>" +
            "<w:style w:type=\"paragraph\" w:styleId=\"Own\"><w:name w:val=\"Own\"/><w:basedOn w:val=\"Normal\"/><w:rPr><w:sz w:val=\"24\"/></w:rPr></w:style>" +
            "<w:style w:type=\"table\" w:styleId=\"Sized\"><w:name w:val=\"Sized\"/>" + tableStyle + "</w:style>",
            settings: "<w:compat>" + Setting("compatibilityMode", layout.ToString(System.Globalization.CultureInfo.InvariantCulture)) +
                (setting == null ? "" : Setting("overrideTableStyleFontSizeAndJustification", setting)) + "</w:compat>");
    }
}
