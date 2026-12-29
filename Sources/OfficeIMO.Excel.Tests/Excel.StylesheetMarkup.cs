using System.Text;
using System.Xml;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Excel.Tests;

public sealed class StylesheetMarkupTests {
    private const string Main = "xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"";
    private const string Formats =
        "<numFmts count=\"1\"><numFmt numFmtId=\"164\" formatCode=\"&quot;on&quot; yyyy\"/></numFmts>" +
        "<cellXfs count=\"3\"><xf numFmtId=\"0\"/><xf numFmtId=\"164\"><alignment horizontal=\"center\"/></xf><xf numFmtId='14'/></cellXfs>";

    [Theory]
    [InlineData("<styleSheet " + Main + ">" + Formats + "</styleSheet>", true)]
    [InlineData("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<styleSheet " + Main + ">\n " + Formats + "</styleSheet>\n", true)]
    [InlineData("<styleSheet " + Main + "><!-- c -->" + Formats + "</styleSheet>", false)]
    [InlineData("<styleSheet " + Main + " xml:space=\"preserve\">" + Formats + "</styleSheet>", false)]
    public void DateFormatsAreFoundWithAndWithoutTheXmlReader(string xml, bool usual) {
        byte[] bytes = Encoding.UTF8.GetBytes(xml);
        Assert.Equal(usual, StylesheetMarkup.IsUsual(bytes));

        StylesCache styles = StylesCache.Build(new MemoryStream(bytes));
        Assert.Equal(3, styles.CellFormatCount);
        Assert.Equal(new[] { false, true, true }, new[] { styles.IsDateLike(0), styles.IsDateLike(1), styles.IsDateLike(2) });
    }

    [Theory]
    [InlineData("<styleSheet " + Main + " xmlns:xml=\"urn:other\"/>")]
    [InlineData("<styleSheet " + Main + " xmlns:q=\"http://www.w3.org/XML/1998/namespace\"/>")]
    [InlineData("<styleSheet " + Main + " xml:space=\"other\"/>")]
    [InlineData("<styleSheet " + Main + "><1a/></styleSheet>")]
    [InlineData("<styleSheet " + Main + "><a b=\"1\"c=\"2\"/></styleSheet>")]
    [InlineData("<styleSheet " + Main + "><a b=\"&unknown;\"/></styleSheet>")]
    [InlineData("<styleSheet " + Main + "><a b=\"1\" b=\"2\"/></styleSheet>")]
    [InlineData("<styleSheet " + Main + "><a></b></styleSheet>")]
    [InlineData("<styleSheet " + Main + "/>text")]
    [InlineData("<?xml version=\"1.1\" encoding=\"UTF-8\"?><styleSheet " + Main + "/>")]
    public void MalformedStylesheetsAreReported(string xml) {
        Assert.Throws<XmlException>(() => StylesCache.Build(new MemoryStream(Encoding.UTF8.GetBytes(xml))));
    }
}
