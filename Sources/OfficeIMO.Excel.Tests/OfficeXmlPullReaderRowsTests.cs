using System.Text;
using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class OfficeXmlPullReaderRowsTests {
    public static IEnumerable<object[]> Worksheets() {
        string rows = string.Concat(Enumerable.Range(1, 6000).Select(row => $"<row r=\"{row}\"><c r=\"A{row}\" t=\"str\"><v>zażółć {row} 日本 😀</v></c></row>"));
        const string open = "<?xml version=\"1.0\"?><worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><cols><col min=\"1\" max=\"2\"/></cols>";
        yield return new object[] { "many rows", open + "<sheetData>" + rows + "</sheetData><rowBreaks count=\"1\"><brk id=\"4\"/></rowBreaks></worksheet>" };
        yield return new object[] { "empty rows and gaps", open + "<sheetData>\n" + rows.Replace("<row r=\"9", "<row r=\"7\"/>\r\n<!-- x --><row r=\"9") + "<row r=\"9999\"/> </sheetData></worksheet>" };
        yield return new object[] { "long row", open + "<sheetData><row r=\"1\"><c><v>" + new string('ą', 400_000) + "</v></c></row>" + rows + "</sheetData></worksheet>" };
        yield return new object[] { "long end", open + "<sheetData>" + rows + "</sheetData><mergeCells>" + string.Concat(Enumerable.Repeat("<mergeCell ref=\"A1:B2\"/>", 20_000)) + "</mergeCells></worksheet>" };
        string prefixed = (open + "<sheetData>" + rows + "</sheetData></worksheet>").Replace("</", "</x:").Replace("<row", "<x:row").Replace("<c", "<x:c")
            .Replace("<v>", "<x:v>").Replace("<sheetData", "<x:sheetData").Replace("<worksheet xmlns", "<x:worksheet xmlns:x");
        yield return new object[] { "prefixed", prefixed };
        yield return new object[] { "rows without the prefix of the sheet data", prefixed.Replace("x:row", "row").Replace("<x:worksheet", "<x:worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"") };
        yield return new object[] { "end after the rows", open + "<sheetData /><?p </row> ?></worksheet>" + new string(' ', 300_000) };
        string text = "</row>" + new string('x', 200_000);
        yield return new object[] { "row ends in text", open + "<sheetData>" + rows + "<row r=\"6001\"><c><v><![CDATA[" + text + "]]></v></c></row><!--" + text + "--></sheetData></worksheet>" };
        yield return new object[] { "no cells", open + "<sheetData/></worksheet>" };
    }

    [Theory]
    [MemberData(nameof(Worksheets))]
    public void Rows_read_in_pieces_are_the_rows_of_the_whole_part(string name, string markup) {
        Assert.NotEmpty(name);
        foreach (Encoding encoding in new Encoding[] { new UTF8Encoding(true), Encoding.Unicode }) {
            byte[] part = encoding.GetPreamble().Concat(encoding.GetBytes(markup)).ToArray();
            OfficeXmlPullReader pieces = OfficeXmlPullReader.OpenRows(new MemoryStream(part), part.Length);
            Assert.Equal(Describe(new OfficeXmlPullReader(part, part.Length, processMarkupCompatibility: false)), Describe(pieces));
            pieces.ReleaseRows();
        }
    }

    [Theory]
    [InlineData("</v></c></row></sheetData>")]
    [InlineData("\u0001")]
    public void A_damaged_worksheet_fails_as_it_does_when_read_whole(string damage) {
        byte[] part = Encoding.UTF8.GetBytes(((string)Worksheets().First()[1]).Replace("zażółć 5500", damage));
        Assert.Throws<XmlException>(() => Describe(new OfficeXmlPullReader(part, part.Length, processMarkupCompatibility: false)));
        Assert.Throws<XmlException>(() => Describe(OfficeXmlPullReader.OpenRows(new MemoryStream(part), part.Length)));
    }

    [Theory]
    [InlineData("")]
    [InlineData("x:")]
    public void Rows_are_read_through_a_small_buffer(string prefix) {
        byte[] part = Encoding.UTF8.GetBytes((string)Worksheets().First(sheet => (string)sheet[0] == (prefix.Length == 0 ? "many rows" : "prefixed"))[1]);
        Assert.True(part.Length > 300_000);
        OfficeXmlPullReader reader = OfficeXmlPullReader.OpenRows(new MemoryStream(part), part.Length);
        Describe(reader);
        Assert.True(reader.Data.Length <= 128 * 1024);
        reader.ReleaseRows();
    }

    [Fact]
    public void A_worksheet_that_ends_before_its_part_does_is_read_to_the_end() {
        byte[] part = Encoding.UTF8.GetBytes((string)Worksheets().First(sheet => (string)sheet[0] == "end after the rows")[1] + "<");
        var source = new MemoryStream(part);
        OfficeXmlPullReader reader = OfficeXmlPullReader.OpenRows(source, part.Length);
        Assert.True(source.Position < source.Length);
        Assert.Throws<XmlException>(() => Describe(reader));
    }

    private static string Describe(OfficeXmlPullReader reader) {
        var nodes = new StringBuilder();
        bool inRows = false;
        while (true) {
            if (inRows && reader.NeedsRows) reader.NextRows();
            if (!reader.Read()) return nodes.ToString();
            if (reader.NodeKind == OfficeXmlNodeKind.Text) {
                nodes.Append(reader.GetText());
                continue;
            }
            bool start = reader.NodeKind == OfficeXmlNodeKind.StartElement;
            nodes.Append(start ? '<' : '>').Append(reader.LocalName).Append(reader.NamespaceId);
            for (int index = 0; index < reader.AttributeCount; index++) nodes.Append(' ').Append(reader.GetAttributeLocalName(index)).Append('=').Append(reader.GetAttributeValue(index));
            inRows = reader.LocalName == "sheetData" ? start : reader.LocalName == "row" ? !start : inRows && !start && reader.Depth == 3;
        }
    }
}
