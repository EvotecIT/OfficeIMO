using System.Text;
using OfficeIMO.Reader.Xml;
using Xunit;

namespace OfficeIMO.Reader.Tests;

/// <summary>Content that has to stay whole and in its place when a reader splits it into chunks.</summary>
public sealed class ReaderSplitContentTests {
    [Theory]
    [InlineData("<v>AB<![CDATA[12]]>CD</v>", "AB12CD")]
    [InlineData("<v>AB<!-- note -->CD</v>", "ABCD")]
    [InlineData("<v>AB<?target data?>CD</v>", "ABCD")]
    [InlineData("<v>one <![CDATA[two]]></v>", "one two")]
    [InlineData("<v>before<b>bold</b>after</v>", "before after")]
    public void AdjacentXmlTextIsJoinedAsWritten(string xml, string expected) {
        // The limit is the exact length of the longest value, so only real characters may count.
        var options = new ReaderXmlOptions { MaxScalarLength = expected.Length };
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddXmlHandler(options).Build();

        OfficeDocumentReadResult result = reader.ReadDocument(Encoding.UTF8.GetBytes(xml), "values.xml");

        Assert.Contains(result.Tables.SelectMany(static table => table.Rows), row => row.Contains(expected));
    }
}
