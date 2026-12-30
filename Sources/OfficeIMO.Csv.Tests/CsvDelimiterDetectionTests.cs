using System.Text;
using OfficeIMO.Csv;
using Xunit;

namespace OfficeIMO.Csv.Tests;

public class CsvDelimiterDetectionTests
{
    [Theory]
    [InlineData("sep=;\nName;Size\nBolt;1,5\n")]
    [InlineData("\"sep=;\"\r\nName;Size\r\nBolt;1,5\r\n")]
    [InlineData("Name;Size\nBolt;1,5\n")]
    public async Task Detection_Honours_The_Declared_Delimiter_And_Decimal_Commas(string text)
    {
        var options = new CsvLoadOptions { DetectDelimiter = true };

        CsvDocument document = CsvDocument.Parse(text, options);
        Assert.Equal(new[] { "Name", "Size" }, document.Headers);
        Assert.Equal("1,5", Assert.Single(document.AsEnumerable()).AsString("Size"));

        using var stream = new MemoryStream(Encoding.UTF8.GetBytes(text));
        CsvDocument loaded = await CsvDocument.LoadAsync(stream, options);
        Assert.Equal("1,5", Assert.Single(loaded.AsEnumerable()).AsString("Size"));
#if NET8_0_OR_GREATER
        using var readerStream = new MemoryStream(Encoding.UTF8.GetBytes(text));
        using var reader = await CsvDocument.OpenReaderAsync(readerStream, options: options);
        Assert.True(await reader.ReadAsync());
        Assert.Equal("Size", reader.GetName(1));
        Assert.Equal("1,5", reader.GetString(1));
#endif
    }

    [Theory]
    [InlineData("id,tags (a;b;c)\n1,x\n2,y\n", ',')]
    [InlineData("1,5;2,5\n3,25;4,75\n", ';')]
    [InlineData("\"1,5\", a;b\n\"2,5\", c;d\n", ',')]
    [InlineData("\"Smith, J\";1,5\n\"Kay, A\";2,5\n", ';')]
    [InlineData("name,total\nx,1;2\ny,3;4\n", ',')]
    [InlineData("a|b,c\n1|2\n3|4\n", '|')]
    public void Detection_Prefers_The_Delimiter_That_Fits_Every_Record(string text, char expected)
    {
        CsvDocument document = CsvDocument.Parse(text, new CsvLoadOptions { DetectDelimiter = true, HasHeaderRow = false });

        Assert.Equal(expected, document.Delimiter);
    }

    [Theory]
    [InlineData("sep=;\nName;Value\nA;1\n", 's', true, false)]
    [InlineData("sep=;\nName;Value\nA;1\n", 's', false, true)]
    [InlineData("sep=;\nName;Value\nA;1\n", 's', false, false)]
    [InlineData("\"sep=;\"\nName;Value\nA;1\n", '"', true, false)]
    public void Declared_Delimiter_Line_That_Is_Also_A_Comment_Does_Not_Cost_The_Header(string text, char comment, bool skipBeforeHeader, bool skipRows)
    {
        var options = new CsvLoadOptions
        {
            DetectDelimiter = true,
            CommentCharacter = comment,
            SkipCommentRowsBeforeHeader = skipBeforeHeader,
            SkipCommentRows = skipRows
        };

        var rows = new List<(string[] Header, string[] Values)>();
        CsvDocument.ReadRows(new StringReader(text), (header, values) => rows.Add((header.ToArray(), values.ToArray())), options);
        var (columns, row) = Assert.Single(rows);
        Assert.Equal(new[] { "Name", "Value" }, columns);
        Assert.Equal(new[] { "A", "1" }, row);

        CsvDocument document = CsvDocument.Parse(text, options);
        Assert.Equal(new[] { "Name", "Value" }, document.Headers);
        Assert.Single(document.AsEnumerable());
    }
}
