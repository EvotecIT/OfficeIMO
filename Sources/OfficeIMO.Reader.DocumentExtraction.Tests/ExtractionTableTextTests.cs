using System.Text;
using Microsoft.Extensions.Documents;
using OfficeIMO.Reader.All;
using OfficeIMO.Reader.Csv;
using Xunit;
using static OfficeIMO.Reader.DocumentExtraction.Tests.ExtractionMappingTests;

namespace OfficeIMO.Reader.DocumentExtraction.Tests;

/// <summary>Text formats whose reader puts a table and its text, or several blocks, in one chunk.</summary>
public sealed class ExtractionTableTextTests {
    private const string Table = "| Name | Value |\n| --- | --- |\n| Alpha | 1 |";

    [Theory]
    [InlineData(Table + "\n\nAfter table", "[table] Name,Value/Alpha,1", "After table")]
    [InlineData("Before table\n\n" + Table, "Before table", "[table] Name,Value/Alpha,1")]
    [InlineData("## Totals\n\nBefore\n\n" + Table + "\n\n- One\n\n```\nx = 1\n```", "[heading 2] Totals", "Before", "[table] Name,Value/Alpha,1", "[unorderedlist] - One", "[code] ```\nx = 1\n```")]
    [InlineData(Table + "\n\n" + Table, "[table] Name,Value/Alpha,1", "[table] Name,Value/Alpha,1")]
    public void MarkdownBlocksAroundATableKeepTheirOrderAndKind(string markdown, params string[] expected) =>
        Assert.Equal(expected, Describe(Read(markdown, "notes.md").ToExtractionDocument("notes.md")));

    [Fact]
    public void MarkdownTextAfterATableSurvivesAStoredResult() {
        string json = Read(Table + "\n\nAfter table", "notes.md").ToJson();

        string[] content = Describe(OfficeDocumentReadResult.Parse(json).ToExtractionDocument("notes.md"));

        Assert.Contains("[table] Name,Value/Alpha,1", content);
        Assert.Contains(content, static item => item.Contains("After table"));
    }

    [Theory]
    [InlineData(true, "Column 1,Column 2\nAnn,42", "[table] Column 1,Column 2/Ann,42")]
    [InlineData(true, "Name,\nAnn,42", "[table] Name,/Ann,42")]
    [InlineData(false, "Name,Age\nAnn,42", "[table] Name|Age/Ann|42")]
    public void CsvIsOneGridWhoseHeadersComeFromTheFile(bool hasHeaderRow, string csv, string expected) {
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddCsvHandler(new ReaderCsvOptions { HasHeaderRow = hasHeaderRow }).Build();
        OfficeDocumentReadResult result = reader.ReadDocument(Encoding.UTF8.GetBytes(csv), "people.csv");

        Assert.Equal(new[] { expected }, Describe(result.ToExtractionDocument("people.csv")));
        Assert.Equal(new[] { expected }, Describe(OfficeDocumentReadResult.Parse(result.ToJson()).ToExtractionDocument("people.csv")));
    }

    [Theory]
    [InlineData("settings.json", "{\"city\":\"Oslo\"}")]
    [InlineData("settings.xml", "<settings><city>Oslo</city></settings>")]
    [InlineData("settings.yaml", "city: Oslo")]
    [InlineData("settings.toml", "city = \"Oslo\"")]
    public void ValuesOfAStructuredFileAreNotRepeatedAsText(string name, string source) =>
        Assert.StartsWith("[table] Path,Type,Value/", Assert.Single(Describe(Read(source, name).ToExtractionDocument(name))));

    private static OfficeDocumentReadResult Read(string source, string name) =>
        new OfficeDocumentReaderBuilder().AddAllOfficeIMOHandlers().Build().ReadDocument(Encoding.UTF8.GetBytes(source), name);

    /// <summary>One line per element: header cells are joined by a comma and other cells of a table without headers by a bar.</summary>
    private static string[] Describe(ExtractionDocument document) => document.EnumerateContent().Where(static item => item is not ExtractionDocumentSection).Select(static item => {
        if (item is not ExtractionDocumentTableElement table) {
            var text = (ExtractionDocumentTextElement)item;
            return (text.Role == null ? "" : text.Role == "heading" ? "[heading " + text.HeadingLevel + "] " : "[" + text.Role + "] ") + Text(text);
        }
        string separator = table.Cells[0, 0]!.Role == "columnHeader" ? "," : "|";
        return "[table] " + string.Join("/", Enumerable.Range(0, table.Cells.RowCount).Select(row => string.Join(separator,
            Enumerable.Range(0, table.Cells.ColumnCount).Select(column => table.Cells[row, column]?.Content is { } cell ? Text(cell) : ""))));
    }).ToArray();
}
