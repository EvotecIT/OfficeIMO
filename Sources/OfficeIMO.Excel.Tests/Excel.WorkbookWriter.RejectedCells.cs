using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public class ExcelWorkbookWriterRejectedCellTests {
    private static readonly string TooLong = new('x', 32_768);

    // A type the writers have no cell mapping for, so they write its text.
    private sealed class TextOnlyValue {
        private readonly string _text;
        public TextOnlyValue(string text) => _text = text;
        public override string ToString() => _text;
    }

    [Theory]
    [InlineData(ExcelFileFormat.Xlsx)]
    [InlineData(ExcelFileFormat.Xlsb)]
    [InlineData(ExcelFileFormat.Xls)]
    public void RejectedCellKeepsTheRowPositionAfterASkippedCell(ExcelFileFormat format) {
        using var output = new MemoryStream();
        using (var writer = ExcelDocument.CreateWriter(output, new ExcelWriterOptions { Format = format, LeaveOpen = true })) {
            writer.WriteTable("Data", new[] { 1 }, new[] { "Skipped", "Text", "Number" }, (row, _) => {
                row.WriteBlank();
                Assert.Throws<ArgumentException>(() => row.Write(TooLong));
                Assert.Throws<ArgumentException>(() => row.Write((object)new TextOnlyValue(TooLong)));
                row.Write("ok").Write(5);
            });
        }

        using var reader = ExcelDocument.OpenReader(output.ToArray());
        Assert.True(reader.Read());
        Assert.True(reader.IsDBNull(0));
        Assert.Equal("ok", reader.GetString(1));
        Assert.Equal(5d, reader.GetDouble(2));
        Assert.False(reader.Read());
    }

    [Fact]
    public void RejectedCellKeepsTheSelectedStyleForTheNextCell() {
        var options = new ExcelWriterOptions {
            Styles = new Dictionary<string, ExcelStyleDefinition> { ["Mark"] = new() { Bold = true } },
            LeaveOpen = true
        };
        using var output = new MemoryStream();
        using (var writer = ExcelDocument.CreateWriter(output, options)) {
            writer.WriteTable("Data", new[] { 1, 2 }, new[] { "Skipped", "Text" }, (row, value) => {
                row.WriteBlank().NextCellStyle("Mark");
                if (value == 1) Assert.Throws<ArgumentException>(() => row.Write(TooLong));
                row.Write("ok");
            });
        }

        output.Position = 0;
        using var package = SpreadsheetDocument.Open(output, false);
        Cell[] cells = package.WorkbookPart!.WorksheetParts.Single().Worksheet.Descendants<Cell>().ToArray();
        Cell rejectedRow = cells.Single(cell => cell.CellReference?.Value == "B2");
        Cell controlRow = cells.Single(cell => cell.CellReference?.Value == "B3");
        Assert.NotNull(controlRow.StyleIndex);
        Assert.NotEqual(0U, controlRow.StyleIndex!.Value);
        Assert.Equal(controlRow.StyleIndex.Value, rejectedRow.StyleIndex?.Value);
    }
}
