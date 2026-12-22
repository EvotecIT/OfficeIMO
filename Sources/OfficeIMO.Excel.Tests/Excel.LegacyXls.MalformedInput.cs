using System.IO.Compression;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Minimized damaged .xls files: each must load or be rejected as invalid data, never fail or hang.</summary>
public class ExcelLegacyXlsMalformedInputTests {
    private static MemoryStream Fixture(string name) {
        using FileStream file = File.OpenRead(Path.Combine(AppContext.BaseDirectory, "Documents", "Fuzzing", name));
        using var gzip = new GZipStream(file, CompressionMode.Decompress);
        var buffer = new MemoryStream();
        gzip.CopyTo(buffer);
        buffer.Position = 0;
        return buffer;
    }

    [Fact]
    public void LegacyXls_ControlCharactersAndAnUnnamedSheetStillLoad() {
        // The font names and properties hold characters XML cannot carry, and the empty sheet name is projected under
        // a new name that no longer matches the native sheet.
        using ExcelDocument document = ExcelDocument.Load(Fixture("xls-control-characters-renamed-sheet.xls.gz"));

        ExcelSheet sheet = Assert.Single(document.Sheets);
        Assert.False(string.IsNullOrEmpty(sheet.Name));
    }

    [Theory]
    [InlineData("xls-header-control-characters.xls.gz")]
    [InlineData("xls-image-anchor-past-last-column.xls.gz")]
    [InlineData("xls-active-sheet-without-name.xls.gz")]
    [InlineData("xls-active-sheet-name-not-projected.xls.gz")]
    [InlineData("xls-margin-not-a-number.xls.gz")]
    [InlineData("xls-extension-color-index-overflow.xls.gz")]
    public void LegacyXls_DamagedRecordsAreSkippedAndTheWorkbookLoads(string fixture) {
        using ExcelDocument document = ExcelDocument.Load(Fixture(fixture));

        Assert.NotEmpty(document.Sheets);
    }

    [Fact]
    public void LegacyXls_ColumnRangesStayRangesInsteadOfOneDefinitionPerColumn() {
        // Column records here cover thousands of columns; expanding them one column at a time made the load quadratic.
        using ExcelDocument document = ExcelDocument.Load(Fixture("xls-wide-column-ranges.xls.gz"));
        IReadOnlyList<ExcelColumnInfo> columns = document.Sheets.SelectMany(sheet => sheet.GetColumnDefinitions()).ToList();

        Assert.All(columns, column => {
            Assert.InRange(column.StartIndex, 1, column.EndIndex);
            Assert.InRange(column.EndIndex, 1, 256);
        });
        Assert.Contains(columns, column => column.EndIndex - column.StartIndex >= 100);
    }
}
