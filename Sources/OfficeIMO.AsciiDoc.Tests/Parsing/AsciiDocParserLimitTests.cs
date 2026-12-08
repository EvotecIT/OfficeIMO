namespace OfficeIMO.AsciiDoc.Tests;

public sealed class AsciiDocParserLimitTests {
    [Theory]
    [InlineData("|===\n|a |b\n|===\n")]
    [InlineData(",===\na,b\n,===\n")]
    public void TableCellLimitsApplyDuringScanningForNativeAndDataTables(string source) {
        Assert.Throws<InvalidDataException>(() => AsciiDocDocument.Parse(source, new AsciiDocParseOptions { MaxTableCellCount = 1 }).Document);
        Assert.Equal(2, AsciiDocDocument.Parse(source, new AsciiDocParseOptions { MaxTableCellCount = 2 }).Document.BlocksOfType<AsciiDocTableBlock>().Single().Table.Cells.Count);
    }
    [Fact]
    public void TableCellLimitsAreCumulativeAndColumnOrSpanLimitsRejectOversizedDeclarations() {
        Assert.Throws<InvalidDataException>(() => AsciiDocDocument.Parse("|===\n|a\n|===\n\n|===\n|b\n|===\n", new AsciiDocParseOptions { MaxTableCellCount = 1 }).Document);
        Assert.Throws<InvalidDataException>(() => AsciiDocDocument.Parse("[cols=\"2147483647*\"]\n|===\n|a\n|===\n").Document);
        Assert.Throws<InvalidDataException>(() => AsciiDocDocument.Parse("|===\n10001+|a\n|===\n").Document);
    }
    [Fact]
    public void MaximumInputLength_RejectsOversizedSourceBeforeParsing() {
        var options = new AsciiDocParseOptions { MaxInputLength = 3 };

        Assert.Throws<ArgumentException>(() => AsciiDocDocument.Parse("four", options));
    }

    [Fact]
    public void MaximumBlockCount_RejectsAdditionalTopLevelBlocks() {
        var options = new AsciiDocParseOptions { MaxBlockCount = 1 };

        Assert.Throws<InvalidDataException>(() => AsciiDocDocument.Parse("one\n\ntwo", options));
    }

    [Fact]
    public void MaximumBlockCount_AllowsTheExactConfiguredCount() {
        var options = new AsciiDocParseOptions { MaxBlockCount = 1 };

        AsciiDocParseResult result = AsciiDocDocument.Parse("one", options);

        Assert.Single(result.Document.Blocks);
    }
}
