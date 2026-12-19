namespace OfficeIMO.AsciiDoc.Tests;

public sealed class AsciiDocParserLimitTests {
    [Theory]
    [InlineData("|===\n|a |b\n|===\n")]
    [InlineData(",===\na,b\n,===\n")]
    public void TableCellLimitsApplyDuringScanningForNativeAndDataTables(string source) {
        Assert.Throws<OfficeLimitExceededException>(() => AsciiDocDocument.Parse(source, new AsciiDocLoadOptions { MaxTableCellCount = 1 }));
        Assert.Equal(2, AsciiDocDocument.Parse(source, new AsciiDocLoadOptions { MaxTableCellCount = 2 }).BlocksOfType<AsciiDocTableBlock>().Single().Table.Cells.Count);
    }
    [Fact]
    public void TableCellLimitsAreCumulativeAndColumnOrSpanLimitsRejectOversizedDeclarations() {
        Assert.Throws<OfficeLimitExceededException>(() => AsciiDocDocument.Parse("|===\n|a\n|===\n\n|===\n|b\n|===\n", new AsciiDocLoadOptions { MaxTableCellCount = 1 }));
        Assert.Throws<OfficeLimitExceededException>(() => AsciiDocDocument.Parse("[cols=\"2147483647*\"]\n|===\n|a\n|===\n"));
        Assert.Throws<OfficeLimitExceededException>(() => AsciiDocDocument.Parse("|===\n10001+|a\n|===\n"));
    }
    [Fact]
    public void MaximumInputLength_RejectsOversizedSourceBeforeParsing() {
        var options = new AsciiDocLoadOptions { MaxInputCharacters = 3 };

        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => AsciiDocDocument.Parse("four", options));
    }

    [Fact]
    public void MaximumBlockCount_RejectsAdditionalTopLevelBlocks() {
        var options = new AsciiDocLoadOptions { MaxBlockCount = 1 };

        Assert.Throws<OfficeLimitExceededException>(() => AsciiDocDocument.Parse("one\n\ntwo", options));
    }

    [Fact]
    public void MaximumBlockCount_AllowsTheExactConfiguredCount() {
        var options = new AsciiDocLoadOptions { MaxBlockCount = 1 };

        AsciiDocDocument result = AsciiDocDocument.Parse("one", options);

        Assert.Single(result.Blocks);
    }
}
