namespace OfficeIMO.AsciiDoc.Tests;

public sealed class AsciiDocTableParsingTests {
    [Fact]
    public void PsvTable_ParsesColumnsHeaderSpansStylesAndEscapedSeparators() {
        const string source =
            "[cols=\"2,2\",%header]\n" +
            "|===\n" +
            "|Name |Value\n" +
            "2+|spanning\n" +
            ".2+^.^s|styled \\| literal\n" +
            "|other\n" +
            "|last\n" +
            "|===\n";

        AsciiDocDocument document = AsciiDocDocument.Parse(source);
        AsciiDocTableBlock block = Assert.Single(document.BlocksOfType<AsciiDocTableBlock>());
        AsciiDocTable table = block.Table;

        Assert.Equal(AsciiDocTableFormat.Psv, table.Format);
        Assert.Equal("|", table.Separator);
        Assert.Equal(2, table.ColumnCount);
        Assert.Equal(6, table.Cells.Count);
        Assert.True(table.Rows[0].IsHeader);
        Assert.Equal(2, table.Cells[2].ColumnSpan);
        Assert.Equal(2, table.Cells[3].RowSpan);
        Assert.Equal('s', table.Cells[3].Style);
        Assert.Contains("\\| literal", table.Cells[3].Content, StringComparison.Ordinal);
        Assert.Equal(source, document.ToAsciiDoc());
        Assert.True(document.SyntaxTree.IsLossless);
        Assert.All(table.Cells, cell => Assert.Equal(AsciiDocSyntaxKind.TableCell, cell.Syntax.Kind));
    }

    [Fact]
    public void CellsTakeTheColumnsThatMergedCellsAboveLeaveFree() {
        const string source = "[cols=3*]\n|===\n.2+|a |b |c\n2+|d\n.2+|e .2+|f .2+^.^s|g\n|h |i |j\n|===\n";

        AsciiDocTable table = Assert.Single(AsciiDocDocument.Parse(source).BlocksOfType<AsciiDocTableBlock>()).Table;

        Assert.Equal(new[] { "a 0,0", "b 0,1", "c 0,2", "d 1,1", "e 2,0", "f 2,1", "g 2,2", "h 4,0", "i 4,1", "j 4,2" },
            table.Cells.Select(static cell => cell.Content.Trim() + " " + cell.RowIndex + "," + cell.ColumnIndex));
        Assert.Equal(new[] { 3, 1, 3, 0, 3 }, table.Rows.Select(static row => row.Cells.Count));
        Assert.Throws<OfficeLimitExceededException>(() => AsciiDocDocument.Parse(source, new AsciiDocLoadOptions { MaxTableCellCount = 12 }));
        // Only the row without cells of its own counts in addition to the cells, with its columns.
        Assert.Equal(10, Assert.Single(AsciiDocDocument.Parse(source, new AsciiDocLoadOptions { MaxTableCellCount = 13 }).BlocksOfType<AsciiDocTableBlock>()).Table.Cells.Count);
    }

    [Fact]
    public void RowsBelowTheLastCellThatMergedCellsCoverAreKept() {
        const string source = "[cols=2*]\n|===\n|a |b\n.3+|c .4+|d\n|===\n";

        AsciiDocTable table = Assert.Single(AsciiDocDocument.Parse(source).BlocksOfType<AsciiDocTableBlock>()).Table;

        // The fourth row of "d" has a column that nothing covers, so it isn't complete.
        Assert.Equal(new[] { 2, 2, 0, 0 }, table.Rows.Select(static row => row.Cells.Count));
        Assert.Throws<OfficeLimitExceededException>(() => AsciiDocDocument.Parse("[cols=1000*]\n|===\n1000.10000+|x\n|===\n"));
    }

    [Fact]
    public void WordsBeforeASeparatorAreNotACellSpecifier() {
        AsciiDocTable table = Assert.Single(AsciiDocDocument.Parse("[cols=2*]\n|===\n|see a|b and C++|c 2*|e 1+2|3 |d\n|===\n").BlocksOfType<AsciiDocTableBlock>()).Table;

        Assert.Equal(new[] { "see a|b and C++|c 2*|e 1+2|3", "d" }, table.Cells.Select(static cell => cell.Content.Trim()));
    }

    [Fact]
    public void EditingPsvCellValue_PreservesSeparatorsSpecifiersAndRowBoundaries() {
        const string source = "[cols=2*]\r\n|===\r\n|A |B\r\n2+|old\r\n|===\r\n";
        AsciiDocDocument document = AsciiDocDocument.Parse(source);
        AsciiDocTableBlock block = Assert.Single(document.BlocksOfType<AsciiDocTableBlock>());

        block.Table.Cells[2].Value = "new";

        Assert.Equal("[cols=2*]\r\n|===\r\n|A |B\r\n2+|new\r\n|===\r\n", document.ToAsciiDoc());
    }

    [Fact]
    public void PsvTable_InfersHeaderFromFirstRowBoundaryRatherThanDocumentEnding() {
        const string implicitHeader =
            "[cols=2*]\n|===\n" +
            "|Name |Value\n\n" +
            "|Alice |1\n" +
            "|===\n";
        const string trailingBlankLineOnly =
            "[cols=2*]\n|===\n" +
            "|Name |Value\n" +
            "|Alice |1\n" +
            "|===\n\n";

        AsciiDocTable inferred = Assert.Single(
            AsciiDocDocument.Parse(implicitHeader).BlocksOfType<AsciiDocTableBlock>()).Table;
        AsciiDocTable ordinary = Assert.Single(
            AsciiDocDocument.Parse(trailingBlankLineOnly).BlocksOfType<AsciiDocTableBlock>()).Table;

        Assert.True(inferred.Rows[0].IsHeader);
        Assert.False(ordinary.Rows[0].IsHeader);
    }

    [Fact]
    public void CustomPsvSeparator_DoesNotSplitLiteralPipes() {
        const string source = "[cols=2*,separator=¦]\n|===\n¦A | literal ¦B\n|===\n";

        AsciiDocTable table = Assert.Single(AsciiDocDocument.Parse(source).BlocksOfType<AsciiDocTableBlock>()).Table;

        Assert.Equal("¦", table.Separator);
        Assert.Equal(2, table.Cells.Count);
        Assert.Equal("A | literal", table.Cells[0].Value);
    }

    [Fact]
    public void CsvShorthand_ParsesQuotedCommasRowsAndEditsWithQuoting() {
        const string source = ",===\n\"A,B\",C\nD,E\n,===\n";
        AsciiDocDocument document = AsciiDocDocument.Parse(source);
        AsciiDocTable table = Assert.Single(document.BlocksOfType<AsciiDocTableBlock>()).Table;

        Assert.Equal(AsciiDocTableFormat.Csv, table.Format);
        Assert.Equal(2, table.ColumnCount);
        Assert.Equal(2, table.Rows.Count);
        Assert.Equal("A,B", table.Cells[0].Value);
        Assert.Equal(source, document.ToAsciiDoc());

        table.Cells[3].Value = "E, F";
        Assert.Equal(",===\n\"A,B\",C\nD,\"E, F\"\n,===\n", document.ToAsciiDoc());
    }

    [Fact]
    public void DsvShorthand_UsesColonAndHonorsEscapes() {
        const string source = ":===\nA:B\\:C\nD:E\n:===\n";

        AsciiDocTable table = Assert.Single(AsciiDocDocument.Parse(source).BlocksOfType<AsciiDocTableBlock>()).Table;

        Assert.Equal(AsciiDocTableFormat.Dsv, table.Format);
        Assert.Equal(2, table.ColumnCount);
        Assert.Equal("B:C", table.Cells[1].Value);
        Assert.Equal(4, table.Cells.Count);
    }

    [Fact]
    public void StyledDelimitedBlocks_ExposeAdmonitionAndStemSemantics() {
        const string source = "[WARNING]\n====\nDanger\n====\n[stem]\n++++\nx^2\n++++\n";
        AsciiDocDelimitedBlock[] blocks = AsciiDocDocument.Parse(source).BlocksOfType<AsciiDocDelimitedBlock>().ToArray();

        Assert.Equal(AsciiDocAdmonitionKind.Warning, blocks[0].AdmonitionKind);
        Assert.True(blocks[1].IsStem);
    }
}
