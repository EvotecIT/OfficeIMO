using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class WordTableRowSnapshotTests {
    [Fact]
    public void RowsKeepTheirListWhileCellsAndTheRestOfTheDocumentChange() {
        using WordDocument document = WordDocument.Create();
        WordTable table = CreateTable(document, 3);
        IReadOnlyList<WordTableRow> rows = table.Rows;

        rows[1].Cells[0].Paragraphs[0].Text = "Edited";
        Assert.Same(rows, table.Rows);
        rows[1].Cells[0].Paragraphs[0].Bold = true;
        Assert.Same(rows, table.Rows);
        rows[2].Cells[0].FillColor = OfficeColor.LightGreen;
        Assert.Same(rows, table.Rows);
        rows[2].Cells[0].AddParagraph("Second paragraph");
        Assert.Same(rows, table.Rows);
        WordTable nested = rows[0].Cells[0].AddTable(1, 1);
        Assert.Same(rows, table.Rows);
        nested.AddRow();
        Assert.Same(rows, table.Rows);
        Assert.Equal(2, nested.Rows.Count);
        document.AddParagraph("After the table");
        Assert.Same(rows, table.Rows);

        Assert.Equal(new[] { "R0", "Edited", "R2" }, rows.Select(_ => _.Cells[0].Paragraphs[0].Text));
    }

    [Fact]
    public void ConditionalFormattingKeepsTheRowList() {
        using WordDocument document = WordDocument.Create();
        WordTable table = document.AddTable(4, 2);
        IReadOnlyList<WordTableRow> rows = table.Rows;
        rows[0].Cells[0].Paragraphs[0].Text = "Status";
        rows[0].Cells[1].Paragraphs[0].Text = "Name";
        for (int index = 1; index < rows.Count; index++) {
            rows[index].Cells[0].Paragraphs[0].Text = index % 2 == 0 ? "Done" : "Open";
        }

        table.ConditionalFormatting("Status", "Done", WordTextMatchType.Equals, matchFillColor: OfficeColor.LightGreen,
            noMatchFillColor: OfficeColor.LightGray, highlightColumns: new[] { "Name" });

        Assert.Same(rows, table.Rows);
        Assert.Equal(new OfficeColor?[] { OfficeColor.LightGray, OfficeColor.LightGreen, OfficeColor.LightGray },
            rows.Skip(1).Select(_ => _.Cells[1].FillColor));
    }

    [Fact]
    public void RowsAreReadAgainWhenRowsAreAddedOrRemoved() {
        using WordDocument document = WordDocument.Create();
        WordTable table = CreateTable(document, 3);
        IReadOnlyList<WordTableRow> rows = table.Rows;

        WordTableRow added = table.AddRow();
        Assert.Equal(4, table.Rows.Count);
        Assert.Same(added, table.Rows[3]);

        WordTableRow inserted = table.AddRow(1, new object?[] { "Inserted" });
        Assert.Equal(new[] { "R0", "Inserted", "R1", "R2", "" }, FirstCellTexts(table));
        Assert.Same(inserted, table.Rows[1]);

        rows[2].Remove();
        Assert.Equal(new[] { "R0", "Inserted", "R1", "" }, FirstCellTexts(table));
        Assert.Equal(3, rows.Count);
    }

    [Theory]
    [InlineData("sdt")]
    [InlineData("customXml")]
    public void RowsAreReadAgainWhenAContainerOfRowsGainsOrLosesARow(string kind) {
        using WordDocument document = WordDocument.Create();
        WordTable table = CreateTable(document, 3);
        OfficeXmlNode container = WrapRow(table.Rows[1].RowNode, kind);
        IReadOnlyList<WordTableRow> rows = table.Rows;
        Assert.Equal(new[] { "R0", "R1", "R2" }, FirstCellTexts(table));

        container.Append(rows[0].RowNode.Clone());
        Assert.Equal(new[] { "R0", "R1", "R0", "R2" }, FirstCellTexts(table));

        rows[1].RowNode.Remove();
        Assert.Equal(new[] { "R0", "R0", "R2" }, FirstCellTexts(table));
    }

    [Fact]
    public void RowsAreReadAgainWhenAContentControlGainsItsContent() {
        using WordDocument document = WordDocument.Create();
        WordTable table = CreateTable(document, 2);
        OfficeXmlNode tableNode = table.TableNode;
        OfficeXmlNode control = tableNode.Append(tableNode.CreateElement(WordXml.W, "sdt"));
        IReadOnlyList<WordTableRow> rows = table.Rows;
        Assert.Equal(2, rows.Count);

        OfficeXmlNode content = control.CreateElement(WordXml.W, "sdtContent");
        content.Append(rows[0].RowNode.Clone());
        control.Append(content);

        Assert.Equal(new[] { "R0", "R1", "R0" }, FirstCellTexts(table));
    }

    [Fact]
    public void RowsAreReadAgainWhenARowChangeIsFollowedByManyOtherEdits() {
        using WordDocument document = WordDocument.Create();
        WordTable table = CreateTable(document, 2);
        IReadOnlyList<WordTableRow> rows = table.Rows;

        table.TableNode.Append(rows[0].RowNode.Clone());
        for (int index = 0; index < 200; index++) document.AddParagraph("Paragraph " + index);

        Assert.Equal(new[] { "R0", "R1", "R0" }, FirstCellTexts(table));
    }

    [Fact]
    public void RowsAreReadAgainWhenTheTableMovesIntoForeignMarkup() {
        using WordDocument document = WordDocument.Create();
        WordTable table = CreateTable(document, 2);
        Assert.Equal(2, table.Rows.Count);

        OfficeXmlNode tableNode = table.TableNode;
        OfficeXmlNode foreign = tableNode.Parent.InsertBefore(tableNode.CreateElement("urn:officeimo:foreign", "wrapper", "f"), tableNode);
        tableNode.Remove();
        foreign.Append(tableNode);

        Assert.Empty(table.Rows);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ConditionalFormattingReachesARowAddedByItsAction(bool severalConditions) {
        using WordDocument document = WordDocument.Create();
        WordTable table = CreateTable(document, 2);
        var formatted = new List<string>();
        void Format(WordParagraph paragraph) {
            formatted.Add(paragraph.Text);
            if (formatted.Count == 1) table.TableNode.Append(table.Rows[1].RowNode.Clone());
        }

        if (severalConditions) table.ConditionalFormatting(new[] { ("R0", "R1", WordTextMatchType.Equals) }, matchAll: true, matchTextFormat: Format);
        else table.ConditionalFormatting("R0", "R1", WordTextMatchType.Equals, matchTextFormat: Format);

        Assert.Equal(new[] { "R1", "R1" }, formatted);
    }

    private static WordTable CreateTable(WordDocument document, int rows) {
        WordTable table = document.AddTable(rows, 2);
        for (int row = 0; row < rows; row++) table.Rows[row].Cells[0].Paragraphs[0].Text = "R" + row;
        return table;
    }

    private static IEnumerable<string> FirstCellTexts(WordTable table) =>
        table.Rows.Select(_ => string.Concat(_.Cells[0].Paragraphs.Select(_ => _.Text)));

    private static OfficeXmlNode WrapRow(OfficeXmlNode row, string kind) {
        OfficeXmlNode wrapper = row.Parent.InsertBefore(row.CreateElement(WordXml.W, kind), row);
        OfficeXmlNode container = kind == "sdt" ? wrapper.Append(wrapper.CreateElement(WordXml.W, "sdtContent")) : wrapper;
        row.Remove();
        container.Append(row);
        return container;
    }
}
