using OfficeIMO.Pdf;

namespace OfficeIMO.OptionsContract.Tests;

public sealed class PdfAuthoringContractTests {
    [Fact]
    public void KeyValueTablesAcceptTargetTypedRowsAndRichValues() {
        using var document = PdfDocument.Create();
        var table = document.AddKeyValueTable([new("Invoice", "A-1")]);
        Assert.Equal(1, table.RowCount);
        Assert.Equal(2, table.ColumnCount);

        var builder = document.Content;
        Assert.Same(builder, builder.KeyValueTable([new("Customer", "Example")]));
        var empty = new PdfKeyValueRow(null, null);
        Assert.Empty(Assert.Single(empty.KeyRuns).Text);
        Assert.Empty(Assert.Single(empty.ValueRuns).Text);
        var rich = PdfKeyValueRow.Rich([PdfTextRun.Create("Total")], [PdfTextRun.Create("10")]);
        Assert.Equal(2, document.AddKeyValueTable([empty, rich]).RowCount);
    }

    [Fact]
    public void PlainCellsAcceptNullAndRichCellsKeepSpansLinksAndRuns() {
        Assert.Empty(new PdfTableCell(null).Text);
        Assert.Equal(2, PdfTableCell.Span(null, 2).ColumnSpan);
        Assert.Empty(PdfTableCell.Merge(null).Text);
        Assert.Empty(PdfTableCell.WithImages(null, []).Text);
        Assert.Empty(PdfTableCell.WithFormFields(null, []).Text);
        Assert.Empty(PdfTableCell.WithCheckBoxes(null, []).Text);

        var cell = PdfTableCell.RichTextCell([PdfTextRun.Create("One"), PdfTextRun.Create("Two")],
            linkUri: "https://example.org/", columnSpan: 2, rowSpan: 3);
        Assert.Equal("OneTwo", cell.Text);
        Assert.Equal("Two", cell.Runs[1].Text);
        Assert.Equal("https://example.org/", cell.LinkUri);
        Assert.Equal(2, cell.ColumnSpan);
        Assert.Equal(3, cell.RowSpan);
    }

    [Fact]
    public void ByteResultProtectsStoredBytesAndPreservesFailureCause() {
        byte[] source = [1, 2];
        var success = PdfBytesResult.FromSuccess(source);
        source[0] = 0;
        success.Value[1] = 0;
        Assert.Equal(new byte[] { 1, 2 }, success.RequireValue());
        success.RequireValue()[0] = 0;
        Assert.Equal(new byte[] { 1, 2 }, success.Value);

        var cause = new InvalidDataException("Invalid input");
        var failure = PdfBytesResult.FromFailure(cause);
        var exception = Assert.Throws<InvalidOperationException>(() => failure.RequireValue());
        Assert.Same(cause, exception.InnerException);
    }
}
