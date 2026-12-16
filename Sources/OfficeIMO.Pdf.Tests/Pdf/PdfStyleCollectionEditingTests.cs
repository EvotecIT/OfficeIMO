using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfStyleCollectionEditingTests {
    [Fact]
    public void ParagraphTabStops_RemoveOnlyTheRequestedStop() {
        var style = new PdfParagraphStyle();
        PdfTabStop first = style.AddTabStop(global::OfficeIMO.OfficeLength.Points(72));
        PdfTabStop second = style.AddTabStop(global::OfficeIMO.OfficeLength.Points(144), PdfTabAlignment.Right);

        Assert.True(style.RemoveTabStop(first));
        Assert.False(style.RemoveTabStop(first));

        Assert.Same(second, Assert.Single(style.TabStops));
    }

    [Fact]
    public void PageSummary_RemovesAggregatesAndRowsByPosition() {
        var summary = new PdfTablePageSummary();
        PdfTableAggregate amount = summary.Sum("amount", column: 2);
        PdfTableAggregate quantity = summary.Sum("quantity", column: 1);
        summary.AddPageFooterRow("Carried forward", "", amount.RunningToken);
        summary.AddPageFooterRow("Quantity", quantity.RunningToken, "");
        summary.AddContinuationHeaderRow("Brought forward", "", amount.BroughtForwardToken);

        Assert.True(summary.Remove(quantity));
        summary.RemovePageFooterRow(1).RemoveContinuationHeaderRow(0);

        Assert.Same(amount, Assert.Single(summary.Aggregates));
        Assert.Single(summary.PageFooterRows);
        Assert.Empty(summary.ContinuationHeaderRows);
        Assert.Throws<ArgumentOutOfRangeException>(() => summary.RemovePageFooterRow(1));
    }

    [Fact]
    public void AddTable_AppliesOptionsCaptionWithoutChangingTheCallerStyle() {
        var style = new PdfTableStyle { HeaderRowCount = 0 };

        PdfDocument document = PdfDocument.Create();
        PdfTable table = document.AddTable(new[] { new[] { "Cell" } }, new PdfTableOptions { Style = style, Caption = "Quarterly totals" });
        byte[] bytes = document.ToBytes();

        Assert.Equal("Quarterly totals", table.Caption);
        Assert.Contains("Quarterly totals", PdfDocument.Load(new MemoryStream(bytes)).Read().Text, StringComparison.Ordinal);
        Assert.Null(style.Caption);
        Assert.Throws<NotSupportedException>(() =>
            PdfDocument.Create().AddTable(new[] { new[] { "Cell" } }, new PdfTableOptions { Name = "Totals" }));
    }

    [Fact]
    public void ImageDocumentSource_OpenRead_ReturnsReadOnlyPayload() {
        byte[] payload = { 1, 2, 3, 4 };
        var source = new PdfImageDocumentSource(payload);

        using Stream stream = source.OpenRead();
        using var copy = new MemoryStream();
        stream.CopyTo(copy);

        Assert.False(stream.CanWrite);
        Assert.Equal(payload, copy.ToArray());
        Assert.Equal(payload, source.ToBytes());
    }
}
