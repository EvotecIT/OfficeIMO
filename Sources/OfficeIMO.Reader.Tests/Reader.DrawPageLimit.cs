using OfficeIMO.OpenDocument;
using OfficeIMO.Reader.OpenDocument;
using Xunit;

namespace OfficeIMO.Reader.Tests;

public sealed class ReaderDrawPageLimitTests {
    [Theory]
    [InlineData("odg")]
    [InlineData("fodg")]
    public void BlankPagesCountBeforeTheFirstChunkOrRichResult(string extension) {
        var document = OdgDocument.Create();
        document.AddPage("First").Shapes.AddTextBox(new OfficeRect(OfficeLength.Centimeters(1), OfficeLength.Centimeters(1), OfficeLength.Centimeters(3), OfficeLength.Centimeters(2)), "Visible");
        document.AddPage("Blank");
        using var buffer = new MemoryStream();
        if (extension == "fodg") document.Save(buffer, new OdfSaveOptions { Format = OdfFileFormat.FlatXml, LossPolicy = OfficeLossPolicy.Report });
        else document.Save(buffer);
        byte[] source = buffer.ToArray();
        string name = "drawing." + extension;
        var limited = Reader(1);
        using var chunks = limited.Enumerate(source, name).GetEnumerator();
        var error = Assert.Throws<OfficeLimitExceededException>(() => chunks.MoveNext());
        Assert.Equal("OpenDocument.MaxDrawingPages", error.LimitName);
        Assert.Equal(1, error.Limit);
        Assert.Throws<OfficeLimitExceededException>(() => limited.ReadDocument(source, name));
        Assert.Equal("Visible", Reader(2).Enumerate(source, name).First().Text);
    }

    private static OfficeDocumentReader Reader(int limit) => new OfficeDocumentReaderBuilder()
        .AddOpenDocumentHandler(new ReaderOpenDocumentOptions { MaxDrawingPages = limit }).Build();
}
