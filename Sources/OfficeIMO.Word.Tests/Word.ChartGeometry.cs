using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO;
using OfficeIMO.Word;
using OfficeIMO.TestSupport.OpenXml;
using Xunit;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;

namespace OfficeIMO.Tests;

public sealed class WordChartLengthTests {
    [Fact]
    public void ChartFramesRetainExactNativeDimensionsThroughCreationResizeAndReload() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.ColumnClustered,
            new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Values", new[] { 1d, 2d }) { Color = OfficeColor.Blue } }),
            new WordChartOptions { Title = "Exact geometry", Width = OfficeLength.Emus(1234567), Height = OfficeLength.Emus(2345678) });
        Assert.Equal(1234567, WordNodeXml.Read<DocumentFormat.OpenXml.Wordprocessing.Drawing>(chart.DrawingElement).Descendants<DW.Extent>().Single().Cx!.Value);
        chart.Size(OfficeLength.Emus(3456789));
        byte[] bytes = document.ToBytes();
        using var package = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var extent = package.MainDocumentPart!.Document.Descendants<DW.Extent>().Single();
        Assert.Equal(3456789, extent.Cx!.Value);
        Assert.Equal(2345678, extent.Cy!.Value);
        var errors = new OpenXmlValidator(DocumentFormat.OpenXml.FileFormatVersions.Microsoft365).Validate(package).ToArray();
        Assert.True(errors.Length == 0, string.Join(System.Environment.NewLine, errors.Select(error => error.Description)));
        using var loaded = WordDocument.Load(new MemoryStream(bytes));
        Assert.Single(loaded.Charts).Size(OfficeLength.Centimeters(2), OfficeLength.Points(30));
        var loadedExtent = WordNodeXml.Read<DocumentFormat.OpenXml.Wordprocessing.Drawing>(Assert.Single(loaded.Charts).DrawingElement).Descendants<DW.Extent>().Single();
        Assert.Equal(720000, loadedExtent.Cx!.Value);
        Assert.Equal(381000, loadedExtent.Cy!.Value);
    }
}
