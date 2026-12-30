using OfficeIMO.Pdf;
using Xunit;
using static OfficeIMO.Xps.Tests.XpsLogicalStructureTests;

namespace OfficeIMO.Xps.Tests;

public sealed class XpsPdfStreamTests {
    [Fact]
    public void DetailedDrawingsConvertWithTheDefaultLimits() {
        var document = XpsDocument.Create();
        var page = document.AddPage(new global::OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Pixels(500), global::OfficeIMO.OfficeLength.Pixels(500)));
        string figure = "M0,0" + string.Concat(Enumerable.Range(1, 1_000).Select(static step => "L" + step % 500 + "," + step * 7 % 500));
        for (int path = 0; path < 250; path++) page = page.AddPath(figure).Page;

        using var output = new MemoryStream();
        document.SaveAsPdf(output);

        output.Position = 0;
        Assert.Equal(1, PdfDocument.Load(output).Inspect().PageCount);
    }
    [Fact]
    public void APictureFilledPathMayUseMostOfThePathCommandLimit() {
        XpsPage page = XpsBrushFixtures.Create("image-None").Pages[0];
        var markup = page.GetMarkup();
        // Long coordinates also take the drawing past eight million characters.
        markup.Elements().Single().SetAttributeValue("Data", "M0,0" + string.Concat(Enumerable.Range(1, 600_000).Select(static step =>
            step % 2 == 0 ? "L0.25,0.25" : "L99.75,99.75")) + "Z");
        page.ReplaceMarkup(markup);

        Assert.NotEmpty(page.ToDrawing().Elements);
    }
    [Fact]
    public void RepeatedPageOccurrencesShareProjectionCommandBudget() {
        var document = XpsDocument.Create();
        var page = document.AddPage(new global::OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Pixels(100), global::OfficeIMO.OfficeLength.Pixels(100))).AddPath("M10,10H20V20H10Z").Page;
        var options = new XpsPdfExportOptions { MaxPathCommands = 8 };
        using (var single = new MemoryStream())
            Assert.Equal(1, document.SaveAsPdf(single, options).ItemsWritten);

        document.Documents[0].AddPage(page, 1);
        using var output = new MemoryStream(new byte[] { 1, 2, 3 }, true);
        output.Position = 2;

        OfficeIMO.OfficeLimitExceededException error = Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => document.SaveAsPdf(output, options));
        Assert.Contains("MaxPathCommands", error.Message, StringComparison.Ordinal);
        Assert.Equal(new byte[] { 1, 2, 3 }, output.ToArray());
        Assert.Equal(2, output.Position);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void StreamExportRetainsNativeTextAndLeavesTheCallerStreamOpen(bool semantics) {
        var document = Create(XpsFormat.OpenXps, new[] { "Alpha", "Beta" });
        document.Pages[0].ReplaceStoryFragmentsMarkup(Fragments(document, null, null, Paragraph(document.StructureNamespace, "Beta", "Alpha")));
        using var output = new MemoryStream();
        OfficeConversionReport saved = document.SaveAsPdf(output, new XpsPdfExportOptions { PdfOptions = new PdfCreateOptions { TaggedStructureMode = semantics ? PdfTaggedStructureMode.CatalogMarkers : PdfTaggedStructureMode.None } });
        Assert.Equal(document.Pages.Count, saved.ItemsWritten);
        Assert.True(output.CanWrite); Assert.True(output.Length > 0);
        var read = PdfDocument.Load(new System.IO.MemoryStream(output.ToArray()));
        Assert.Equal(semantics, read.Inspect().TaggedContent != null);
        Assert.Contains("Alpha", PdfDocument.Load(new System.IO.MemoryStream(output.ToArray())).Read().Text);
        Assert.Contains("Beta", PdfDocument.Load(new System.IO.MemoryStream(output.ToArray())).Read().Text);
    }

    [Fact]
    public void StreamExportAppliesTheClonedNativePdfSecuritySettings() {
        var options = new XpsPdfExportOptions { PdfOptions = new PdfCreateOptions().Encryption("original") };
        var snapshot = options.Clone(); options.PdfOptions.Encryption("changed");
        using var output = new MemoryStream();
        Create(XpsFormat.Xps, new[] { "Protected" }).SaveAsPdf(output, snapshot);
        var loaded = PdfDocument.Load(new System.IO.MemoryStream(output.ToArray()), new PdfLoadOptions { Password = "original" });
        Assert.Contains("Protected", loaded.Read().Text);
    }

    [Fact]
    public void PreCanceledExportDoesNotTouchCallerOutput() {
        using var output = new MemoryStream(new byte[] { 1, 2, 3 }, true); output.Position = 2;
        Assert.Throws<OperationCanceledException>(() => Create(XpsFormat.Xps, new[] { "Text" })
            .SaveAsPdf(output, cancellationToken: new CancellationToken(true)));
        Assert.Equal(new byte[] { 1, 2, 3 }, output.ToArray()); Assert.Equal(2, output.Position); Assert.True(output.CanWrite);
    }
}
