using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public partial class PdfReadStreamTests {
    [Fact]
    public void RewriteApis_PreserveSimpleOutlinePdfsForCopiedPages() {
        byte[] outline = BuildOutlinePdf();

        AssertOutline(PdfPageExtractor.ExtractPages(outline, 1));
        var splitPages = PdfPageExtractor.SplitPages(outline);
        Assert.Single(splitPages);
        AssertOutline(splitPages[0]);
        AssertOutline(PdfPageEditor.ReorderPages(outline, 1));
        AssertOutline(PdfPageEditor.RotatePages(outline, 90));
        AssertOutline(PdfMetadataEditor.UpdateMetadata(outline, title: "Updated"));
        AssertOutline(PdfMerger.Merge(outline));
        AssertOutline(PdfStamper.StampText(outline, "STAMP"));

        static void AssertOutline(byte[] output) {
            PdfDocumentInfo info = PdfInspector.Inspect(output);
            PdfBookmarkItem item = Assert.Single(info.Bookmarks);
            Assert.Equal("Executive summary", item.Title);
            Assert.Equal(1, item.PageNumber);
        }
    }

    [Fact]
    public void RewriteApis_RetainSurvivingOutlinesWhenOtherDestinationPagesAreDeleted() {
        byte[] outline = BuildTwoPageOutlinePdf();

        byte[] output = PdfPageEditor.DeletePages(outline, 2);

        var item = Assert.Single(PdfInspector.Inspect(output).Bookmarks);
        Assert.Equal("Executive summary", item.Title);
        Assert.Equal(1, item.PageNumber);
    }

    [Fact]
    public void ReadApis_ResolveOutlineIndirectDestinations() {
        PdfDocumentInfo info = PdfInspector.Inspect(BuildIndirectOutlineDestinationPdf());

        PdfBookmarkItem item = Assert.Single(info.Bookmarks);
        Assert.Equal("Indirect destination", item.Title);
        Assert.Equal(1, item.PageNumber);
        Assert.Equal(144d, item.DestinationTop);
    }

    [Fact]
    public void ReadApis_ResolveOutlineGoToActionDestinations() {
        PdfDocumentInfo info = PdfInspector.Inspect(BuildGoToActionOutlinePdf());

        PdfBookmarkItem item = Assert.Single(info.Bookmarks);
        Assert.Equal("Chapter 1", item.Title);
        Assert.Equal(1, item.PageNumber);
        Assert.Equal(200d, item.DestinationTop);
        Assert.Equal(PdfOpenActionDestinationMode.Xyz, item.DestinationMode);
    }

    [Fact]
    public void ReadApis_ResolveOutlineFitHorizontalDestinations() {
        PdfDocumentInfo info = PdfInspector.Inspect(BuildFitHorizontalOutlinePdf());

        PdfBookmarkItem item = Assert.Single(info.Bookmarks);
        Assert.Equal("Fit horizontal", item.Title);
        Assert.Equal(1, item.PageNumber);
        Assert.Equal(144d, item.DestinationTop);
        Assert.Equal(PdfOpenActionDestinationMode.FitHorizontal, item.DestinationMode);
    }

    [Fact]
    public void ReadApis_ResolveOutlineNamedDestinationTargets() {
        AssertOutline(BuildDirectNamedDestinationOutlinePdf(), "Direct named destination", 200d);
        AssertOutline(BuildNameTreeNamedDestinationOutlinePdf(), "Name-tree named destination", 188d);
        AssertOutline(BuildGoToActionNamedDestinationOutlinePdf(), "Action named destination", 176d);

        static void AssertOutline(byte[] pdf, string expectedTitle, double expectedTop) {
            PdfDocumentInfo info = PdfInspector.Inspect(pdf);

            PdfBookmarkItem item = Assert.Single(info.Bookmarks);
            Assert.Equal(expectedTitle, item.Title);
            Assert.Equal(1, item.PageNumber);
            Assert.Equal(expectedTop, item.DestinationTop);
            Assert.Equal(PdfOpenActionDestinationMode.Xyz, item.DestinationMode);
            PdfNamedDestination destination = Assert.Single(info.NamedDestinations);
            Assert.Equal("Chapter1", destination.Name);
            Assert.Equal(1, destination.PageNumber);
            Assert.Equal(expectedTop, destination.DestinationTop);
            Assert.Equal(PdfOpenActionDestinationMode.Xyz, destination.DestinationMode);
        }
    }

    [Fact]
    public void ReadApis_ResolveOutlineNamedDestinationTargetsByTokenNamespace() {
        PdfDocumentInfo info = PdfInspector.Inspect(BuildMixedNamedDestinationOutlinePdf());

        Assert.Equal(3, info.Bookmarks.Count);
        Assert.Equal("Direct name destination", info.Bookmarks[0].Title);
        Assert.Equal(144d, info.Bookmarks[0].DestinationTop);
        Assert.Equal("Name-tree string destination", info.Bookmarks[1].Title);
        Assert.Equal(188d, info.Bookmarks[1].DestinationTop);
        Assert.Equal("Dictionary string destination", info.Bookmarks[2].Title);
        Assert.Equal(188d, info.Bookmarks[2].DestinationTop);
    }

    [Fact]
    public void RewriteApis_PreserveGoToActionOutlinePdfsForCopiedPages() {
        byte[] outline = BuildGoToActionOutlinePdf();

        AssertOutline(PdfPageExtractor.ExtractPages(outline, 1));
        var splitPages = PdfPageExtractor.SplitPages(outline);
        Assert.Single(splitPages);
        AssertOutline(splitPages[0]);
        AssertOutline(PdfPageEditor.ReorderPages(outline, 1));
        AssertOutline(PdfPageEditor.RotatePages(outline, 90));
        AssertOutline(PdfMetadataEditor.UpdateMetadata(outline, title: "Updated"));
        AssertOutline(PdfMerger.Merge(outline));
        AssertOutline(PdfStamper.StampText(outline, "STAMP"));

        static void AssertOutline(byte[] output) {
            PdfBookmarkItem item = Assert.Single(PdfInspector.Inspect(output).Bookmarks);
            Assert.Equal("Chapter 1", item.Title);
            Assert.Equal(1, item.PageNumber);
            Assert.Equal(200d, item.DestinationTop);
        }
    }

    [Fact]
    public void RewriteApis_PreserveGoToActionOutlinePdfsWithIndirectDestinationsForCopiedPages() {
        byte[] outline = BuildGoToActionIndirectDestinationPdf();

        PdfDocumentPreflight preflight = PdfInspector.Preflight(outline);
        Assert.True(preflight.CanRewrite);
        Assert.False(preflight.HasRewriteBlocker(PdfRewriteBlockerKind.Outlines));

        byte[] output = PdfPageExtractor.ExtractPages(outline, 1);

        PdfBookmarkItem item = Assert.Single(PdfInspector.Inspect(output).Bookmarks);
        Assert.Equal("Indirect GoTo action", item.Title);
        Assert.Equal(1, item.PageNumber);
        Assert.Equal(188d, item.DestinationTop);
    }

    [Fact]
    public void RewriteApis_PreserveGoToActionOutlinePdfsWithDictionaryDestinationsForCopiedPages() {
        byte[] outline = BuildGoToActionDictionaryDestinationPdf();

        PdfDocumentPreflight preflight = PdfInspector.Preflight(outline);
        Assert.True(preflight.CanRewrite);
        Assert.False(preflight.HasRewriteBlocker(PdfRewriteBlockerKind.Outlines));

        byte[] output = PdfPageExtractor.ExtractPages(outline, 1);

        PdfBookmarkItem item = Assert.Single(PdfInspector.Inspect(output).Bookmarks);
        Assert.Equal("Dictionary GoTo action", item.Title);
        Assert.Equal(1, item.PageNumber);
        Assert.Equal(188d, item.DestinationTop);
    }

    [Fact]
    public void Preflight_BlocksCyclicGoToActionOutlineDestinations() {
        PdfDocumentPreflight report = PdfInspector.Preflight(BuildCyclicGoToActionDestinationPdf());

        Assert.True(report.CanRead);
        Assert.False(report.CanRewrite);
        Assert.Contains(report.RewriteBlockers, blocker => blocker.Kind == PdfRewriteBlockerKind.Outlines);
    }

    [Fact]
    public void PageExtractionKeepsButOtherRewriteApisRejectComplexOutlinePdfsWithClearUnsupportedDiagnostic() {
        byte[] outline = BuildUriActionOutlinePdf();

        static void AssertOutline(Action action) {
            var exception = Assert.ThrowsAny<NotSupportedException>(action);
            Assert.Contains("PDF outlines are not supported for rewriting by OfficeIMO.Pdf yet.", exception.Message, StringComparison.Ordinal);
        }

        AssertExtractionKeepsCatalogStructure(outline);
        AssertOutline(() => PdfMetadataEditor.UpdateMetadata(outline, title: "Updated"));
        AssertOutline(() => PdfMerger.Merge(outline));
        AssertOutline(() => PdfStamper.StampText(outline, "STAMP"));
    }

    /// <summary>Extraction and splitting succeed and still carry every structure the source's other rewriters refuse.</summary>
    private static void AssertExtractionKeepsCatalogStructure(byte[] pdf) {
        PdfDocumentPreflight source = PdfInspector.Preflight(pdf);
        Assert.NotEmpty(source.RewriteBlockers);
        foreach (byte[] output in PdfPageExtractor.SplitPages(pdf).Prepend(PdfPageExtractor.ExtractPages(pdf, 1))) {
            PdfDocumentPreflight result = PdfInspector.Preflight(output);
            Assert.True(result.CanRead, string.Join(" ", result.Diagnostics));
            foreach (PdfRewriteBlocker blocker in source.RewriteBlockers)
                Assert.True(result.HasRewriteBlocker(blocker.Kind), blocker.Kind + " was not kept.");
        }
    }


}
