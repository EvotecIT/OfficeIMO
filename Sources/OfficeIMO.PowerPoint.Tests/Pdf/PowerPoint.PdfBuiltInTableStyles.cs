using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.OpenXml;
using OfficeIMO.PowerPoint.Pdf;
using Xunit;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Tests.Pdf;

public sealed class PowerPointPdfBuiltInTableStylesTests {
    private const string TableText = "Styled table text";

    [Fact]
    public void RepeatedPdfExportsDoNotGrowTheBuiltInTableStyleTree() {
        using var deck = OpenTemplate(ReadTemplate());
        PowerPointTable table = AddStyledTable(deck);
        var tree = Assert.IsType<OfficeXmlTree>(PowerPointSlideImageRenderer.ResolveTableStyleElement(table).Tree);
        Assert.NotSame(deck.PresentationPartRef.RelatedPart(PowerPointDocument.TableStylesRelationshipType).Root.Tree, tree);
        int nodeCount = tree.NodeCount;

        for (int export = 0; export < 5; export++) {
            AssertExportedTableText(deck);
        }

        Assert.Equal(nodeCount, tree.NodeCount);
    }

    [Fact]
    public async Task ConcurrentPdfExportsPreserveBuiltInTableText() {
        byte[] template = ReadTemplate();
        var start = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
        Task[] exports = Enumerable.Range(0, 32).Select(_ => Task.Run(async () => {
            await start.Task;
            using var deck = OpenTemplate(template);
            AddStyledTable(deck);
            AssertExportedTableText(deck);
        })).ToArray();

        start.SetResult(true);
        await Task.WhenAll(exports);
    }

    private static byte[] ReadTemplate() => File.ReadAllBytes(Path.Combine(RepositoryTestPaths.Find(),
        "Assets", "PowerPointTemplates", "PowerPointBlank.pptx"));

    private static PowerPointDocument OpenTemplate(byte[] template) =>
        PowerPointDocument.Load(new MemoryStream(template, writable: false));

    private static PowerPointTable AddStyledTable(PowerPointDocument deck) {
        PowerPointTable table = Assert.Single(deck.Slides).AddTable(3, 3, new PowerPointTableOptions { Left = OfficeLength.Points(40), Top = OfficeLength.Points(40), Width = OfficeLength.Points(400), Height = OfficeLength.Points(170) });
        table.StyleId = "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}";
        table.GetCell(0, 0).Text = TableText;
        return table;
    }

    private static void AssertExportedTableText(PowerPointDocument deck) {
        using PdfCore.PdfDocument exported = deck.ToPdf();
        using var reopened = UglyToad.PdfPig.PdfDocument.Open(exported.ToBytes(new PdfCore.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Equal(1, reopened.NumberOfPages);
        Assert.Contains(TableText, reopened.GetPage(1).Text);
    }
}
