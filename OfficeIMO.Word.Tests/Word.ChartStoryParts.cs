using OfficeIMO.Drawing;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.TestSupport.OpenXml;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class WordChartStoryPartTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NativeChart_IsOwnedByItsHeaderOrFooterAndSurvivesReopen(bool footer) {
        using var document = WordDocument.Create();
        var bodyChart = document.AddChart(OfficeChartType.ColumnClustered,Data(1));
        WordHeaderFooter region = footer ? document.Sections[0].PageSetup.Footer : document.Sections[0].PageSetup.Header;
        var paragraph = region.AddParagraph();
        var chart = paragraph.AddChart(OfficeChartType.ColumnClustered,Data(9));
        string owner = region.StoryPartName!;
        Assert.Single(WordPackageView.For(document).OwnedPart(owner).Parts(WordOwnedChartPart.ChartRelationshipType));
        const string collisionId = "rIdChartCollision";
        ChangeChartReferenceId(document, bodyChart, WordPackageXml.Main(document).PartName, collisionId);
        ChangeChartReferenceId(document, chart, owner, collisionId);
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.Equal(9d, snapshot.Data.Series.Single().Values.Single());
        chart.SetData(OfficeChartType.ColumnClustered, Data(11));
        Assert.True(bodyChart.TryGetOfficeSnapshot(out var bodySnapshot));
        Assert.Equal(1d, bodySnapshot.Data.Series.Single().Values.Single());
        Assert.Empty(document.ValidateDocument());
        using var stream = new MemoryStream(); document.Save(stream); stream.Position = 0;
        using var reopened = WordDocument.Load(stream);
        WordHeaderFooter reopenedRegion = footer ? reopened.Sections[0].PageSetup.Footer : reopened.Sections[0].PageSetup.Header;
        var reopenedChart = reopenedRegion.Paragraphs.SelectMany(p => p.GetRuns()).Single(p => p.IsChart).Chart!;
        Assert.True(reopenedChart.TryGetOfficeSnapshot(out snapshot));
        Assert.Equal(11d, snapshot.Data.Series.Single().Values.Single());
        Assert.Empty(reopened.ValidateDocument());
    }

    /// <summary>Gives the chart's relationship from <paramref name="ownerPartName"/> the id <paramref name="id"/>, in the package and in the drawing.</summary>
    private static void ChangeChartReferenceId(WordDocument document, WordChart chart, string ownerPartName, string id) {
        string current = WordNodeXml.Read<DocumentFormat.OpenXml.Wordprocessing.Drawing>(chart.DrawingElement)
            .Descendants<DocumentFormat.OpenXml.Drawing.Charts.ChartReference>().Single().Id!.Value!;
        OfficeXmlTree relationships = WordPackageView.For(document).OwnedPackage.GetRelationships(ownerPartName);
        for (int node = relationships.FirstChildOf(relationships.Root); node != OfficeXmlTree.NoNode; node = relationships.NextSiblingOf(node)) {
            if (relationships.KindOf(node) == OfficeXmlTreeNodeKind.Element
                && relationships.GetAttribute(node, OfficeXmlNamespaces.None, "Id") == current) {
                relationships.SetAttribute(node, OfficeXmlNamespaces.None, "Id", id);
            }
        }
        document._ownedModel!.MarkChanged();
        WordNodeXml.Edit<DocumentFormat.OpenXml.Wordprocessing.Drawing>(document, chart.DrawingElement,
            drawing => drawing.Descendants<DocumentFormat.OpenXml.Drawing.Charts.ChartReference>().Single().Id = id);
    }

    private static OfficeChartData Data(double value) => new(new[] { "A" }, new[] { new OfficeSeries("Values", new[] { value }) });
}
