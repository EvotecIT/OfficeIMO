using System.Text;
using System.Xml.Linq;
using Xunit;

namespace OfficeIMO.Xps.Tests;

public sealed class XpsStructureTests {
    [Theory]
    [InlineData(XpsFormat.Xps)]
    [InlineData(XpsFormat.OpenXps)]
    public void LoadedDocumentsCanInsertMoveRemoveAndReopenWithoutLosingNativeParts(XpsFormat format) {
        var created = XpsDocument.Create(new XpsCreateOptions { Format = format }); created.AddPage(new global::OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Pixels(100), global::OfficeIMO.OfficeLength.Pixels(80))).AddPath("M0,0H20V20Z");
        created.AddResource("Metadata/opaque.bin", new byte[] { 7, 9 }, "application/octet-stream");
        var doc = XpsDocument.Load(created.ToBytes()); var original = doc.Pages[0];
        var first = doc.Documents[0]; var second = doc.AddDocument();
        var inserted = first.AddPage(new global::OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Pixels(120), global::OfficeIMO.OfficeLength.Pixels(90)), index: 0); second.AddPage(original, 0);
        Assert.Same(original, doc.Pages[2]);
        first.MovePage(1, 0); Assert.Same(original, doc.Pages[0]);
        first.MovePageTo(1, second, 0); Assert.Same(inserted, second.Pages[0]);
        doc.MoveDocument(1, 0); Assert.Same(inserted, doc.Pages[0]);
        doc.RemoveDocumentAt(1); second.RemovePageAt(1);
        var reopened = XpsDocument.Load(doc.ToBytes());
        Assert.Single(reopened.Documents); Assert.Single(reopened.Pages);
        Assert.Equal(120, reopened.Pages[0].Width.ToPixels());
        Assert.Contains(original.PartName, reopened.PartNames);
        Assert.Equal(new byte[] { 7, 9 }, reopened.GetPartBytes("Metadata/opaque.bin"));
        Assert.Equal(doc.ToBytes(), doc.ToBytes());
        // Removed backing objects are still usable, and their edits survive restoration.
        original.AddPath("M2,2H10V10Z", OfficeColor.Parse("#FF0000"));
        doc.AddDocument(first, 0);
        Assert.Same(original, doc.Pages[0]);
        Assert.Equal("#FFFF0000", (string?)XpsDocument.Load(doc.ToBytes()).Pages[0].GetMarkup().Elements().Last().Attribute("Fill"));
    }

    [Fact]
    public void RepeatedReferencesShareStructureAndNavigationIsReindexed() {
        var doc = XpsDocument.Create(); var one = doc.AddPage(new global::OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Pixels(100), global::OfficeIMO.OfficeLength.Pixels(100))); var two = doc.AddPage(new global::OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Pixels(100), global::OfficeIMO.OfficeLength.Pixels(100)));
        var pageXml = two.GetMarkup(); XNamespace ns = pageXml.Name.Namespace;
        pageXml.Add(new XElement(ns + "Path", new XAttribute("Name", "target"), new XAttribute("Data", "M0,0H10V10Z"), new XAttribute("Fill", "#FF000000")));
        two.ReplaceMarkup(pageXml);
        one.AddPath("M0,0H10V10Z"); var source = one.GetMarkup(); source.Elements().Single().SetAttributeValue("FixedPage.NavigateUri", "/Documents/1/FixedDocument.fdoc#target"); one.ReplaceMarkup(source);
        byte[] bytes = XpsDocumentTests.Rewrite(doc.ToBytes(), doc.Documents[0].PartName, b => {
            var xml = XElement.Parse(Encoding.UTF8.GetString(b)); xml.SetAttributeValue("custom", "retained");
            xml.Elements().Last().SetAttributeValue("custom-page", "retained");
            xml.Elements().Last().Add(new XElement(ns + "PageContent.LinkTargets", new XElement(ns + "LinkTarget", new XAttribute("Name", "target"))));
            return Encoding.UTF8.GetBytes(xml.ToString());
        });
        doc = XpsDocument.Load(bytes); var document = doc.Documents[0];
        doc.AddDocument(document, 1); Assert.Same(doc.Documents[0], doc.Documents[1]);
        document.MovePage(1, 0); Assert.Same(doc.Pages[0], doc.Pages[2]);
        Assert.Equal("retained", (string?)document.GetMarkup().Attribute("custom"));
        Assert.Equal("retained", (string?)document.GetMarkup().Elements().First().Attribute("custom-page"));
        Assert.Contains("page-1.svg#xps-target", doc.Pages[1].ToSvg().Svg);
        var other = doc.AddDocument(); document.MovePageTo(0, other, 0);
        Assert.Equal("retained", (string?)other.GetMarkup().Elements().Single().Attribute("custom-page"));
        Assert.Single(other.GetMarkup().Descendants(ns + "LinkTarget"));
        Assert.Equal(3, doc.Pages.Count);
        Assert.Contains("page-3.svg#xps-target", doc.Pages[0].ToSvg().Svg);
    }

    [Fact]
    public void FailedRepeatedDocumentEditsAreAtomicAndEmptySequenceCanAppend() {
        var created = XpsDocument.Create(); created.AddPage(new global::OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Pixels(100), global::OfficeIMO.OfficeLength.Pixels(100)));
        var doc = XpsDocument.Load(created.ToBytes(), new XpsLoadOptions { Limits = { MaxPages = 2 } });
        var first = doc.Documents[0]; doc.AddDocument(first, 1);
        byte[] before = doc.ToBytes(); string[] parts = doc.PartNames.ToArray();
        Assert.Equal("MaxPages", Assert.Throws<OfficeLimitExceededException>(() => first.AddPage()).LimitName);
        Assert.Equal(before, doc.ToBytes()); Assert.Equal(parts, doc.PartNames);
        Assert.Throws<ArgumentOutOfRangeException>(() => doc.MoveDocument(0, 2));
        Assert.Throws<ArgumentException>(() => first.AddPage(XpsDocument.Create().AddPage(), 0));
        doc.RemoveDocumentAt(1); doc.RemoveDocumentAt(0);
        var page = doc.AddPage(new global::OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Pixels(200), global::OfficeIMO.OfficeLength.Pixels(300)));
        Assert.Single(doc.Documents); Assert.Same(page, doc.Pages.Single());
        Assert.NotEqual(first.PartName, doc.Documents[0].PartName);
        Assert.Single(XpsDocument.Load(doc.ToBytes()).Pages);
    }

    [Fact]
    public void CrossDocumentMoveWithRepeatedDestinationHonorsSequencePageLimitAtomically() {
        var created = XpsDocument.Create(); created.AddPage(new global::OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Pixels(100), global::OfficeIMO.OfficeLength.Pixels(100))); created.AddDocument();
        var doc = XpsDocument.Load(created.ToBytes(), new XpsLoadOptions { Limits = { MaxPages = 1 } });
        var target = doc.Documents[1]; doc.AddDocument(target, 2);
        byte[] before = doc.ToBytes();
        Assert.Equal("MaxPages", Assert.Throws<OfficeLimitExceededException>(() => doc.Documents[0].MovePageTo(0, target, 0)).LimitName);
        Assert.Equal(before, doc.ToBytes()); Assert.Single(doc.Pages);
    }
    [Fact]
    public void ResourceReplacementIsSharedAndCannotOverwriteStructure() {
        var doc = XpsDocument.Create(); doc.AddPage();
        doc.AddResource("data.bin", new byte[] { 1 }, "application/octet-stream");
        byte[] replacement = { 2, 3 }; doc.ReplaceResource("data.bin", replacement); replacement[0] = 9;
        Assert.Equal(new byte[] { 2, 3 }, XpsDocument.Load(doc.ToBytes()).GetPartBytes("data.bin"));
        Assert.Throws<ArgumentException>(() => doc.ReplaceResource(doc.Pages[0].PartName, new byte[] { 1 }));
        Assert.Throws<ArgumentException>(() => doc.ReplaceResource(doc.Documents[0].PartName, new byte[] { 1 }));
    }
    [Fact]
    public void PageReplacementRespectsLoadedXmlLimitsAndKeepsOriginalOnFailure() {
        var created = XpsDocument.Create(); created.AddPage();
        var doc = XpsDocument.Load(created.ToBytes(), new XpsLoadOptions { Limits = { MaxDepth = 2 } });
        var page = doc.Pages[0]; var xml = page.GetMarkup(); XNamespace ns = xml.Name.Namespace;
        xml.Add(new XElement(ns + "Canvas", new XElement(ns + "Canvas", new XElement(ns + "Canvas"))));
        Assert.Equal("MaxDepth", Assert.Throws<OfficeLimitExceededException>(() => page.ReplaceMarkup(xml)).LimitName);
        Assert.Empty(page.GetMarkup().Elements());
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void StructuralEditsBudgetRegeneratedMetadataBeforeMutation(bool partLimit) {
        var created = XpsDocument.Create(); created.AddPage(); byte[] initial = created.ToBytes();
        var baseline = XpsDocument.Load(initial);
        int typesLength = baseline.GetPartBytes("[Content_Types].xml").Length;
        long expanded = baseline.PartNames.Sum(n => (long)baseline.GetPartBytes(n).Length);
        var limits = partLimit ? new XpsLoadOptions { Limits = { MaxPartBytes = typesLength } }
            : new XpsLoadOptions { Limits = { MaxExpandedBytes = expanded + 220 } };
        var doc = XpsDocument.Load(initial, limits); byte[] before = doc.ToBytes();
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => doc.AddDocument());
        Assert.Single(doc.Documents); Assert.Equal(before, doc.ToBytes());
    }

    [Fact]
    public void ResourceAdditionBudgetsGeneratedContentTypesAtomically() {
        var created = XpsDocument.Create(); created.AddPage(); byte[] initial = created.ToBytes();
        var baseline = XpsDocument.Load(initial);
        var doc = XpsDocument.Load(initial, new XpsLoadOptions { Limits = { MaxPartBytes = baseline.GetPartBytes("[Content_Types].xml").Length } });
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => doc.AddResource("new.bin", new byte[] { 1 }, "application/octet-stream"));
        Assert.DoesNotContain("new.bin", doc.PartNames); Assert.Equal(initial, doc.ToBytes());
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void ResourceEditsUseSpaceReleasedByCurrentPageMarkup(bool addition) {
        var created = XpsDocument.Create(); created.AddPage().AddPath("M0,0" + new string(' ', 4000) + "L1,1");
        created.AddResource("data.bin", new byte[] { 1 }, "application/octet-stream");
        byte[] initial = created.ToBytes(); var baseline = XpsDocument.Load(initial);
        long expanded = baseline.PartNames.Sum(n => (long)baseline.GetPartBytes(n).Length);
        var doc = XpsDocument.Load(initial, new XpsLoadOptions { Limits = { MaxExpandedBytes = expanded } });
        var markup = doc.Pages[0].GetMarkup(); markup.RemoveNodes(); doc.Pages[0].ReplaceMarkup(markup);
        if (addition) doc.AddResource("other.bin", new byte[100], "application/octet-stream");
        else doc.ReplaceResource("data.bin", new byte[100]);
        Assert.Single(XpsDocument.Load(doc.ToBytes(), new XpsLoadOptions { Limits = { MaxExpandedBytes = expanded } }).Pages);
    }

}
