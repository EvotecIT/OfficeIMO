using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.OpenXml;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Pdf;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;
using PdfCore = OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed partial class PowerPointInheritedLinkOwnerTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void InheritedShapeSlideLinksResolveAndEditTheirActualOwner(bool master) {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        PowerPointSlide first = presentation.AddSlide();
        PowerPointSlide second = presentation.AddSlide();
        PowerPointTextBox box = first.AddTextBox("Inherited shape",global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(240),global::OfficeIMO.OfficeLength.Points(60));
        box.PlaceholderType = null;
        PowerPointPartRef owner = Owner(first, master);
        AddFixtureLink(owner, OfficeOpcPartNames.GetRelativeTarget(owner.Name, second.PartRef.Name), external: false);
        AddFixtureLink(first.PartRef, "https://example.com/wrong-owner", external: true);
        string? boxName = box.Name;
        box.NonVisualDrawingElement(create: false).Append(PowerPointPackageFixture.ReadNode(
            new A.HyperlinkOnClick { Id = "inherited-link", Action = "ppaction://hlinksldjump" }));
        PowerPointPackageFixture.MoveShapeToPart(box, owner);
        using var saved = new MemoryStream(); presentation.Save(saved); saved.Position = 0;
        using var reopened = PowerPointDocument.Load(saved);
        PowerPointShape inherited = Assert.Single(reopened.Slides[0].GetInheritedShapesForExport(), shape => shape.Name == boxName);
        Assert.Equal("#slide-2", inherited.Hyperlink?.OriginalString);
        inherited.Hyperlink(reopened.Slides[1]);
        Assert.Equal("#slide-2", inherited.Hyperlink?.OriginalString);
        PdfCore.PdfDocumentInfo pdf = PdfCore.PdfInspector.Inspect(reopened.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Equal(2, pdf.LinkAnnotations.Count);
        Assert.All(pdf.LinkAnnotations, link => Assert.Equal("powerpoint-slide-2", link.DestinationName));
    }

    [Theory]
    [InlineData(false, "external")]
    [InlineData(true, "external")]
    [InlineData(false, "slide")]
    [InlineData(true, "slide")]
    [InlineData(false, "next")]
    [InlineData(true, "next")]
    public void InheritedTableCellLinksKeepRelationshipAndActiveSlideContexts(bool master, string kind) {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        PowerPointSlide first = presentation.AddSlide();
        PowerPointSlide second = presentation.AddSlide();
        PowerPointTable table = first.AddTable(1, 1, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Width = global::OfficeIMO.OfficeLength.Points(240), Height = global::OfficeIMO.OfficeLength.Points(60) });
        PowerPointTextRun run = table.GetCell(0, 0).AddText("Inherited link");
        PowerPointPartRef owner = Owner(first, master);
        if (kind == "external") AddFixtureLink(owner, "https://example.com/correct-owner", external: true);
        else if (kind == "slide") AddFixtureLink(owner, OfficeOpcPartNames.GetRelativeTarget(owner.Name, second.PartRef.Name), external: false);
        AddFixtureLink(first.PartRef, "https://example.com/wrong-owner", external: true);
        run.EditFixtureRunProperties(properties => properties.Append(new A.HyperlinkOnClick {
            Id = kind == "next" ? string.Empty : "inherited-link",
            Action = kind == "next" ? "ppaction://hlinkshowjump?jump=nextslide" : kind == "slide" ? "ppaction://hlinksldjump" : null
        }));
        PowerPointPackageFixture.MoveShapeToPart(table, owner);
        using var saved = new MemoryStream(); presentation.Save(saved); saved.Position = 0;
        using var reopened = PowerPointDocument.Load(saved);
        string expected = kind == "external" ? "https://example.com/correct-owner" : "#slide-2";
        PowerPointTable inherited = Assert.Single(reopened.Slides[0].GetInheritedShapesForExport().OfType<PowerPointTable>());
        Assert.Equal(expected, inherited.GetCell(0, 0).Paragraphs[0].Runs.Single(r => r.Text == "Inherited link").Hyperlink?.OriginalString);
        Assert.Equal(expected, inherited.Rows[0].Cells[0].Runs.Single(r => r.Text == "Inherited link").Hyperlink?.OriginalString);
        Assert.Equal(expected, inherited.Columns[0].GetCell(0).Runs.Single(r => r.Text == "Inherited link").Hyperlink?.OriginalString);
        var conversion = reopened.ConvertToPdfWithEvidence();
        PdfCore.PdfDocumentInfo pdf = PdfCore.PdfInspector.Inspect(conversion.ToBytes());
        Assert.Equal(kind == "next" ? 1 : 2, pdf.LinkAnnotations.Count);
        if (kind == "external") Assert.All(pdf.LinkAnnotations, link => Assert.Equal(expected, link.Uri));
        else Assert.All(pdf.LinkAnnotations, link => Assert.Equal("powerpoint-slide-2", link.DestinationName));
        if (kind == "next") Assert.Contains(conversion.Report.Diagnostics, diagnostic => diagnostic.Code == "internal-slide-target-omitted");
    }

    private static PowerPointPartRef Owner(PowerPointSlide slide, bool master) {
        PowerPointPartRef layout = PowerPointPackageFixture.LayoutPart(slide);
        return master ? PowerPointPackageFixture.MasterPart(layout) : layout;
    }

    private static void AddFixtureLink(PowerPointPartRef owner, string target, bool external) =>
        owner.Document!.EditablePackage!.AddRelationship(owner.Name, PowerPointPartRef.HyperlinkRelationshipType,
            target, external, id: "inherited-link");
}
