using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.OpenXml;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Pdf;
using DocumentFormat.OpenXml.Presentation;
using A = DocumentFormat.OpenXml.Drawing;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PowerPointMasterPlaceholderBoundsTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void LayoutPlaceholderPromptsAreNotContentAndConcreteSlidePlaceholdersStillRender(bool concrete) {
        using var deck = PowerPointDocument.Create();
        deck.SlideSize.Size(OfficeIMO.OfficeLength.Points(400),OfficeIMO.OfficeLength.Points(250));
        var slide = deck.AddSlide();
        PowerPointPartRef layoutPart = PowerPointPackageFixture.LayoutPart(slide);
        PlaceholderValues?[] types = { PlaceholderValues.DateAndTime, PlaceholderValues.Footer, PlaceholderValues.SlideNumber, null };
        for (int index = 0; index < types.Length; index++) {
            var prompt = slide.AddTextBox("TEMPLATE PROMPT " + index,global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20 + index * 40),global::OfficeIMO.OfficeLength.Points(300),global::OfficeIMO.OfficeLength.Points(30));
            SetPlaceholder(prompt, types[index], (uint)(10 + index));
            PowerPointPackageFixture.MoveShapeToPart(prompt, layoutPart);
            if (concrete) {
                var actual = slide.AddTextBox("ACTUAL FIELD " + index,global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20 + index * 40),global::OfficeIMO.OfficeLength.Points(300),global::OfficeIMO.OfficeLength.Points(30));
                SetPlaceholder(actual, types[index], (uint)(10 + index));
            }
        }
        var artwork = slide.AddTextBox("LAYOUT ARTWORK",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(180),global::OfficeIMO.OfficeLength.Points(300),global::OfficeIMO.OfficeLength.Points(30));
        artwork.PlaceholderType = null;
        PowerPointPackageFixture.MoveShapeToPart(artwork, layoutPart);

        using var saved = new MemoryStream();
        deck.Save(saved);
        saved.Position = 0;
        using var reopened = PowerPointDocument.Load(saved);
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(reopened.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        string text = pdf.GetPage(1).Text;
        Assert.DoesNotContain("TEMPLATE PROMPT", text, StringComparison.Ordinal);
        Assert.Contains("LAYOUT ARTWORK", text, StringComparison.Ordinal);
        for (int index = 0; index < types.Length; index++)
            Assert.Equal(concrete, text.Contains("ACTUAL FIELD " + index, StringComparison.Ordinal));
    }

    [Fact]
    public void TitleWithoutSlideOrLayoutTransformUsesMasterBoundsAfterReopen() {
        using var bytes = new MemoryStream();
        using (var deck = PowerPointDocument.Create()) {
            deck.SlideSize.Size(OfficeIMO.OfficeLength.Points(400),OfficeIMO.OfficeLength.Points(250));
            var slide = deck.AddSlide();
            var title = slide.AddTextBox("MASTER INHERITED TITLE",global::OfficeIMO.OfficeLength.Points(10),global::OfficeIMO.OfficeLength.Points(10),global::OfficeIMO.OfficeLength.Points(200),global::OfficeIMO.OfficeLength.Points(50));
            title.PlaceholderType = PowerPointPlaceholderType.Title;
            title.PlaceholderIndex = 0;
            title.FontFamily = "Helvetica";
            title.FontSize = global::OfficeIMO.OfficeLength.Points(18);
            const int p = OfficeXmlNamespaces.PresentationML, a = OfficeXmlNamespaces.DrawingML;
            title.XmlElement.Child(p, "spPr").Child(a, "xfrm").Remove();
            title.OwnerPartRef.MarkEdited();
            PowerPointPartRef layoutPart = PowerPointPackageFixture.LayoutPart(slide);
            var layout = PowerPointPackageFixture.ShapeTree(layoutPart);
            layout.RemoveChildren(p, "sp");
            Shape inherited = PowerPointPackageFixture.ReadShapeMarkup(title);
            layout.Append(PowerPointPackageFixture.ReadNode(inherited));
            layoutPart.MarkEdited();
            PowerPointPartRef masterPart = PowerPointPackageFixture.MasterPart(layoutPart);
            var master = PowerPointPackageFixture.ShapeTree(masterPart);
            foreach (var shape in master.Children(p, "sp").ToList()) {
                if (shape.Child(p, "nvSpPr").Child(p, "nvPr").Child(p, "ph").Attribute("type") == "title") shape.Remove();
            }
            inherited.ShapeProperties!.Transform2D = new A.Transform2D(
                new A.Offset { X = 254000, Y = 381000 }, new A.Extents { Cx = 3810000, Cy = 635000 });
            master.Append(PowerPointPackageFixture.ReadNode(inherited));
            masterPart.MarkEdited();
            deck.Save(bytes);
        }
        bytes.Position = 0;
        using var reopened = PowerPointDocument.Load(bytes);
        var conversion = reopened.ConvertToPdfWithEvidence();
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(conversion.ToBytes());
        Assert.Contains("MASTER INHERITED TITLE", pdf.GetPage(1).Text, StringComparison.Ordinal);
        Assert.DoesNotContain(conversion.Warnings, warning => warning.Code == "invalid-shape-bounds");
        Assert.InRange(pdf.GetPage(1).Letters.Min(letter => letter.StartBaseLine.X), 20D, 30D);
    }

    private static void SetPlaceholder(PowerPointTextBox box, PlaceholderValues? type, uint index) {
        const int p = OfficeXmlNamespaces.PresentationML;
        var properties = box.XmlElement.Child(p, "nvSpPr").Child(p, "nvPr");
        properties.Child(p, "ph").Remove();
        properties.Append(PowerPointPackageFixture.ReadNode(type.HasValue
            ? new PlaceholderShape { Type = type.Value, Index = index } : new PlaceholderShape()));
        box.OwnerPartRef.MarkEdited();
    }

}
