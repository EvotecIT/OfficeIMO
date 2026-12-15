using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Drawing;
using OfficeIMO.IWork.Internal;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Pdf;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace OfficeIMO.IWork.Tests;

public sealed class IWorkKeynoteInheritedLayoutTests {
    private static string Fixture => Path.Combine(AppContext.BaseDirectory, "Documents", "IWorkCorpus",
        "native-exports", "keynote-layout-inheritance-v16.0");

    [Fact]
    public void Keynote_retains_active_layout_branding_behind_local_objects_in_saved_PowerPoint_and_PDF() {
        IWorkSourceDocument source = IWorkSourceDocument.Load(Fixture + ".key", IWorkDocumentKind.Keynote);
        IWorkKeynoteProjection projection = source.ReadKeynote();
        Assert.True(projection.HasEditableContent, string.Join(Environment.NewLine, projection.Diagnostics));
        using var result = source.ConvertToPowerPoint();
        result.Report.RequireCompleteEditableReconstruction();
        using var output = new MemoryStream();
        result.Value.Save(output);
        output.Position = 0;
        using var reopened = PowerPointDocument.Load(output);
        Assert.Empty(reopened.ValidateDocument());

        using var apple = PresentationDocument.Open(Fixture + ".pptx", false);
        var presentation = apple.PresentationPart!;
        P.SlideId[] slideIds = presentation.Presentation!.SlideIdList!.Elements<P.SlideId>().ToArray();
        Assert.Equal(2, slideIds.Length);
        Assert.Equal(slideIds.Length, reopened.Slides.Count);
        for (int i = 0; i < slideIds.Length; i++) {
            PowerPointSlide slide = reopened.Slides[i];
            var originalSlide = (SlidePart)presentation.GetPartById(slideIds[i].RelationshipId!.Value!);
            SlideLayoutPart layout = originalSlide.SlideLayoutPart!;
            var layoutShapes = layout.SlideLayout!.CommonSlideData!.ShapeTree!;
            P.Shape expectedFooter = Assert.Single(layoutShapes.Elements<P.Shape>(), shape => shape.InnerText == "Layout footer");
            P.Picture expectedBrand = Assert.Single(layoutShapes.Elements<P.Picture>());
            P.Picture[] expectedLocal = originalSlide.Slide!.CommonSlideData!.ShapeTree!.Elements<P.Picture>().ToArray();

            var footer = Assert.IsType<PowerPointTextBox>(slide.Shapes[0]);
            Assert.Equal("Layout footer", footer.Text);
            A.Transform2D frame = expectedFooter.ShapeProperties!.Transform2D!;
            Assert.Equal(frame.Offset!.X!.Value, footer.Left.ToEmus());
            Assert.Equal(frame.Extents!.Cx!.Value, footer.Width.ToEmus());
            long expectedCenter = frame.Offset.Y!.Value + frame.Extents.Cy!.Value / 2;
            Assert.InRange(Math.Abs(footer.Top.ToEmus() + footer.Height.ToEmus() / 2 - expectedCenter), 0, 1);
            Assert.InRange(Math.Abs(footer.Height.ToPoints() - frame.Extents.Cy!.Value / 12700d), 0, 3);

            Assert.Equal(2 + expectedLocal.Length, slide.Shapes.Count);
            AssertPicture(expectedBrand, layout, Assert.IsType<PowerPointImage>(slide.Shapes[1]));
            for (int local = 0; local < expectedLocal.Length; local++)
                AssertPicture(expectedLocal[local], originalSlide, Assert.IsType<PowerPointImage>(slide.Shapes[local + 2]));
        }

        OfficeConversionReport report = null!;
        using var composed = reopened.ToPdf(new() { OnReport = r => report = r });
        Assert.DoesNotContain(report.Diagnostics, item =>
            item.LossKind is OfficeConversionLossKind.Omission or OfficeConversionLossKind.Failure);
        using var savedPdf = PdfDocument.Load(composed.ToBytes());
        using var applePdf = PdfDocument.Load(Fixture + ".pdf");
        Assert.Equal(2, savedPdf.Pages.Count);
        Assert.Equal(savedPdf.Pages.Count, applePdf.Pages.Count);
        for (int i = 0; i < savedPdf.Pages.Count; i++) {
            Assert.Contains("Layout footer", savedPdf.Pages[i].ExtractText());
            OfficeRasterImage actual = OfficeDrawingRasterRenderer.Render(savedPdf.Pages[i].ToDrawing(), background: OfficeColor.White);
            OfficeRasterImage native = OfficeDrawingRasterRenderer.Render(applePdf.Pages[i].ToDrawing(), background: OfficeColor.White);
            Assert.Equal((native.Width, native.Height), (actual.Width, actual.Height));
            AssertColor(OfficeColor.FromRgb(12, 120, 54), native.GetPixel(130, 130));
            AssertColor(i == 0 ? OfficeColor.FromRgb(12, 120, 54) : OfficeColor.FromRgb(112, 56, 200),
                native.GetPixel(260, 180));
            foreach ((int x, int y) in new[] { (130, 130), (260, 180), (352, 226), (96, 110) })
                AssertColor(native.GetPixel(x, y), actual.GetPixel(x, y));
        }
    }

    [Fact]
    public void Keynote_reports_unordered_layout_content_without_guessing_its_stacking() {
        IWorkSourceDocument source = IWorkSourceDocument.Load(Fixture + ".key", IWorkDocumentKind.Keynote);
        var layout = Assert.Single(source.Records, record => record.IsPrimary && record.Identifier == 2651742);
        byte[] payload = layout.GetPayload();
        // Retag the five references in field 42 as an unselected field of the same wire length.
        byte[] order = Convert.FromHexString("D2020508F4ECA101D2020508E3ECA101D2020508E8ECA101"
            + "D2020508E2F3A101D2020508BFF4A101");
        int offset = payload.AsSpan().IndexOf(order);
        Assert.True(offset >= 0);
        for (int reference = 0; reference < order.Length; reference += 8)
            payload[offset + reference] = 0xF2;
        byte[] modified = IWorkPreservationPackageWriter.Write(source,
            new Dictionary<IWorkArchiveRecord, byte[]> { [layout] = payload },
            new IWorkNativeSaveOptions { LossPolicy = OfficeLossPolicy.Report }, default).Bytes;

        using var result = IWorkSourceDocument.Load(modified, IWorkDocumentKind.Keynote).ConvertToPowerPoint(
            new IWorkConversionOptions { KeepPartialEditableContent = true });
        Assert.True(result.Report.IsPartialEditableReconstruction);
        Assert.Empty(result.Value.Slides[0].Shapes);
        Assert.IsType<PowerPointImage>(Assert.Single(result.Value.Slides[1].Shapes));
        IWorkDiagnostic diagnostic = Assert.Single(result.Report.NativeDiagnostics,
            item => item.Code == "IWORK_KEYNOTE_LAYOUT_DRAWABLE_UNSUPPORTED");
        Assert.Equal(layout.Identifier, diagnostic.RecordIdentifier);
        Assert.Equal(OfficeConversionLossKind.Omission, diagnostic.LossKind);
        Assert.Contains(result.Report.SourceDeclarationIssues, issue => issue.FieldPath == "42"
            && issue.Owner.RecordIdentifier == layout.Identifier);
    }

    private static void AssertPicture(P.Picture expected, OpenXmlPart owner, PowerPointImage actual) {
        A.Transform2D frame = expected.ShapeProperties!.Transform2D!;
        Assert.Equal(frame.Offset!.X!.Value, actual.Left.ToEmus());
        Assert.Equal(frame.Offset.Y!.Value, actual.Top.ToEmus());
        Assert.Equal(frame.Extents!.Cx!.Value, actual.Width.ToEmus());
        Assert.Equal(frame.Extents.Cy!.Value, actual.Height.ToEmus());
        using Stream data = owner.GetPartById(expected.BlipFill!.Blip!.Embed!.Value!).GetStream();
        using var buffer = new MemoryStream();
        data.CopyTo(buffer);
        Assert.Equal(buffer.ToArray(), actual.GetImageBytes());
    }

    private static void AssertColor(OfficeColor expected, OfficeColor actual) {
        Assert.InRange(Math.Abs(expected.R - actual.R), 0, 3);
        Assert.InRange(Math.Abs(expected.G - actual.G), 0, 3);
        Assert.InRange(Math.Abs(expected.B - actual.B), 0, 3);
    }
}
