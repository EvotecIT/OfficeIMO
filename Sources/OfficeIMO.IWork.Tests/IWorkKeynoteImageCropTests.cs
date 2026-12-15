using System.Buffers.Binary;
using OfficeIMO.Drawing;
using OfficeIMO.IWork.Internal;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Pdf;

namespace OfficeIMO.IWork.Tests;

public sealed class IWorkKeynoteImageCropTests {
    private static string Fixture => Path.Combine(AppContext.BaseDirectory, "Documents", "IWorkCorpus",
        "native-exports", "keynote-rectangle-mask-v16.0");

    [Fact]
    public void Native_rectangular_mask_retains_editable_picture_and_composed_pdf_appearance() {
        IWorkSourceDocument source = IWorkSourceDocument.Load(Fixture + ".key", IWorkDocumentKind.Keynote);
        IWorkKeynoteProjection projection = source.ReadKeynote();
        Assert.True(projection.HasEditableContent, string.Join(Environment.NewLine, projection.Diagnostics));
        using var result = source.ConvertToPowerPoint();
        result.Report.RequireCompleteEditableReconstruction();
        using var output = new MemoryStream();
        result.Value.Save(output);
        output.Position = 0;
        using var reopened = PowerPointDocument.Load(output);
        using var apple = PowerPointDocument.Load(Fixture + ".pptx");
        PowerPointImage actual = Assert.Single(Assert.Single(reopened.Slides).Images);
        PowerPointImage expected = Assert.Single(Assert.Single(apple.Slides).Images);
        Assert.Empty(reopened.ValidateDocument());
        Assert.Equal("Color quadrants", actual.AltText);
        Assert.Equal(expected.GetImageBytes(), actual.GetImageBytes());
        Assert.InRange(Math.Abs(actual.Left.ToEmus() - expected.Left.ToEmus()), 0, 1);
        Assert.InRange(Math.Abs(actual.Top.ToEmus() - expected.Top.ToEmus()), 0, 1);
        Assert.InRange(Math.Abs(actual.Width.ToEmus() - expected.Width.ToEmus()), 0, 1);
        Assert.InRange(Math.Abs(actual.Height.ToEmus() - expected.Height.ToEmus()), 0, 1);
        Assert.InRange(Math.Abs(actual.CropLeftRatio - expected.CropLeftRatio), 0, 0.00001001);
        Assert.InRange(Math.Abs(actual.CropTopRatio - expected.CropTopRatio), 0, 0.00001001);
        Assert.InRange(Math.Abs(actual.CropRightRatio - expected.CropRightRatio), 0, 0.00001001);
        Assert.InRange(Math.Abs(actual.CropBottomRatio - expected.CropBottomRatio), 0, 0.00001001);

        using var composedPdf = reopened.ToPdf(new PowerPointPdfExportOptions { LossPolicy = OfficeLossPolicy.Fail });
        OfficeRasterImage rendered = Render(composedPdf.ToBytes());
        OfficeRasterImage native = Render(File.ReadAllBytes(Fixture + ".pdf"));
        Assert.Equal((native.Width, native.Height), (rendered.Width, rendered.Height));
        foreach ((int x, int y) in new[] {
            (220, 150), (470, 150), (220, 330), (470, 330),
            (145, 200), (555, 200), (250, 90), (250, 400)
        }) {
            OfficeColor actualPixel = rendered.GetPixel(x, y);
            OfficeColor nativePixel = native.GetPixel(x, y);
            Assert.InRange(Math.Abs(actualPixel.R - nativePixel.R), 0, 3);
            Assert.InRange(Math.Abs(actualPixel.G - nativePixel.G), 0, 3);
            Assert.InRange(Math.Abs(actualPixel.B - nativePixel.B), 0, 3);
        }
    }

    [Fact]
    public void Nonrectangular_mask_keeps_its_image_omission_in_partial_conversion() {
        IWorkSourceDocument source = IWorkSourceDocument.Load(Fixture + ".key", IWorkDocumentKind.Keynote);
        IWorkArchiveRecord mask = Assert.Single(source.Records, record => record.IsPrimary && record.MessageType == 3006);
        byte[] payload = mask.GetPayload();
        // Change just the first line endpoint from (400, 0) to (400, 80).
        byte[] horizontalEdge = Convert.FromHexString("0802120a0d0000c8431500000000");
        int edgeOffset = payload.AsSpan().IndexOf(horizontalEdge);
        Assert.True(edgeOffset >= 0);
        BinaryPrimitives.WriteInt32LittleEndian(payload.AsSpan(edgeOffset + horizontalEdge.Length - sizeof(float)),
            BitConverter.SingleToInt32Bits(80));
        byte[] modifiedPackage = IWorkPreservationPackageWriter.Write(source,
            new Dictionary<IWorkArchiveRecord, byte[]> { [mask] = payload },
            new IWorkNativeSaveOptions { LossPolicy = OfficeLossPolicy.Report }, default).Bytes;

        using var result = IWorkSourceDocument.Load(modifiedPackage, IWorkDocumentKind.Keynote).ConvertToPowerPoint(
            new IWorkConversionOptions { KeepPartialEditableContent = true });
        Assert.True(result.Report.IsPartialEditableReconstruction);
        Assert.Empty(Assert.Single(result.Value.Slides).Images);
        IWorkSourceUnit omitted = Assert.Single(result.Report.SourceUnits, unit => unit.Kind == IWorkSourceUnitKind.Image);
        Assert.Equal(IWorkSourceUnitDisposition.Omitted, omitted.Disposition);
        Assert.Contains(result.Report.NativeDiagnostics, diagnostic =>
            diagnostic.Code == "IWORK_KEYNOTE_IMAGE_UNSUPPORTED" && diagnostic.RecordIdentifier == omitted.Identity.RecordIdentifier);
    }

    private static OfficeRasterImage Render(byte[] bytes) {
        using var pdf = PdfDocument.Load(bytes);
        return OfficeDrawingRasterRenderer.Render(pdf.Render.Drawing(1), background: OfficeColor.White);
    }
}
