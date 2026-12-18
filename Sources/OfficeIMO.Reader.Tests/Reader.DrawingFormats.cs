using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.Reader.OpenDocument;
using OfficeIMO.Reader.Visio;
using OfficeIMO.Visio;
using Xunit;

namespace OfficeIMO.Reader.Tests;

public class ReaderDrawingFormatTests {
    [Theory]
    [InlineData("odg")]
    [InlineData("fodg")]
    public void DrawingHandlerExtractsNestedTextAndEnforcesAggregateBudget(string extension) {
        OdgDocument drawing = OdgDocument.Create();
        OdgPage page = drawing.AddPage("Drawing");
        page.Shapes.AddTextBox(new OfficeRect(OfficeLength.Centimeters(1), OfficeLength.Centimeters(1), OfficeLength.Centimeters(4), OfficeLength.Centimeters(2)), "First");
        OdgShape group = page.Shapes.AddGroup();
        group.Children.AddRectangle(new OfficeRect(OfficeLength.Centimeters(1), OfficeLength.Centimeters(3), OfficeLength.Centimeters(4), OfficeLength.Centimeters(2))).Text = "Nested";
        byte[] image = OfficePngWriter.Encode(new OfficeRasterImage(2, 2, OfficeColor.Blue));
        group.Children.AddImage(image, new OfficeRect(OfficeLength.Centimeters(6), OfficeLength.Centimeters(3), OfficeLength.Centimeters(4), OfficeLength.Centimeters(2)), new OdfImageOptions { FileName = "caption.png" }).AddParagraph("Caption");
        using var stream = new MemoryStream();
        if (extension == "fodg") drawing.Save(stream, new OdfSaveOptions { Format = OdfFileFormat.FlatXml, LossPolicy = OfficeLossPolicy.Report }); else drawing.Save(stream);
        var reader = new OfficeDocumentReaderBuilder().AddOpenDocumentHandler().Build();
        ReaderChunk chunk = Assert.Single(reader.Enumerate(stream.ToArray(), "drawing." + extension));
        Assert.Equal("First" + Environment.NewLine + "Nested" + Environment.NewLine + "Caption", chunk.Text);
        Assert.Equal(1, chunk.Location.PageNumber);
        Assert.Contains(chunk.Warnings!, warning => warning.Contains("hidden layers"));
        // The page name and the two original labels fit; the image caption must also charge the budget.
        var bounded = new OfficeDocumentReaderBuilder().AddOpenDocumentHandler(new ReaderOpenDocumentOptions { MaxExtractedCharacters = 18 }).Build();
        var error = Assert.Throws<OfficeLimitExceededException>(() => bounded.Enumerate(stream.ToArray(), "drawing." + extension).ToArray());
        Assert.Equal("OpenDocument.MaxExtractedCharacters", error.LimitName);
        Assert.Equal(18, error.Limit);
    }

    [Theory]
    [InlineData("vdx", VisioPackageType.Drawing)]
    [InlineData("vtx", VisioPackageType.Template)]
    [InlineData("vsx", VisioPackageType.Stencil)]
    public void LegacyHandlerDispatchesFamiliesAndCarriesImportDiagnostics(string extension, VisioPackageType family) {
        VisioDocument drawing = VisioDocument.Create(new VisioCreateOptions { PackageType = family });
        if (family == VisioPackageType.Stencil) drawing.RegisterMaster("Box", VisioDocument.Create().AddPage().AddRectangle(OfficeLength.Inches(0), OfficeLength.Inches(0), OfficeLength.Inches(2), OfficeLength.Inches(1), "Reusable box", "1"));
        else drawing.AddPage("Workflow").AddRectangle(OfficeLength.Inches(0), OfficeLength.Inches(0), OfficeLength.Inches(2), OfficeLength.Inches(1), "Start workflow", "1");
        byte[] bytes = drawing.ToBytes(new VisioSaveOptions { Format = VisioFileFormat.Vdx, LossPolicy = OfficeLossPolicy.Report });
        var reader = new OfficeDocumentReaderBuilder().AddVisioHandler().Build();
        using var stream = new MemoryStream(bytes);
        OfficeDocumentReadResult result = reader.ReadDocument(stream, "workflow." + extension);
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == "VDX_MODEL_PROFILE");
        if (family != VisioPackageType.Stencil) {
            ReaderChunk chunk = Assert.Single(reader.Enumerate(bytes, "workflow." + extension));
            Assert.Contains("Start workflow", chunk.Text);
            Assert.Contains(chunk.Warnings!, warning => warning.Contains("existing Visio model"));
        }
        Assert.True(stream.CanRead);
    }
}
