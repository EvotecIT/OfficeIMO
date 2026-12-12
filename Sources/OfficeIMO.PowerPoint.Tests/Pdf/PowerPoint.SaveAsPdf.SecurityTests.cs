using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Pdf;
using Xunit;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Tests.Pdf;

public class PowerPointSaveAsPdfSecurityTests {
    [Fact]
    public void SaveAsPdf_PowerPointDocument_StopsAtConfiguredGroupDepth() {
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".pptx");
        try {
            using PowerPointDocument presentation = PowerPointDocument.Create(path);
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointTextBox textBox = slide.AddTextBox("Nested text",global::OfficeIMO.OfficeLength.Points(72),global::OfficeIMO.OfficeLength.Points(72),global::OfficeIMO.OfficeLength.Points(144),global::OfficeIMO.OfficeLength.Points(36));
            PowerPointTextBox secondTextBox = slide.AddTextBox("Nested sibling",global::OfficeIMO.OfficeLength.Points(72),global::OfficeIMO.OfficeLength.Points(120),global::OfficeIMO.OfficeLength.Points(144),global::OfficeIMO.OfficeLength.Points(36));
            slide.GroupShapes(new PowerPointShape[] { textBox, secondTextBox }, "Outer");

            var options = new PowerPointPdfExportOptions {
                MaxGroupShapeDepth = 0
            };

            PdfCore.PdfDocumentConversionResult result = presentation.ConvertToPdfWithEvidence(options);

            PdfCore.PdfConversionWarning warning = Assert.Single(result.Warnings, item => item.Code == "group-depth-limit");
            Assert.Equal("Slide 1", warning.Source);
            Assert.Contains("MaxGroupShapeDepth", warning.Message, StringComparison.Ordinal);
        } finally {
            if (File.Exists(path)) {
                File.Delete(path);
            }
        }
    }

    [Fact]
    public void SaveAsPdf_PowerPointGroupDepth_RejectsNegativeAndTreatsNullAsUnlimited() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        PowerPointSlide slide = presentation.AddSlide();
        PowerPointTextBox inner = slide.AddTextBox("Inner", global::OfficeIMO.OfficeLength.Points(72), global::OfficeIMO.OfficeLength.Points(72), global::OfficeIMO.OfficeLength.Points(144), global::OfficeIMO.OfficeLength.Points(36));
        PowerPointTextBox sibling = slide.AddTextBox("Sibling", global::OfficeIMO.OfficeLength.Points(72), global::OfficeIMO.OfficeLength.Points(120), global::OfficeIMO.OfficeLength.Points(144), global::OfficeIMO.OfficeLength.Points(36));
        slide.GroupShapes(new PowerPointShape[] { inner, sibling }, "Outer");

        var negative = new PowerPointPdfExportOptions { MaxGroupShapeDepth = -1 };
        Assert.Throws<ArgumentOutOfRangeException>(() => presentation.ConvertToPdfWithEvidence(negative));

        PdfCore.PdfDocumentConversionResult unlimited = presentation.ConvertToPdfWithEvidence(new PowerPointPdfExportOptions { MaxGroupShapeDepth = null });
        Assert.DoesNotContain(unlimited.Warnings, warning => warning.Code == "group-depth-limit");
    }

    [Fact]
    public void SaveAsPdf_PortableResourcePolicyLeavesTheCallersFontEmbeddingSwitchAlone() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.AddSlide().AddTextBox("Text", global::OfficeIMO.OfficeLength.Points(72), global::OfficeIMO.OfficeLength.Points(72), global::OfficeIMO.OfficeLength.Points(144), global::OfficeIMO.OfficeLength.Points(36));
        var options = new PowerPointPdfExportOptions { PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreatePortableDeterministic() } };

        presentation.ToPdf(options).Dispose();

        Assert.True(options.PdfOptions.EmbedDefaultFonts);
        Assert.False(PowerPointPdfConverterExtensions.CreatePdfOptions(presentation, PowerPointPdfExportOptions.CreateEffective(options)).EmbedDefaultFonts);
    }

    [Fact]
    public void SaveAsPdf_PowerPointHandouts_HonorZeroGroupDepth() {
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".pptx");
        try {
            using PowerPointDocument presentation = PowerPointDocument.Create(path);
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointTextBox textBox = slide.AddTextBox("Nested text",global::OfficeIMO.OfficeLength.Points(72),global::OfficeIMO.OfficeLength.Points(72),global::OfficeIMO.OfficeLength.Points(144),global::OfficeIMO.OfficeLength.Points(36));
            PowerPointTextBox secondTextBox = slide.AddTextBox("Nested sibling",global::OfficeIMO.OfficeLength.Points(72),global::OfficeIMO.OfficeLength.Points(120),global::OfficeIMO.OfficeLength.Points(144),global::OfficeIMO.OfficeLength.Points(36));
            slide.GroupShapes(new PowerPointShape[] { textBox, secondTextBox }, "Outer");

            PdfCore.PdfDocumentConversionResult result = presentation.ConvertToPdfWithEvidence(new PowerPointPdfExportOptions {
                PageLayout = PowerPointPdfPageLayout.Handouts,
                HandoutSlidesPerPage = 1,
                MaxGroupShapeDepth = 0
            });

            Assert.Contains(result.Warnings, warning =>
                warning.Message.Contains(nameof(PowerPointPdfExportOptions.MaxGroupShapeDepth), StringComparison.Ordinal));
        } finally {
            if (File.Exists(path)) {
                File.Delete(path);
            }
        }
    }
}
