using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.LegacyPpt;
using OfficeIMO.Tests.Pdf;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class PowerPointLegacyPptTests {
        [Theory]
        [InlineData("morph-transition", "ppt-write-transition")]
        [InlineData("hidden-slide-morph-transition", "ppt-write-transition")]
        [InlineData("shape-glow", "ppt-write-shape-style")]
        [InlineData("outline-arrowheads", "ppt-write-shape-style")]
        [InlineData("picture-glow", "ppt-write-shape-style")]
        public void BinarySaveReportsContentItCannotCarry(string content, string code) {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointAutoShape shape = slide.AddRectangle(OfficeLength.Points(10), OfficeLength.Points(10), OfficeLength.Points(100), OfficeLength.Points(50));
            shape.SetFill(OfficeColor.Parse("FF0000"));
            switch (content) {
                case "morph-transition":
                    slide.Transition = PowerPointSlideTransition.Morph;
                    break;
                case "hidden-slide-morph-transition":
                    slide.Hidden = true;
                    slide.Transition = PowerPointSlideTransition.Morph;
                    break;
                case "shape-glow":
                    shape.SetGlow(OfficeColor.Parse("4472C4"), OfficeLength.Points(4));
                    break;
                case "outline-arrowheads":
                    shape.SetLineEnds(OfficeLineMarkerKind.Triangle, OfficeLineMarkerKind.Triangle);
                    break;
                case "picture-glow":
                    slide.AddImage(new MemoryStream(PdfPngTestImages.CreateRgbPng(40, 10)), OfficeIMO.Drawing.OfficeImageFormat.Png)
                        .SetGlow(OfficeColor.Parse("00FF00"));
                    break;
            }

            byte[] untouched = { 1, 2, 3 };
            using var refused = new MemoryStream();
            refused.Write(untouched, 0, untouched.Length);
            OfficeConversionException refusal = Assert.Throws<OfficeConversionException>(() =>
                presentation.Save(refused, new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
            Assert.Single(refusal.Report.Diagnostics, diagnostic => diagnostic.Code == code);
            Assert.Equal(untouched, refused.ToArray());

            using var written = new MemoryStream();
            OfficeConversionReport report = presentation.Save(written,
                new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt, LossPolicy = OfficeLossPolicy.Report });
            Assert.Single(report.Diagnostics, diagnostic => diagnostic.Code == code);
            LegacyPptDocument saved = LegacyPptDocument.Load(written.ToArray());
            Assert.Single(saved.Slides);
        }
    }
}
