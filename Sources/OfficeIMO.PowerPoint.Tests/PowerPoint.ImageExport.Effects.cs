using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;

namespace OfficeIMO.Tests {
    public partial class PowerPointImageExportTests {
        [Fact]
        public void PowerPointSlide_ProjectsOuterShadowThroughSharedDrawingImageExport() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(120),OfficeIMO.OfficeLength.Points(90));
            PowerPointSlide slide = presentation.AddSlide();
            slide.BackgroundColor = OfficeColor.Parse("FFFFFF");

            PowerPointAutoShape shape = slide.AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(60), OfficeIMO.OfficeLength.Points(30));
            shape.FillColor = OfficeColor.Parse("E0F2FE");
            shape.OutlineColor = OfficeColor.Parse("0284C7");
            shape.Shadow(OfficeColor.Parse("000000"), distance: OfficeIMO.OfficeLength.Points(16), angleDegrees: 45, transparencyPercent: 0);

            OfficeImageExportResult svg = slide.ToImage(new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Svg, Scale = OnePixelPerPoint });
            // The 4 pt blur is a native SVG Gaussian with a 2 pt standard deviation. The SVG reader approximates
            // it with offset copies, so the shadow core reads back near black rather than exactly black.
            Assert.Contains("<feGaussianBlur stdDeviation=\"2\"", System.Text.Encoding.UTF8.GetString(svg.Bytes));
            OfficeRasterImage svgImage = ReadSvgOutput(svg);
            OfficeColor svgCore = svgImage.GetPixel(83, 53);
            Assert.True(svgCore.R < 32 && svgCore.R == svgCore.G && svgCore.G == svgCore.B, $"Expected a near-black shadow core, found {svgCore}.");
            Assert.True(ContainsVisibleNonWhitePixel(svgImage, 93, 35, 8, 14), "Expected the shadow halo in SVG output.");
            AssertNoUnexpectedDiagnostics(svg.Diagnostics);

            OfficeImageExportResult png = slide.ToImage(new PowerPointImageExportOptions { Scale = OnePixelPerPoint });
            Assert.True(OfficePngReader.TryDecode(png.Bytes, out OfficeRasterImage? image));
            // The sample lies inside the opaque shadow, beyond the foreground shape
            // and the blur transition. Test the halo separately outside its hard bounds.
            Assert.Equal(OfficeColor.FromRgb(0, 0, 0), image!.GetPixel(83, 53));
            Assert.True(ContainsVisibleNonWhitePixel(image!, 93, 35, 8, 14), "Expected blurred shadow halo pixels outside the hard shadow bounds.");
            AssertNoUnexpectedDiagnostics(png.Diagnostics);
        }

        [Fact]
        public void PowerPointSlide_ProjectsGlowThroughSharedDrawingImageExport() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(120),OfficeIMO.OfficeLength.Points(90));
            PowerPointSlide slide = presentation.AddSlide();
            slide.BackgroundColor = OfficeColor.Parse("FFFFFF");

            PowerPointAutoShape shape = slide.AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(32), OfficeIMO.OfficeLength.Points(24), OfficeIMO.OfficeLength.Points(48), OfficeIMO.OfficeLength.Points(28));
            shape.FillColor = OfficeColor.Parse("E0F2FE");
            shape.OutlineColor = OfficeColor.Parse("0284C7");
            shape.Glow(OfficeColor.Parse("FF00FF"), radius: OfficeIMO.OfficeLength.Points(6), transparencyPercent: 25);

            OfficeImageExportResult svg = slide.ToImage(new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Svg, Scale = OnePixelPerPoint });
            OfficeRasterImage svgImage = ReadSvgOutput(svg);
            Assert.True(ContainsMagentaGlowPixel(svgImage, 24, 16, 64, 44), "Expected the glow in SVG output.");
            AssertNoUnexpectedDiagnostics(svg.Diagnostics);

            OfficeImageExportResult png = slide.ToImage(new PowerPointImageExportOptions { Scale = OnePixelPerPoint });
            Assert.True(OfficePngReader.TryDecode(png.Bytes, out OfficeRasterImage? image));
            Assert.True(ContainsMagentaGlowPixel(image!, 24, 16, 64, 44));
            AssertNoUnexpectedDiagnostics(png.Diagnostics);
        }

        private static bool ContainsMagentaGlowPixel(OfficeRasterImage image, int left, int top, int width, int height) {
            int right = Math.Min(image.Width, left + width);
            int bottom = Math.Min(image.Height, top + height);
            for (int y = Math.Max(0, top); y < bottom; y++) {
                for (int x = Math.Max(0, left); x < right; x++) {
                    OfficeColor pixel = image.GetPixel(x, y);
                    if (pixel.R > 240 && pixel.B > 240 && pixel.G < 245) {
                        return true;
                    }
                }
            }

            return false;
        }

        private static bool ContainsVisibleNonWhitePixel(OfficeRasterImage image, int left, int top, int width, int height) {
            int right = Math.Min(image.Width, left + width);
            int bottom = Math.Min(image.Height, top + height);
            for (int y = Math.Max(0, top); y < bottom; y++) {
                for (int x = Math.Max(0, left); x < right; x++) {
                    OfficeColor pixel = image.GetPixel(x, y);
                    if (pixel.A > 0 && (pixel.R < 245 || pixel.G < 245 || pixel.B < 245)) {
                        return true;
                    }
                }
            }

            return false;
        }

    }
}
