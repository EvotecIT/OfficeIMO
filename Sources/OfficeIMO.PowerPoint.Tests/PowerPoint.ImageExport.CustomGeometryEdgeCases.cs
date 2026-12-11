using DocumentFormat.OpenXml.Presentation;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;

namespace OfficeIMO.Tests {
    public partial class PowerPointImageExportTests {

        [Fact]
        public void PowerPointSlide_ResolvesFixedThemeReferenceColors() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointAutoShape source = slide.AddRectangle(
                OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(80), OfficeIMO.OfficeLength.Points(40));
            Shape shape = PowerPointPackageFixture.ReadShapeMarkup(source);
            ShapeProperties properties = shape.ShapeProperties!;
            properties.RemoveAllChildren<A.SolidFill>();
            A.FormatScheme format = PowerPointPackageFixture.ReadFormatScheme(slide);
            format.FillStyleList!.ReplaceChild(new A.SolidFill(
                    new A.SchemeColor { Val = A.SchemeColorValues.PhColor }),
                format.FillStyleList.ChildElements[0]);
            format.LineStyleList!.ReplaceChild(new A.Outline(
                    new A.SolidFill(new A.SchemeColor {
                        Val = A.SchemeColorValues.PhColor
                    })) { Width = 25400 },
                format.LineStyleList.ChildElements[0]);
            shape.ShapeStyle = new ShapeStyle(
                new A.LineReference(new A.RgbColorModelHex {
                    Val = "445566"
                }) { Index = 1U },
                new A.FillReference(new A.RgbColorModelHex {
                    Val = "112233"
                }) { Index = 1U },
                new A.EffectReference { Index = 0U },
                new A.FontReference {
                    Index = A.FontCollectionIndexValues.Minor
                });

            PowerPointPackageFixture.WriteFormatScheme(slide, format);
            PowerPointPackageFixture.WriteShapeMarkup(source, shape);
            OfficeImageExportResult png = slide.ToImage();
            Assert.True(OfficePngReader.TryDecode(png.Bytes, out OfficeRasterImage? image));
            Assert.Equal(OfficeColor.FromRgb(17, 34, 51), image!.GetPixel(40, 40));
            string svg = System.Text.Encoding.UTF8.GetString(slide.ToImage(new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Svg }).Bytes);
            Assert.Contains("#445566", svg, StringComparison.OrdinalIgnoreCase);

        }

        [Fact]
        public void PowerPointSlide_RejectsCustomGeometryTransformOverflowBeforeMutation() {
            OfficeShape geometry = OfficeShape.Path(
                OfficePathCommand.MoveTo(0, 0),
                OfficePathCommand.LineTo(100, 0),
                OfficePathCommand.LineTo(100, 100),
                OfficePathCommand.Close());
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            const long MinimumCoordinate = -27273042329600L;
            const long MaximumCoordinate = 27273042316900L;

            Assert.Throws<ArgumentOutOfRangeException>(() =>
                slide.AddCustomGeometry(geometry,
                    OfficeIMO.OfficeLength.Emus(MinimumCoordinate - 1L), OfficeIMO.OfficeLength.Emus(0L), OfficeIMO.OfficeLength.Emus(100L), OfficeIMO.OfficeLength.Emus(100L)));
            Assert.Throws<ArgumentOutOfRangeException>(() =>
                slide.AddCustomGeometry(geometry,
                    OfficeIMO.OfficeLength.Emus(0L), OfficeIMO.OfficeLength.Emus(MaximumCoordinate + 1L), OfficeIMO.OfficeLength.Emus(100L), OfficeIMO.OfficeLength.Emus(100L)));
            Assert.Throws<ArgumentOutOfRangeException>(() =>
                slide.AddCustomGeometry(geometry,
                    OfficeIMO.OfficeLength.Emus(0L), OfficeIMO.OfficeLength.Emus(0L), OfficeIMO.OfficeLength.Emus(MaximumCoordinate + 1L), OfficeIMO.OfficeLength.Emus(100L)));
            Assert.Throws<ArgumentOutOfRangeException>(() =>
                slide.AddCustomGeometry(geometry,
                    OfficeIMO.OfficeLength.Emus(0L), OfficeIMO.OfficeLength.Emus(0L), OfficeIMO.OfficeLength.Emus(100L), OfficeIMO.OfficeLength.Emus(MaximumCoordinate + 1L)));
            Assert.Empty(slide.Shapes);
        }
    }
}
