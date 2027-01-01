using DocumentFormat.OpenXml.Presentation;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Pdf;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;

namespace OfficeIMO.Tests {
    public partial class PowerPointImageExportTests {
        [Fact]
        public void DashesOfALineWithoutStatedEndsAreAsLongAsInPowerPoint() {
            using var presentation = PowerPointDocument.Create();
            var line = presentation.AddSlide().AddLine(OfficeLength.Points(20), OfficeLength.Points(40), OfficeLength.Points(300), OfficeLength.Points(40));
            line.StrokeColor = OfficeColor.Parse("111111");
            line.StrokeWidth = OfficeLength.Points(4);
            line.StrokeDashStyle = OfficeStrokeDashStyle.Dash;

            OfficeShape paint = Assert.Single(PowerPointPackageFixture.DrawShape(line, 280, 0, new List<OfficeDiagnostic>()).Shapes).Shape;

            // Round ends would add the width of the line to each dash.
            Assert.Equal(OfficeStrokeLineCap.Butt, paint.StrokeLineCap);
            Assert.Equal(new[] { 16D, 12D }, paint.StrokeDashArray);
        }

        [Theory]
        [InlineData("Local")]
        [InlineData("Theme")]
        [InlineData("PresetOverride")]
        public void SavedCustomDashesUseStrokeWidthAndRespectLocalPresetOverrides(string source) {
            using var presentation = PowerPointDocument.Create();
            presentation.SlideSize.Size(OfficeLength.Points(320), OfficeLength.Points(180));
            var slide = presentation.AddSlide();
            var line = slide.AddLine(OfficeLength.Points(20), OfficeLength.Points(40), OfficeLength.Points(300), OfficeLength.Points(40));
            line.StrokeColor = OfficeColor.Parse("111111");
            line.StrokeWidth = OfficeLength.Points(2);
            var native = PowerPointPackageFixture.ReadShapeMarkup(line);
            var outline = native.ShapeProperties!.GetFirstChild<A.Outline>()!;
            outline.RemoveAllChildren<A.PresetDash>();
            var custom = new A.CustomDash(
                new A.DashStop { DashLength = 100000, SpaceLength = 300000 },
                new A.DashStop { DashLength = 200000, SpaceLength = 400000 });
            if (source == "Local") outline.Append(custom);
            else {
                A.FormatScheme format = PowerPointPackageFixture.ReadFormatScheme(slide);
                A.Outline themeLine = format.LineStyleList!.Elements<A.Outline>().First();
                themeLine.RemoveAllChildren<A.PresetDash>();
                themeLine.InsertAfter(custom, themeLine.GetFirstChild<A.SolidFill>());
                PowerPointPackageFixture.WriteFormatScheme(slide, format);
                native.ShapeStyle = new ShapeStyle(
                    new A.LineReference(new A.RgbColorModelHex { Val = "111111" }) { Index = 1 },
                    new A.FillReference(new A.RgbColorModelHex { Val = "111111" }) { Index = 0 },
                    new A.EffectReference(new A.RgbColorModelHex { Val = "111111" }) { Index = 0 },
                    new A.FontReference(new A.RgbColorModelHex { Val = "111111" }) { Index = A.FontCollectionIndexValues.Minor });
                if (source == "PresetOverride") outline.Append(new A.PresetDash { Val = A.PresetLineDashValues.Solid });
            }

            PowerPointPackageFixture.WriteShapeMarkup(line, native);
            using var saved = PowerPointDocument.Load(new MemoryStream(presentation.ToBytes()));
            Assert.Empty(saved.ValidateWithSchema());
            var savedLine = Assert.Single(saved.Slides[0].Shapes);
            var diagnostics = new List<OfficeDiagnostic>();
            OfficeShape paint = Assert.Single(PowerPointPackageFixture.DrawShape(savedLine, 280, 0, diagnostics).Shapes).Shape;
            Assert.Empty(diagnostics);
            if (source == "PresetOverride") Assert.Empty(paint.StrokeDashArray);
            else Assert.Equal(new[] { 2D, 6D, 4D, 8D }, paint.StrokeDashArray);

            string pdf = PdfOperatorSearchText.From(saved.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
            if (source == "PresetOverride") Assert.DoesNotContain("[2 6 4 8] 0 d", pdf, StringComparison.Ordinal);
            else Assert.Contains("[2 6 4 8] 0 d", pdf, StringComparison.Ordinal);
        }
    }
}
