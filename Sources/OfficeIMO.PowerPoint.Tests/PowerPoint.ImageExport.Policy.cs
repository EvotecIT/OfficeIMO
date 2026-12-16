using DocumentFormat.OpenXml.Presentation;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;

namespace OfficeIMO.Tests {
    public partial class PowerPointImageExportTests {
        [Fact]
        public void PowerPointSlide_ReportsOversizedTableAndEnforcesStrictOmissionPolicy() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointTable table = slide.AddTable(1, 1, new PowerPointTableOptions { Left = OfficeLength.Points(10), Top = OfficeLength.Points(10), Width = OfficeLength.Points(80), Height = OfficeLength.Points(40) });
            var row = table.TableNode.Child(OfficeXmlNamespaces.DrawingML, "tr");
            for (int index = 1; index <= 4096; index++) table.TableNode.Append(row.Clone());

            OfficeImageExportResult result = slide.ToImage(new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Svg });
            Assert.Contains(result.Diagnostics, diagnostic =>
                diagnostic.Code == PowerPointImageExportDiagnosticCodes.UnsupportedShape &&
                diagnostic.LossKind == OfficeConversionLossKind.Omission &&
                diagnostic.Message.Contains("4097 rows"));
            OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() =>
                slide.ToImage(new PowerPointImageExportOptions {
                    Format = OfficeImageExportFormat.Svg,
                    LossPolicy = OfficeLossPolicy.Fail
                }));
            Assert.Contains(exception.Report.Diagnostics, diagnostic =>
                diagnostic.Code == PowerPointImageExportDiagnosticCodes.UnsupportedShape &&
                diagnostic.LossKind == OfficeConversionLossKind.Omission &&
                diagnostic.Message.Contains("4097 rows"));
        }

        [Fact]
        public void PowerPointSlide_StrictOmissionPolicyRejectsSkippedGroupContent() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointAutoShape first = slide.AddRectangle(OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20));
            PowerPointAutoShape second = slide.AddRectangle(OfficeIMO.OfficeLength.Points(40), OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20));
            slide.GroupShapes(new PowerPointShape[] { first, second }, "Omitted group");

            OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() =>
                slide.ToImage(new PowerPointImageExportOptions {
                    Format = OfficeImageExportFormat.Svg,
                    MaxGroupShapeDepth = 0,
                    LossPolicy = OfficeLossPolicy.Fail
                }));
            Assert.Contains(exception.Report.Diagnostics, diagnostic =>
                diagnostic.Code == "group-depth-limit" && diagnostic.LossKind == OfficeConversionLossKind.Omission);
        }

        [Fact]
        public void PowerPointSlide_StrictOmissionPolicyAllowsSmallCapsApproximation() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(160),OfficeIMO.OfficeLength.Points(90));
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointTextBox textBox = slide.AddTextBox("Keep this text",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(120),global::OfficeIMO.OfficeLength.Points(50));
            textBox.Paragraphs[0].Runs[0].Capitalization = PowerPointCapitalization.SmallCaps;

            OfficeImageExportResult result = slide.ToImage(new PowerPointImageExportOptions {
                    Format = OfficeImageExportFormat.Svg,
                    Content = PowerPointSlideImageContent.Shapes
                });

            Assert.DoesNotContain(result.Diagnostics, diagnostic =>
                diagnostic.LossKind is OfficeConversionLossKind.Omission or OfficeConversionLossKind.Failure);

            Assert.Contains(
                result.Diagnostics,
                diagnostic =>
                    diagnostic.Code == PowerPointImageExportDiagnosticCodes.SmallCapsApproximated &&
                    diagnostic.LossKind == OfficeConversionLossKind.Approximation);
        }

        [Fact]
        public void PowerPointSlide_StrictOmissionPolicyRejectsUnreadableBackgroundImage() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(160),OfficeIMO.OfficeLength.Points(90));
            PowerPointSlide slide = presentation.AddSlide();
            using var emptyImage = new MemoryStream();
            slide.SetBackgroundImageFromStream(
                emptyImage,
                OfficeImageFormat.Png);

            OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() =>
                slide.ToImage(new PowerPointImageExportOptions {
                        Format = OfficeImageExportFormat.Svg,
                        LossPolicy = OfficeLossPolicy.Fail
                    }));

            Assert.Contains(
                exception.Report.Diagnostics,
                diagnostic =>
                    diagnostic.Code == PowerPointImageExportDiagnosticCodes.InvalidSlideBackgroundImage &&
                    diagnostic.LossKind == OfficeConversionLossKind.Omission);
        }

        [Fact]
        public void PowerPointSlide_StrictOmissionPolicyRejectsUnsupportedBackgroundFill() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(160),OfficeIMO.OfficeLength.Points(90));
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointPackageFixture.SetBackground(slide.PartRef, new Background(
                new BackgroundProperties(
                    new A.GradientFill(
                        new A.PathGradientFill { Path = A.PathShadeValues.Shape }))));

            OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() =>
                slide.ToImage(new PowerPointImageExportOptions {
                        Format = OfficeImageExportFormat.Svg,
                        LossPolicy = OfficeLossPolicy.Fail
                    }));

            Assert.Contains(
                exception.Report.Diagnostics,
                diagnostic =>
                    diagnostic.Code == "unsupported-slide-background" &&
                    diagnostic.LossKind == OfficeConversionLossKind.Omission);
        }
    }
}
