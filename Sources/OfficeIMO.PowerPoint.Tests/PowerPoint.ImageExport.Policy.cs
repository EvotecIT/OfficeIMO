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
            PowerPointTable table = slide.AddTable(1, 1, OfficeLength.Points(10), OfficeLength.Points(10), OfficeLength.Points(80), OfficeLength.Points(40));
            var row = table.TableNode.Child(OfficeXmlNamespaces.DrawingML, "tr");
            for (int index = 1; index <= 4096; index++) table.TableNode.Append(row.Clone());

            OfficeImageExportResult result = slide.ToImage(new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Svg });
            Assert.Contains(result.Diagnostics, diagnostic =>
                diagnostic.Code == PowerPointImageExportDiagnosticCodes.UnsupportedShape &&
                diagnostic.LossKind == OfficeConversionLossKind.Omission &&
                diagnostic.Message.Contains("4097 rows"));
            OfficeImageExportPolicyException exception = Assert.Throws<OfficeImageExportPolicyException>(() =>
                slide.ToImage(new PowerPointImageExportOptions {
                    Format = OfficeImageExportFormat.Svg,
                    Policy = new OfficeImageExportPolicy { RequireNoOmissions = true }
                }));
            Assert.Contains(exception.Diagnostics, diagnostic =>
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

            OfficeImageExportPolicyException exception = Assert.Throws<OfficeImageExportPolicyException>(() =>
                slide.ToImage(new PowerPointImageExportOptions {
                    Format = OfficeImageExportFormat.Svg,
                    MaxGroupShapeDepth = 0,
                    Policy = new OfficeImageExportPolicy { RequireNoOmissions = true }
                }));
            Assert.Contains(exception.Diagnostics, diagnostic =>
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
                    Content = PowerPointSlideImageContent.Shapes,
                    Policy = new OfficeImageExportPolicy { RequireNoOmissions = true }
                });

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
            slide.BackgroundImage(
                emptyImage,
                OfficeImageFormat.Png);

            OfficeImageExportPolicyException exception = Assert.Throws<OfficeImageExportPolicyException>(() =>
                slide.ToImage(new PowerPointImageExportOptions {
                        Format = OfficeImageExportFormat.Svg,
                        Policy = new OfficeImageExportPolicy { RequireNoOmissions = true }
                    }));

            Assert.Contains(
                exception.Diagnostics,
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

            OfficeImageExportPolicyException exception = Assert.Throws<OfficeImageExportPolicyException>(() =>
                slide.ToImage(new PowerPointImageExportOptions {
                        Format = OfficeImageExportFormat.Svg,
                        Policy = new OfficeImageExportPolicy { RequireNoOmissions = true }
                    }));

            Assert.Contains(
                exception.Diagnostics,
                diagnostic =>
                    diagnostic.Code == "unsupported-slide-background" &&
                    diagnostic.LossKind == OfficeConversionLossKind.Omission);
        }
    }
}
