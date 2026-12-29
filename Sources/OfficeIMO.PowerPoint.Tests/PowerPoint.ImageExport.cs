using System.Text;
using DocumentFormat.OpenXml.Presentation;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;

namespace OfficeIMO.Tests {
    public partial class PowerPointImageExportTests {
        [Fact]
        public void PowerPointDocument_BatchEncodingConsumesOneSharedByteBudget() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            presentation.AddSlide().AddTextBox("First slide");
            presentation.AddSlide().AddTextBox("Second slide");
            var baselineOptions = new PowerPointImageExportOptions {
                MaxDegreeOfParallelism = 1
            };
            IReadOnlyList<OfficeImageExportResult> baseline = presentation.ToImages(baselineOptions);
            long completeBatchBytes = baseline.Sum(image => image.Bytes.LongLength);
            long maximumBytes = baseline[0].Bytes.LongLength + 1L;

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
                presentation.ToImages(new PowerPointImageExportOptions {
                        MaxDegreeOfParallelism = 1,
                        MaxOutputBytes = maximumBytes
                    }));

            Assert.Equal(nameof(OfficeImageExportOptions.MaxOutputBytes), exception.LimitName);
            Assert.Equal(maximumBytes, exception.Limit);
            Assert.True(exception.Actual < completeBatchBytes);
        }

        [Fact]
        public void PowerPointSlide_DirectImageExportEnforcesRenderTimeout() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            PowerPointSlide slide = presentation.AddSlide();
            var options = new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Svg, RenderTimeout = TimeSpan.FromTicks(1) };

            Assert.Throws<OfficeImageExportTimeoutException>(() =>
                slide.ToImage(options));
        }

        [Fact]
        public void PowerPointSlide_ExportsSolidBackgroundToPngAndSvgThroughSharedDrawing() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(240),OfficeIMO.OfficeLength.Points(160));
            PowerPointSlide slide = presentation.AddSlide();
            slide.BackgroundColor = OfficeColor.Parse("112233");

            OfficeImageExportResult png = slide.ToImage(new PowerPointImageExportOptions { Scale = 2D, Content = PowerPointSlideImageContent.Background });
            OfficeImageExportResult svg = slide.ToImage(new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Svg, Content = PowerPointSlideImageContent.Background, Scale = 2D });

            Assert.Equal(OfficeImageExportFormat.Png, png.Format);
            Assert.Equal(640, png.Width);
            Assert.Equal(427, png.Height);
            Assert.Equal(640, svg.Width);
            Assert.Equal(427, svg.Height);
            Assert.True(OfficePngReader.TryDecode(png.Bytes, out OfficeRasterImage? image));
            Assert.Equal(640, image!.Width);
            Assert.Equal(427, image.Height);
            Assert.Equal(OfficeColor.FromRgb(17, 34, 51), image.GetPixel(8, 8));
            AssertNoUnexpectedDiagnostics(png.Diagnostics);

            string svgText = Encoding.UTF8.GetString(svg.Bytes);
            Assert.Contains("width=\"640px\"", svgText, StringComparison.Ordinal);
            Assert.Contains("#112233", svgText, StringComparison.OrdinalIgnoreCase);
            AssertNoUnexpectedDiagnostics(svg.Diagnostics);
        }

        [Fact]
        public void PowerPointSlide_SaveAsImageUsesEncodingAndContentOptions() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(240),OfficeIMO.OfficeLength.Points(160));
            PowerPointSlide slide = presentation.AddSlide();
            slide.BackgroundColor = OfficeColor.Parse("112233");
            slide.AddTextBox("Hidden by content option",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(140),global::OfficeIMO.OfficeLength.Points(24));

            using var output = new MemoryStream();
            OfficeConversionReport result = slide.SaveAsImage(output, new PowerPointImageExportOptions {
                Format = OfficeImageExportFormat.Svg, Content = PowerPointSlideImageContent.Background
            });

            Assert.Equal("Svg", result.Target);
            Assert.True(output.Length > 0);
            Assert.True(output.CanWrite);
            string svgText = Encoding.UTF8.GetString(output.ToArray());
            Assert.Contains("#112233", svgText, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("Hidden by content option", svgText, StringComparison.Ordinal);
            Assert.False(result.HasLoss);
        }

        [Fact]
        public void PowerPointSlide_ToImageUsesConfiguredFormatForBytes() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(160),OfficeIMO.OfficeLength.Points(90));
            PowerPointSlide slide = presentation.AddSlide();
            slide.BackgroundColor = OfficeColor.Parse("112233");

            byte[] png = slide.ToImage(new PowerPointImageExportOptions { Content = PowerPointSlideImageContent.Background }).Bytes;
            string svg = Encoding.UTF8.GetString(slide.ToImage(new PowerPointImageExportOptions {
                    Format = OfficeImageExportFormat.Svg, Content = PowerPointSlideImageContent.Background
                }).Bytes);

            Assert.Equal(new byte[] { 0x89, 0x50, 0x4E, 0x47 }, png.Take(4).ToArray());
            Assert.Contains("<svg", svg, StringComparison.Ordinal);
            Assert.Contains("#112233", svg, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void PowerPointSlide_FitWithinAndTypedContentOptionsApplyToRasterAndSvg() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(240),OfficeIMO.OfficeLength.Points(160));
            PowerPointSlide slide = presentation.AddSlide();
            slide.BackgroundColor = OfficeColor.Parse("112233");

            byte[] png = slide.ToImage(new PowerPointImageExportOptions {
                Scale = 4D, MaxOutputWidth = 300, MaxOutputHeight = 300,
                Content = PowerPointSlideImageContent.Visible & ~(PowerPointSlideImageContent.Pictures | PowerPointSlideImageContent.Charts)
            }).Bytes;
            byte[] svg = slide.ToImage(new PowerPointImageExportOptions {
                Format = OfficeImageExportFormat.Svg, Scale = 4D,
                MaxOutputWidth = 300, MaxOutputHeight = 300
            }).Bytes;

            Assert.True(OfficePngReader.TryDecode(png, out OfficeRasterImage? raster));
            Assert.Equal((300, 200), (raster!.Width, raster.Height));
            Assert.Contains("width=\"300px\"", Encoding.UTF8.GetString(svg), StringComparison.Ordinal);
            Assert.Contains("height=\"200px\"", Encoding.UTF8.GetString(svg), StringComparison.Ordinal);
        }

        [Theory]
        [InlineData(0)]
        [InlineData(null)]
        public void PowerPointSlide_GroupDepthOptionsAcceptZeroAndUnlimitedDepth(int? maximumDepth) {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            PowerPointSlide slide = presentation.AddSlide();

            byte[] result = slide.ToImage(new PowerPointImageExportOptions {
                Format = OfficeImageExportFormat.Svg, MaxGroupShapeDepth = maximumDepth
            }).Bytes;

            Assert.Contains("<svg", Encoding.UTF8.GetString(result), StringComparison.Ordinal);
        }

        [Fact]
        public void PowerPointDocument_SaveAsImagesIncludesHiddenSlidesOnRequest() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(180),OfficeIMO.OfficeLength.Points(100));

            PowerPointSlide visible = presentation.AddSlide();
            visible.BackgroundColor = OfficeColor.Parse("112233");

            PowerPointSlide hidden = presentation.AddSlide();
            hidden.Hidden = true;
            hidden.BackgroundColor = OfficeColor.Parse("445566");

            string folder = Path.Combine(Path.GetTempPath(), "officeimo-ppt-images-" + Guid.NewGuid().ToString("N"));
            try {
                OfficeConversionReport visibleResults = presentation.SaveAsImages(folder,
                    new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Svg });

                Assert.Equal(1, visibleResults.ItemsWritten);
                string visiblePath = Path.Combine(folder, "Slide 1.svg");
                Assert.True(File.Exists(visiblePath));
                string visibleSvg = File.ReadAllText(visiblePath);
                Assert.Contains("#112233", visibleSvg, StringComparison.OrdinalIgnoreCase);
                Assert.DoesNotContain("#445566", visibleSvg, StringComparison.OrdinalIgnoreCase);
                Assert.False(File.Exists(Path.Combine(folder, "Slide 2.svg")));

                string allFolder = Path.Combine(folder, "all");
                OfficeConversionReport allResults = presentation.SaveAsImages(allFolder,
                    new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Svg, Content = PowerPointSlideImageContent.Visible | PowerPointSlideImageContent.HiddenSlides });

                Assert.Equal(2, allResults.ItemsWritten);
                string hiddenPath = Path.Combine(allFolder, "Slide 2.svg");
                Assert.True(File.Exists(hiddenPath));
                Assert.Contains("#445566", File.ReadAllText(hiddenPath), StringComparison.OrdinalIgnoreCase);
            } finally {
                if (Directory.Exists(folder)) {
                    Directory.Delete(folder, recursive: true);
                }
            }
        }

        [Fact]
        public void PowerPointDocument_SaveAsImagesSelectsSlidesWithPageSelector() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(180),OfficeIMO.OfficeLength.Points(100));

            PowerPointSlide first = presentation.AddSlide();
            first.BackgroundColor = OfficeColor.Parse("112233");
            first.AddTextBox("First selected",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(120),global::OfficeIMO.OfficeLength.Points(24));

            PowerPointSlide hidden = presentation.AddSlide();
            hidden.Hidden = true;
            hidden.BackgroundColor = OfficeColor.Parse("445566");
            hidden.AddTextBox("Hidden selected",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(120),global::OfficeIMO.OfficeLength.Points(24));

            PowerPointSlide third = presentation.AddSlide();
            third.BackgroundColor = OfficeColor.Parse("778899");
            third.AddTextBox("Third selected",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(120),global::OfficeIMO.OfficeLength.Points(24));

            string folder = Path.Combine(Path.GetTempPath(), "officeimo-ppt-filtered-images-" + Guid.NewGuid().ToString("N"));
            try {
                OfficeConversionReport selectedResults = presentation.SaveAsImages(folder,
                    new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Svg, PageSelector = OfficePageSelector.Parse("1,3") });

                Assert.Equal(2, selectedResults.ItemsWritten);
                Assert.True(File.Exists(Path.Combine(folder, "Slide 1.svg")));
                Assert.False(File.Exists(Path.Combine(folder, "Slide 2.svg")));
                Assert.True(File.Exists(Path.Combine(folder, "Slide 3.svg")));
                Assert.Contains("#112233", File.ReadAllText(Path.Combine(folder, "Slide 1.svg")), StringComparison.OrdinalIgnoreCase);
                Assert.Contains("#778899", File.ReadAllText(Path.Combine(folder, "Slide 3.svg")), StringComparison.OrdinalIgnoreCase);

                string rangeFolder = Path.Combine(folder, "range");
                OfficeConversionReport rangeResults = presentation.SaveAsImages(rangeFolder,
                    new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Svg, PageSelector = OfficePageSelector.Parse("2-3") });

                Assert.Equal(2, rangeResults.ItemsWritten);
                Assert.Contains("#445566", File.ReadAllText(Path.Combine(rangeFolder, "Slide 2.svg")), StringComparison.OrdinalIgnoreCase);
            } finally {
                if (Directory.Exists(folder)) {
                    Directory.Delete(folder, recursive: true);
                }
            }
        }

        [Fact]
        public void PowerPointSlide_ExportsGradientBackgroundThroughDrawingGradient() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(120),OfficeIMO.OfficeLength.Points(80));
            PowerPointSlide slide = presentation.AddSlide();
            slide.BackgroundGradient(OfficeColor.Parse("112233"), OfficeColor.Parse("445566"), 45D);

            OfficeImageExportResult result = slide.ToImage(new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Svg, Content = PowerPointSlideImageContent.Background });
            string svgText = Encoding.UTF8.GetString(result.Bytes);

            Assert.Contains("<linearGradient", svgText, StringComparison.Ordinal);
            Assert.Contains("#112233", svgText, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("#445566", svgText, StringComparison.OrdinalIgnoreCase);
            AssertNoUnexpectedDiagnostics(result.Diagnostics);
        }

        [Fact]
        public void PowerPointSlide_SharedSnapshotStopsAtConfiguredGroupDepth() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointAutoShape first = slide.AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20));
            PowerPointAutoShape second = slide.AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(40), OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20));
            PowerPointAutoShape third = slide.AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(70), OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20));
            PowerPointGroupShape inner = slide.GroupShapes(new PowerPointShape[] { first, second }, "Inner");
            slide.GroupShapes(new PowerPointShape[] { inner, third }, "Outer");

            PowerPointSlideVisualInfo snapshot = slide.CreateVisualSnapshot(
                new PowerPointImageExportOptions { MaxGroupShapeDepth = 1 });

            Assert.Contains(snapshot.Diagnostics, diagnostic =>
                diagnostic.Message.Contains(nameof(PowerPointImageExportOptions.MaxGroupShapeDepth), StringComparison.Ordinal));
        }

        [Fact]
        public void PowerPointSlide_RendersRectangleAndTextBoxThroughSharedDrawing() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(160),OfficeIMO.OfficeLength.Points(100));
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointAutoShape rectangle = slide.AddRectangle(OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(60), OfficeIMO.OfficeLength.Points(30));
            rectangle.FillColor = OfficeColor.Parse("22AA66");
            rectangle.StrokeColor = OfficeColor.Parse("114433");
            rectangle.StrokeWidth = global::OfficeIMO.OfficeLength.Points(1D);

            PowerPointTextBox textBox = slide.AddTextBox("Shared renderer",global::OfficeIMO.OfficeLength.Points(24),global::OfficeIMO.OfficeLength.Points(54),global::OfficeIMO.OfficeLength.Points(150),global::OfficeIMO.OfficeLength.Points(36));
            textBox.FontSize = global::OfficeIMO.OfficeLength.Points(12);
            textBox.Color = OfficeColor.Parse("111111");

            OfficeImageExportResult result = slide.ToImage();
            PowerPointSlideVisualInfo snapshot = slide.CreateVisualSnapshot();

            AssertNoUnexpectedDiagnostics(result.Diagnostics);
            AssertNoUnexpectedDiagnostics(snapshot.Diagnostics);
            Assert.True(OfficePngReader.TryDecode(result.Bytes, out OfficeRasterImage? image));
            Assert.Equal(OfficeColor.FromRgb(34, 170, 102), image!.GetPixel(30, 30));
            Assert.Contains("Shared renderer", GetSnapshotPlainText(snapshot), StringComparison.Ordinal);
        }

        [Fact]
        public void PowerPointSlide_RendersPictureThroughSharedDrawingImageElement() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(160),OfficeIMO.OfficeLength.Points(100));
            PowerPointSlide slide = presentation.AddSlide();
            byte[] png = OfficePngWriter.Encode(new OfficeRasterImage(2, 2, OfficeColor.CornflowerBlue));
            slide.AddImage(new MemoryStream(png), global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(20));

            OfficeImageExportResult pngResult = slide.ToImage();
            OfficeImageExportResult svgResult = slide.ToImage(new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Svg });

            AssertNoUnexpectedDiagnostics(pngResult.Diagnostics);
            AssertNoUnexpectedDiagnostics(svgResult.Diagnostics);
            Assert.True(OfficePngReader.TryDecode(pngResult.Bytes, out OfficeRasterImage? image));
            Assert.Equal(OfficeColor.CornflowerBlue, image!.GetPixel(33, 33));

            string svgText = Encoding.UTF8.GetString(svgResult.Bytes);
            Assert.Equal(OfficeColor.CornflowerBlue, ReadSvgOutput(svgResult).GetPixel(33, 33));
        }

        [Fact]
        public void PowerPointSlide_BoundsEmbeddedPictureReads() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            PowerPointSlide slide = presentation.AddSlide();
            byte[] png = OfficePngWriter.Encode(new OfficeRasterImage(2, 2, OfficeColor.CornflowerBlue));
            slide.AddImage(new MemoryStream(png),
                global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(20),
                global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(20));

            OfficeImageExportResult result = slide.ToImage(new PowerPointImageExportOptions {
                MaxEmbeddedImageBytes = png.Length - 1,
                MaxTotalEmbeddedImageBytes = png.Length * 2L
            });

            Assert.True(OfficePngReader.TryDecode(result.Bytes, out OfficeRasterImage? image));
            Assert.Equal(0, CountPixelsNear(image!, OfficeColor.CornflowerBlue));
            Assert.Contains(result.Diagnostics, diagnostic =>
                diagnostic.LossKind == OfficeConversionLossKind.Omission);
        }

        [Fact]
        public void PowerPointSlide_BoundsAggregateEmbeddedPictureReads() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            PowerPointSlide slide = presentation.AddSlide();
            byte[] png = OfficePngWriter.Encode(new OfficeRasterImage(2, 2, OfficeColor.CornflowerBlue));
            slide.AddImage(new MemoryStream(png),
                global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(20),
                global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(20));
            slide.AddImage(new MemoryStream(OfficePngWriter.Encode(new OfficeRasterImage(2, 2, OfficeColor.Navy))),
                global::OfficeIMO.OfficeLength.Points(50), global::OfficeIMO.OfficeLength.Points(20),
                global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(20));

            OfficeImageExportResult result = slide.ToImage(new PowerPointImageExportOptions {
                MaxEmbeddedImageBytes = png.Length,
                MaxTotalEmbeddedImageBytes = png.Length
            });

            Assert.True(OfficePngReader.TryDecode(result.Bytes, out OfficeRasterImage? image));
            Assert.Equal(OfficeColor.CornflowerBlue, image!.GetPixel(33, 33));
            Assert.NotEqual(OfficeColor.Navy, image.GetPixel(73, 33));
            Assert.Contains(result.Diagnostics, diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Omission);
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void APictureOnEverySlideCountsOnceTowardsTheLimit(bool background) {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            byte[] png = OfficePngWriter.Encode(new OfficeRasterImage(2, 2, OfficeColor.CornflowerBlue));
            PowerPointSlide slide = presentation.AddSlide();
            if (background) slide.BackgroundImage(new MemoryStream(png));
            else slide.AddImage(new MemoryStream(png), OfficeLength.Points(20), OfficeLength.Points(20), OfficeLength.Points(20), OfficeLength.Points(20));
            presentation.DuplicateSlide(0);
            presentation.DuplicateSlide(0);
            using PowerPointDocument saved = PowerPointDocument.Load(new MemoryStream(presentation.ToBytes()));

            IReadOnlyList<OfficeImageExportResult> images = saved.ToImages(new PowerPointImageExportOptions { MaxTotalEmbeddedImageBytes = png.Length });

            Assert.Equal(3, images.Count);
            Assert.All(images, result => {
                Assert.DoesNotContain(result.Diagnostics, diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Omission);
                Assert.True(OfficePngReader.TryDecode(result.Bytes, out OfficeRasterImage? image));
                Assert.Equal(OfficeColor.CornflowerBlue, image!.GetPixel(33, 33));
            });
            var pdf = saved.SaveAsPdf(new MemoryStream(), new PowerPointPdfExportOptions { LossPolicy = OfficeLossPolicy.Report, MaxTotalEmbeddedImageBytes = png.Length });
            Assert.DoesNotContain(pdf.Diagnostics, diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Omission);
        }

        [Fact]
        public void PowerPointSlide_ChargesGroupedPicturesOnceAgainstAggregateBudget() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            PowerPointSlide slide = presentation.AddSlide();
            byte[] png = OfficePngWriter.Encode(new OfficeRasterImage(2, 2, OfficeColor.CornflowerBlue));
            PowerPointImage picture = slide.AddImage(new MemoryStream(png),
                global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(20),
                global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(20));
            PowerPointAutoShape anchor = slide.AddRectangle(OfficeIMO.OfficeLength.Points(50), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(12), OfficeIMO.OfficeLength.Points(12));
            slide.GroupShapes(new PowerPointShape[] { picture, anchor }, "Bounded picture group");

            OfficeImageExportResult result = slide.ToImage(new PowerPointImageExportOptions {
                MaxEmbeddedImageBytes = png.Length,
                MaxTotalEmbeddedImageBytes = png.Length
            });

            Assert.True(OfficePngReader.TryDecode(result.Bytes, out OfficeRasterImage? image));
            Assert.Equal(OfficeColor.CornflowerBlue, image!.GetPixel(33, 33));
            Assert.DoesNotContain(result.Diagnostics, diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Omission);
        }

        [Fact]
        public void PowerPointSlide_BoundsEmbeddedBackgroundImageReads() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            PowerPointSlide slide = presentation.AddSlide();
            byte[] png = OfficePngWriter.Encode(new OfficeRasterImage(2, 2, OfficeColor.CornflowerBlue));
            slide.BackgroundImage(new MemoryStream(png));

            OfficeImageExportResult result = slide.ToImage(new PowerPointImageExportOptions {
                MaxEmbeddedImageBytes = png.Length - 1,
                MaxTotalEmbeddedImageBytes = png.Length * 2L
            });

            Assert.True(OfficePngReader.TryDecode(result.Bytes, out OfficeRasterImage? image));
            Assert.Equal(0, CountPixelsNear(image!, OfficeColor.CornflowerBlue));
            Assert.Contains(result.Diagnostics, diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Omission);
        }

        [Fact]
        public void PowerPointSlide_RasterizesExistingSvgPictureWithoutAPlaceholder() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(160),OfficeIMO.OfficeLength.Points(100));
            PowerPointSlide slide = presentation.AddSlide();
            byte[] svg = Encoding.UTF8.GetBytes(
                "<svg xmlns=\"http://www.w3.org/2000/svg\" viewBox=\"0 0 10 10\">" +
                "<rect x=\"0\" y=\"0\" width=\"10\" height=\"10\" fill=\"#D7263D\"/>" +
                "</svg>");
            slide.AddImage(
                new MemoryStream(svg),
                global::OfficeIMO.OfficeLength.Points(20),
                global::OfficeIMO.OfficeLength.Points(20),
                global::OfficeIMO.OfficeLength.Points(40),
                global::OfficeIMO.OfficeLength.Points(30));

            OfficeImageExportResult result = slide.ToImage();

            Assert.DoesNotContain(
                result.Diagnostics,
                diagnostic => diagnostic.Code == OfficeImageExportDiagnosticCodes.SourceImageDecodeFallback);
            Assert.True(OfficePngReader.TryDecode(result.Bytes, out OfficeRasterImage? image));
            Assert.Equal(OfficeColor.FromRgb(0xD7, 0x26, 0x3D), image!.GetPixel(40, 35));
        }

        [Fact]
        public void PowerPointSlide_RendersImageBackgroundThroughSharedDrawingImageElement() {
            string imagePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".png");
            try {
                OfficeColor backgroundImageColor = OfficeColor.FromRgb(60, 179, 113);
                byte[] png = OfficePngWriter.Encode(new OfficeRasterImage(4, 4, backgroundImageColor));
                File.WriteAllBytes(imagePath, png);

                using var stream = new MemoryStream();
                using PowerPointDocument presentation = PowerPointDocument.Create(stream);
                presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(80),OfficeIMO.OfficeLength.Points(60));
                PowerPointSlide slide = presentation.AddSlide();
                slide.BackgroundImage(imagePath);

                OfficeImageExportResult result = slide.ToImage(new PowerPointImageExportOptions { Content = PowerPointSlideImageContent.Background });

                AssertNoUnexpectedDiagnostics(result.Diagnostics);
                Assert.True(OfficePngReader.TryDecode(result.Bytes, out OfficeRasterImage? image));
                Assert.Equal(backgroundImageColor, image!.GetPixel(5, 5));
            } finally {
                if (File.Exists(imagePath)) {
                    File.Delete(imagePath);
                }
            }
        }

        [Fact]
        public void PowerPointSlide_RendersTableCellsThroughSharedDrawing() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(180),OfficeIMO.OfficeLength.Points(120));
            PowerPointSlide slide = presentation.AddSlide();

            PowerPointTable table = slide.AddTable(2, 2, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Width = global::OfficeIMO.OfficeLength.Points(120), Height = global::OfficeIMO.OfficeLength.Points(50) });
            table.ColumnWidths(global::OfficeIMO.OfficeLength.Points(45),global::OfficeIMO.OfficeLength.Points(75));
            table.RowHeights(global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(30));
            table.Rotation = 5D;

            PowerPointTableCell header = table.GetCell(0, 0);
            header.Text = "Region";
            header.PaddingLeft = header.PaddingRight = OfficeLength.Points(3);
            header.FillColor = OfficeColor.Parse("22AA66");
            header.BorderColor = OfficeColor.Parse("114433");
            header.Color = OfficeColor.Parse("FFFFFF");
            header.Bold = true;
            header.FontSize = global::OfficeIMO.OfficeLength.Points(11);
            header.HorizontalAlignment = OfficeAlignment.Center;
            header.VerticalAlignment = OfficeTextVerticalAlignment.Center;

            PowerPointTableCell merged = table.GetCell(1, 0);
            merged.Text = "Shared table renderer";
            merged.PaddingLeft = merged.PaddingRight = OfficeLength.Points(3);
            merged.FontSize = global::OfficeIMO.OfficeLength.Points(10);
            merged.FillColor = OfficeColor.Parse("EAF7F0");
            merged.BorderColor = OfficeColor.Parse("114433");
            merged.Merge = (1, 2);
            table.GetCell(1, 1).Text = string.Empty;

            OfficeImageExportResult png = slide.ToImage();
            OfficeImageExportResult svg = slide.ToImage(new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Svg });
            PowerPointSlideVisualInfo snapshot = slide.CreateVisualSnapshot();

            AssertNoUnexpectedDiagnostics(png.Diagnostics, "table-cell-text-fit-approximation");
            AssertNoUnexpectedDiagnostics(svg.Diagnostics, "table-cell-text-fit-approximation");
            AssertNoUnexpectedDiagnostics(snapshot.Diagnostics, "table-cell-text-fit-approximation");
            Assert.Contains("Region", GetSnapshotPlainText(snapshot), StringComparison.Ordinal);
            Assert.Contains("Shared table renderer", GetSnapshotPlainText(snapshot), StringComparison.Ordinal);

            Assert.True(OfficePngReader.TryDecode(png.Bytes, out OfficeRasterImage? image));
            Assert.Equal(png.Width, image!.Width);
            Assert.Equal(png.Height, image.Height);

            string svgText = Encoding.UTF8.GetString(svg.Bytes);
            Assert.Contains("#22AA66", svgText, StringComparison.OrdinalIgnoreCase);
            Assert.True(CountPixelsNear(image, OfficeColor.FromRgb(34, 170, 102)) > 20);
        }

        [Fact]
        public void PowerPointSlide_ExportsListMarkersInNativeTextSpans() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(320),OfficeIMO.OfficeLength.Points(260));
            PowerPointSlide slide = presentation.AddSlide();

            PowerPointTextBox bullets = slide.AddTextBox(string.Empty,global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(280),global::OfficeIMO.OfficeLength.Points(220));
            bullets.SetBullets(new[] { "First bullet", "Second bullet" });
            bullets.AddNumberedList(new[] { "First number", "Second number" }, start: 3);
            bullets.AddList(new[] { "Nested bullet" }, level: 1);

            OfficeImageExportResult svg = slide.ToImage(new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Svg });
            OfficeImageExportResult png = slide.ToImage();
            PowerPointSlideVisualInfo snapshot = slide.CreateVisualSnapshot();

            AssertNoUnexpectedDiagnostics(svg.Diagnostics);
            AssertNoUnexpectedDiagnostics(png.Diagnostics);
            AssertNoUnexpectedDiagnostics(snapshot.Diagnostics);
            string text = GetSnapshotPlainText(snapshot);
            Assert.Contains("First bullet", text, StringComparison.Ordinal);
            Assert.Contains("Second bullet", text, StringComparison.Ordinal);
            Assert.Contains("3.", text, StringComparison.Ordinal);
            Assert.Contains("4.", text, StringComparison.Ordinal);
            Assert.Contains("Nested bullet", text, StringComparison.Ordinal);
            Assert.True(OfficePngReader.TryDecode(png.Bytes, out OfficeRasterImage? image));
            Assert.Equal(427, image!.Width);
            Assert.Equal(347, image.Height);

        }

        [Fact]
        public void PowerPointSlide_ExportsAutoNumberSchemesInNativeTextSpans() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(340),OfficeIMO.OfficeLength.Points(260));
            PowerPointSlide slide = presentation.AddSlide();

            PowerPointTextBox alpha = slide.AddTextBox(string.Empty,global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(300),global::OfficeIMO.OfficeLength.Points(90));
            alpha.AddNumberedList(
                new[] { "Alpha lower", "Alpha next" },
                PowerPointNumberingScheme.AlphaLowerCharacterPeriod,
                start: 2);

            PowerPointTextBox roman = slide.AddTextBox(string.Empty,global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(130),global::OfficeIMO.OfficeLength.Points(300),global::OfficeIMO.OfficeLength.Points(90));
            roman.AddNumberedList(
                new[] { "Roman upper", "Roman next" },
                PowerPointNumberingScheme.RomanUpperCharacterParenR,
                start: 4);

            OfficeImageExportResult svg = slide.ToImage(new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Svg });
            OfficeImageExportResult png = slide.ToImage();
            PowerPointSlideVisualInfo snapshot = slide.CreateVisualSnapshot();

            AssertNoUnexpectedDiagnostics(svg.Diagnostics);
            AssertNoUnexpectedDiagnostics(png.Diagnostics);
            AssertNoUnexpectedDiagnostics(snapshot.Diagnostics);
            string text = GetSnapshotPlainText(snapshot);
            Assert.Contains("b.", text, StringComparison.Ordinal);
            Assert.Contains("c.", text, StringComparison.Ordinal);
            Assert.Contains("IV)", text, StringComparison.Ordinal);
            Assert.Contains("V)", text, StringComparison.Ordinal);
            Assert.Contains("Roman next", text, StringComparison.Ordinal);
            Assert.True(OfficePngReader.TryDecode(png.Bytes, out OfficeRasterImage? image));
            Assert.Equal(454, image!.Width);
            Assert.Equal(347, image.Height);

        }

        [Fact]
        public void PowerPointSlide_KeepsLayoutOnlyPlaceholderTextInTheTemplate() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(240),OfficeIMO.OfficeLength.Points(160));

            int layoutIndex = presentation.GetLayoutIndex(PowerPointSlideLayoutType.TitleOnly);
            var bounds = new OfficeRect(
                global::OfficeIMO.OfficeLength.Points(20),                global::OfficeIMO.OfficeLength.Points(24),                global::OfficeIMO.OfficeLength.Points(180),                global::OfficeIMO.OfficeLength.Points(32));
            PowerPointTextBox layoutTitle = presentation.EnsureLayoutPlaceholderTextBox(0, layoutIndex, PowerPointPlaceholderType.Title, bounds: bounds);
            presentation.SetLayoutPlaceholderBounds(0, layoutIndex, PowerPointPlaceholderType.Title, bounds);
            layoutTitle.Text = "Inherited layout title";
            layoutTitle.FontSize = global::OfficeIMO.OfficeLength.Points(14);
            layoutTitle.Color = OfficeColor.Parse("1F4E79");

            PowerPointSlide slide = presentation.AddSlide(PowerPointSlideLayoutType.TitleOnly);

            OfficeImageExportResult result = slide.ToImage();
            PowerPointSlideVisualInfo snapshot = slide.CreateVisualSnapshot();

            Assert.Empty(slide.Shapes);
            AssertNoUnexpectedDiagnostics(result.Diagnostics);
            AssertNoUnexpectedDiagnostics(snapshot.Diagnostics);
            Assert.DoesNotContain("Inherited layout title", GetSnapshotPlainText(snapshot), StringComparison.Ordinal);
            Assert.True(OfficePngReader.TryDecode(result.Bytes, out OfficeRasterImage? image));
            Assert.Equal(320, image!.Width);
            Assert.Equal(214, image.Height);
        }

        [Fact]
        public void PowerPointSlide_SuppressesInheritedLayoutPlaceholderWhenSlidePlaceholderOverridesIt() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            presentation.ClearThemeTextDefaults();
            presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(240),OfficeIMO.OfficeLength.Points(160));

            int layoutIndex = presentation.GetLayoutIndex(PowerPointSlideLayoutType.TitleOnly);
            var bounds = new OfficeRect(
                global::OfficeIMO.OfficeLength.Points(20),                global::OfficeIMO.OfficeLength.Points(24),                global::OfficeIMO.OfficeLength.Points(180),                global::OfficeIMO.OfficeLength.Points(32));
            PowerPointTextBox layoutTitle = presentation.EnsureLayoutPlaceholderTextBox(0, layoutIndex, PowerPointPlaceholderType.Title, bounds: bounds);
            presentation.SetLayoutPlaceholderBounds(0, layoutIndex, PowerPointPlaceholderType.Title, bounds);
            layoutTitle.Text = "Inherited layout title";
            layoutTitle.Color = OfficeColor.Parse("C00000");

            PowerPointSlide slide = presentation.AddSlide(PowerPointSlideLayoutType.TitleOnly);
            PowerPointTextBox slideTitle = slide.AddTitle("Slide local title",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(24),global::OfficeIMO.OfficeLength.Points(180),global::OfficeIMO.OfficeLength.Points(32));
            // Keep this 32-point frame focused on placeholder suppression, not title overflow.
            slideTitle.FontSize = global::OfficeIMO.OfficeLength.Points(14);
            slideTitle.Color = OfficeColor.Parse("1F4E79");

            OfficeImageExportResult png = slide.ToImage();
            OfficeImageExportResult svg = slide.ToImage(new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Svg });
            PowerPointSlideVisualInfo snapshot = slide.CreateVisualSnapshot();

            Assert.Single(slide.Shapes);
            AssertNoUnexpectedDiagnostics(png.Diagnostics);
            AssertNoUnexpectedDiagnostics(svg.Diagnostics);
            AssertNoUnexpectedDiagnostics(snapshot.Diagnostics);
            Assert.Contains("Slide local title", GetSnapshotPlainText(snapshot), StringComparison.Ordinal);
            Assert.DoesNotContain("Inherited layout title", GetSnapshotPlainText(snapshot), StringComparison.Ordinal);
            Assert.True(OfficePngReader.TryDecode(png.Bytes, out OfficeRasterImage? image));
            Assert.Equal(320, image!.Width);
            Assert.Equal(214, image.Height);

            string svgText = Encoding.UTF8.GetString(svg.Bytes);
            Assert.Contains("Slide local title", GetSnapshotPlainText(snapshot), StringComparison.Ordinal);
            Assert.DoesNotContain("Inherited layout title", GetSnapshotPlainText(snapshot), StringComparison.Ordinal);
        }

        [Fact]
        public void PowerPointImageExportOptionsReuseSharedOfficeImageExportOptions() {
            PowerPointImageExportOptions options = new PowerPointImageExportOptions {
                Scale = 1.25D,
                BackgroundColor = OfficeColor.AliceBlue
            };

            Assert.IsAssignableFrom<OfficeImageExportOptions>(options);
            Assert.Equal(1.25D, options.Scale);
            Assert.Equal(OfficeColor.AliceBlue, options.BackgroundColor);

            PowerPointImageExportOptions presentationOptions = new PowerPointImageExportOptions {
                Scale = 1.5D,
                BackgroundColor = OfficeColor.White,
                Content = PowerPointSlideImageContent.All,
                PageSelector = OfficePageSelector.Parse("1,3")
            };

            Assert.IsAssignableFrom<OfficeImageExportOptions>(presentationOptions);
            Assert.Equal(1.5D, presentationOptions.Scale);
            Assert.Equal(OfficeColor.White, presentationOptions.BackgroundColor);
            PowerPointImageExportOptions copy = presentationOptions.Clone();
            Assert.Equal(PowerPointSlideImageContent.All, copy.Content);
            Assert.Equal(presentationOptions.PageSelector, copy.PageSelector);

            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            Assert.Throws<ArgumentOutOfRangeException>(() =>
                presentation.AddSlide().ToImage(new PowerPointImageExportOptions { Scale = 0D }));
            Assert.Throws<ArgumentOutOfRangeException>(() =>
                presentation.ToImages(new PowerPointImageExportOptions { MaxGroupShapeDepth = -1 }));
            Assert.Throws<ArgumentOutOfRangeException>(() =>
                presentation.ToImages(new PowerPointImageExportOptions { Content = (PowerPointSlideImageContent)1024 }));
            presentation.AddSlide();
            Assert.Throws<ArgumentOutOfRangeException>(() =>
                presentation.ToImages(new PowerPointImageExportOptions { PageSelector = OfficePageSelector.Parse("3") }));
        }

        [Fact]
        public void PresentationImageExportPropagatesAllSlideContentFilters() {
            string imagePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Images", "BackgroundImage.png");
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            PowerPointSlide slide = presentation.AddSlide();
            slide.AddImage(imagePath);
            PowerPointAutoShape shape = slide.AddRectangle(OfficeIMO.OfficeLength.Points(12), OfficeIMO.OfficeLength.Points(12), OfficeIMO.OfficeLength.Points(30), OfficeIMO.OfficeLength.Points(20), "Filtered shape");
            shape.FillColor = OfficeColor.Parse("ABCDEF");
            slide.AddTextBox("FILTERED TEXT",global::OfficeIMO.OfficeLength.Points(48),global::OfficeIMO.OfficeLength.Points(12),global::OfficeIMO.OfficeLength.Points(100),global::OfficeIMO.OfficeLength.Points(24));
            PowerPointTable table = slide.AddTable(1, 1, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(12), Top = global::OfficeIMO.OfficeLength.Points(44), Width = global::OfficeIMO.OfficeLength.Points(120), Height = global::OfficeIMO.OfficeLength.Points(30) });
            table.GetCell(0, 0).Text = "FILTERED TABLE";
            slide.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "FILTERED CATEGORY" }, new[] {
                    new OfficeSeries("FILTERED CHART", new[] { 42D })
                }), new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = global::OfficeIMO.OfficeLength.Points(150), Top = global::OfficeIMO.OfficeLength.Points(44), Width = global::OfficeIMO.OfficeLength.Points(120), Height = global::OfficeIMO.OfficeLength.Points(80) });

            OfficeImageExportResult result = Assert.Single(presentation.ToImages(new PowerPointImageExportOptions {
                    Format = OfficeImageExportFormat.Svg,
                    Content = PowerPointSlideImageContent.SmartArt
                }));
            string svg = Encoding.UTF8.GetString(result.Bytes);

            Assert.DoesNotContain("<image", svg, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("ABCDEF", svg, StringComparison.OrdinalIgnoreCase);
            // A blank render proves filtering even when SVG contains glyph outlines rather than text.
            OfficeImageExportResult png = Assert.Single(presentation.ToImages(new PowerPointImageExportOptions {
                    Content = PowerPointSlideImageContent.SmartArt,
                    BackgroundColor = OfficeColor.White
                }));
            Assert.True(OfficePngReader.TryDecode(png.Bytes, out OfficeRasterImage? image));
            Assert.Equal(image!.Width * image.Height, CountPixelsNear(image, OfficeColor.White));
        }

        private static int CountPixelsNear(OfficeRasterImage image, OfficeColor expected) {
            int count = 0;
            for (int y = 0; y < image.Height; y++) {
                for (int x = 0; x < image.Width; x++) {
                    OfficeColor actual = image.GetPixel(x, y);
                    if (Math.Abs(actual.R - expected.R) <= 8 &&
                        Math.Abs(actual.G - expected.G) <= 8 &&
                        Math.Abs(actual.B - expected.B) <= 8 &&
                        Math.Abs(actual.A - expected.A) <= 8) {
                        count++;
                    }
                }
            }

            return count;
        }

        private static byte[] CreateBmp24(int width, int height, IReadOnlyList<OfficeColor> pixels, bool topDown = false) {
            int rowStride = ((width * 24) + 31) / 32 * 4;
            int pixelOffset = 54;
            byte[] bytes = new byte[pixelOffset + (rowStride * height)];
            bytes[0] = (byte)'B';
            bytes[1] = (byte)'M';
            WriteInt32LittleEndian(bytes, 2, bytes.Length);
            WriteInt32LittleEndian(bytes, 10, pixelOffset);
            WriteInt32LittleEndian(bytes, 14, 40);
            WriteInt32LittleEndian(bytes, 18, width);
            WriteInt32LittleEndian(bytes, 22, topDown ? -height : height);
            WriteUInt16LittleEndian(bytes, 26, 1);
            WriteUInt16LittleEndian(bytes, 28, 24);

            for (int y = 0; y < height; y++) {
                int sourceY = topDown ? y : height - 1 - y;
                int rowOffset = pixelOffset + (y * rowStride);
                for (int x = 0; x < width; x++) {
                    OfficeColor color = pixels[(sourceY * width) + x];
                    int offset = rowOffset + (x * 3);
                    bytes[offset] = color.B;
                    bytes[offset + 1] = color.G;
                    bytes[offset + 2] = color.R;
                }
            }

            return bytes;
        }

        private static byte[] CreateBmp32(int width, int height, IReadOnlyList<OfficeColor> pixels) {
            int rowStride = width * 4;
            int pixelOffset = 54;
            byte[] bytes = new byte[pixelOffset + (rowStride * height)];
            bytes[0] = (byte)'B';
            bytes[1] = (byte)'M';
            WriteInt32LittleEndian(bytes, 2, bytes.Length);
            WriteInt32LittleEndian(bytes, 10, pixelOffset);
            WriteInt32LittleEndian(bytes, 14, 40);
            WriteInt32LittleEndian(bytes, 18, width);
            WriteInt32LittleEndian(bytes, 22, height);
            WriteUInt16LittleEndian(bytes, 26, 1);
            WriteUInt16LittleEndian(bytes, 28, 32);

            for (int y = 0; y < height; y++) {
                int sourceY = height - 1 - y;
                int rowOffset = pixelOffset + (y * rowStride);
                for (int x = 0; x < width; x++) {
                    OfficeColor color = pixels[(sourceY * width) + x];
                    int offset = rowOffset + (x * 4);
                    bytes[offset] = color.B;
                    bytes[offset + 1] = color.G;
                    bytes[offset + 2] = color.R;
                    bytes[offset + 3] = color.A;
                }
            }

            return bytes;
        }

        private static byte[] CreateSinglePixelGif() =>
            Convert.FromBase64String("R0lGODlhAQABAJAAAAAAAP///ywAAAAAAQABAAACAkwBADs=");

        private static void WriteInt32LittleEndian(byte[] bytes, int offset, int value) {
            bytes[offset] = (byte)value;
            bytes[offset + 1] = (byte)(value >> 8);
            bytes[offset + 2] = (byte)(value >> 16);
            bytes[offset + 3] = (byte)(value >> 24);
        }

        private static void WriteUInt16LittleEndian(byte[] bytes, int offset, int value) {
            bytes[offset] = (byte)value;
            bytes[offset + 1] = (byte)(value >> 8);
        }

        private static void AssertNoUnexpectedDiagnostics(
            IEnumerable<OfficeDiagnostic> diagnostics,
            params string[] expectedApproximationCodes) {
            // These tests qualify slide content and geometry, not host font cost or optional GSUB features.
            // Keep omissions, failures, and other approximations visible.
            OfficeDiagnostic[] unexpected = diagnostics.Where(diagnostic => {
                if ((diagnostic.Code == OfficeImageExportDiagnosticCodes.FontSubstituted || diagnostic.Code == "font-family-substitution")
                    && diagnostic.Severity == OfficeDiagnosticSeverity.Warning
                    && diagnostic.LossKind == OfficeConversionLossKind.Approximation) return false;
                if (diagnostic.Code == "font-embedding-cost"
                    && diagnostic.Severity == OfficeDiagnosticSeverity.Information
                    && diagnostic.LossKind == OfficeConversionLossKind.None) return false;
                if (diagnostic.Code == "unsupported-font-ligature-substitution"
                    && diagnostic.Location == "OfficeIMO.PowerPoint.Pdf"
                    && diagnostic.Severity == OfficeDiagnosticSeverity.Warning
                    && diagnostic.LossKind == OfficeConversionLossKind.Approximation) return false;
                return !(expectedApproximationCodes.Contains(diagnostic.Code)
                    && diagnostic.Severity == OfficeDiagnosticSeverity.Warning
                    && diagnostic.LossKind == OfficeConversionLossKind.Approximation);
            }).ToArray();
            Assert.Empty(unexpected);
        }
    }
}
