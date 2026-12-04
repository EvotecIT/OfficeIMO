using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.LegacyPpt;
using Xunit;

namespace OfficeIMO.Tests {
    public class PowerPointLegacyPptInteropArtifactTests {
        private static readonly (string FileName, string Marker,
            PowerPointFileFormat Format)[] Variants = {
            ("libreoffice-ppt.ppt", "PPT", PowerPointFileFormat.Ppt),
            ("libreoffice-pot.pot", "POT", PowerPointFileFormat.Pot),
            ("libreoffice-pps.pps", "PPS", PowerPointFileFormat.Pps)
        };

        [Fact]
        [Trait("Category", "LegacyPptLibreOfficeArtifact")]
        public void EmitsRepresentativeBinaryPowerPointVariants() {
            string? requestedOutput = Environment.GetEnvironmentVariable(
                "OFFICEIMO_LEGACY_PPT_INTEROP_OUTPUT");
            bool keep = !string.IsNullOrWhiteSpace(requestedOutput);
            string output = keep
                ? Path.GetFullPath(requestedOutput!)
                : Path.Combine(Path.GetTempPath(), "OfficeIMO-LegacyPpt-Interop-"
                    + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(output);
            try {
                foreach ((string fileName, string marker,
                    PowerPointFileFormat format) in Variants) {
                    string path = Path.Combine(output, fileName);
                    WriteRepresentativePresentation(path, marker);

                    using LegacyPptLoadResult loaded = PowerPointDocument
                        .LoadLegacyPptWithReport(path);
                    loaded.EnsureNoImportErrors();
                    Assert.False(loaded.HasConversionLoss,
                        string.Join(Environment.NewLine, loaded.Diagnostics));
                    loaded.EnsureNoConversionLoss();
                    Assert.Equal(format, loaded.Document.SourceFormat);
                    AssertRepresentativeSemantics(loaded.Document, marker);
                }
            } finally {
                if (!keep && Directory.Exists(output)) {
                    Directory.Delete(output, recursive: true);
                }
            }
        }

        [Fact]
        [Trait("Category", "LegacyPptLibreOfficeReopen")]
        public void ReopensLibreOfficeResavedVariantsWithExpectedSemantics() {
            string? requestedInput = Environment.GetEnvironmentVariable(
                "OFFICEIMO_LEGACY_PPT_INTEROP_INPUT");
            if (string.IsNullOrWhiteSpace(requestedInput)) return;

            string input = Path.GetFullPath(requestedInput!);
            string[] files = Directory.GetFiles(input, "*.ppt",
                SearchOption.AllDirectories);
            Assert.Equal(Variants.Length, files.Length);

            foreach ((string fileName, string marker,
                PowerPointFileFormat _) in Variants) {
                string expectedName = Path.GetFileNameWithoutExtension(fileName)
                    + ".ppt";
                string path = Assert.Single(files, candidate =>
                    Path.GetFileName(candidate).Equals(expectedName,
                        StringComparison.OrdinalIgnoreCase));

                using LegacyPptLoadResult loaded = PowerPointDocument
                    .LoadLegacyPptWithReport(path);
                loaded.EnsureNoImportErrors();
                // LibreOffice adds legacy ruler fields that the importer preserves
                // without projecting, on paragraphs or, depending on how it reads the
                // embedded theme package, on the master text styles. Keep that
                // approximation visible while requiring every authored semantic below
                // and rejecting any other conversion loss.
                Assert.All(loaded.Diagnostics.Where(diagnostic =>
                    diagnostic.LossKind != OfficeConversionLossKind.None), diagnostic => {
                    Assert.Contains(diagnostic.Code, new[] {
                        "ppt-text-paragraph-partial", "ppt-text-master-style-partial" });
                    Assert.Equal(OfficeConversionLossKind.Approximation, diagnostic.LossKind);
                });
                AssertRepresentativeSemantics(loaded.Document, marker);
            }
        }

        private static void WriteRepresentativePresentation(string path,
            string marker) {
            byte[] image = OfficePngWriter.Encode(new OfficeRasterImage(
                24, 16, OfficeColor.FromRgb(37, 99, 235)));
            using PowerPointDocument presentation =
                PowerPointDocument.Create(path);
            presentation.SlideSize.SetPreset(
                PowerPointSlideSizePreset.Screen16x9);

            PowerPointSlide first = presentation.AddSlide(PowerPointSlideLayoutType.Blank);
            first.AddTextBox("Binary interoperability " + marker,
                OfficeIMO.OfficeLength.Points(30), OfficeIMO.OfficeLength.Points(30),
                OfficeIMO.OfficeLength.Points(600), OfficeIMO.OfficeLength.Points(70));
            first.AddTextBox("OfficeIMO generated " + marker,                global::OfficeIMO.OfficeLength.Emus(800000),global::OfficeIMO.OfficeLength.Emus(1700000),global::OfficeIMO.OfficeLength.Emus(4200000),global::OfficeIMO.OfficeLength.Emus(700000));
            first.AddRectangle(OfficeIMO.OfficeLength.Emus(800000), OfficeIMO.OfficeLength.Emus(2800000), OfficeIMO.OfficeLength.Emus(2200000), OfficeIMO.OfficeLength.Emus(900000),
                    "Interop rectangle")
                .Fill(OfficeColor.Parse("D9EAF7"))
                .Stroke(OfficeColor.Parse("2563EB"), global::OfficeIMO.OfficeLength.Points(1.5D));
            using (var stream = new MemoryStream(image, writable: false)) {
                PowerPointImage picture = first.AddImage(stream, OfficeImageFormat.Png,
                    new PowerPointLayoutBox(OfficeLength.Points(280), OfficeLength.Points(210), OfficeLength.Points(240), OfficeLength.Points(90)));
                picture.Bounds = new PowerPointLayoutBox(OfficeLength.Points(280), OfficeLength.Points(210), OfficeLength.Points(240), OfficeLength.Points(90));
            }
            first.Notes.Text = "LibreOffice round-trip notes " + marker;
            first.Transition = PowerPointSlideTransition.Fade;

            PowerPointSlide second = presentation.AddSlide(PowerPointSlideLayoutType.Blank);
            second.AddTextBox("Second slide " + marker,                global::OfficeIMO.OfficeLength.Emus(900000),global::OfficeIMO.OfficeLength.Emus(900000),global::OfficeIMO.OfficeLength.Emus(4200000),global::OfficeIMO.OfficeLength.Emus(800000));
            PowerPointTable table = second.AddTable(2,2,                global::OfficeIMO.OfficeLength.Emus(900000),global::OfficeIMO.OfficeLength.Emus(2200000),global::OfficeIMO.OfficeLength.Emus(5000000),global::OfficeIMO.OfficeLength.Emus(1500000));
            table.HeaderRow = true;
            table.GetCell(0, 0).Text = "Region";
            table.GetCell(0, 1).Text = "Revenue";
            table.GetCell(1, 0).Text = marker;
            table.GetCell(1, 1).Text = "120";
            table.SetCellBorders(PowerPointTableCellBorders.All, OfficeColor.Parse("2563EB"),
                width: global::OfficeIMO.OfficeLength.Points(1.25D));
            presentation.Save();
        }

        private static string ReadAllText(PowerPointDocument presentation) =>
            string.Join("\n", presentation.Slides.SelectMany(slide =>
                slide.TextBoxes).Select(textBox => textBox.Text));

        private static void AssertRepresentativeSemantics(
            PowerPointDocument presentation, string marker) {
            Assert.Equal(2, presentation.Slides.Count);
            Assert.InRange(presentation.SlideSize.AspectRatio, 1.77D, 1.79D);
            string text = ReadAllText(presentation);
            Assert.Contains("Binary interoperability " + marker, text);
            Assert.Contains("Second slide " + marker, text);
            PowerPointTable table = Assert.Single(
                presentation.Slides[1].Tables);
            Assert.Equal("Region", table.GetCell(0, 0).Text);
            Assert.Equal("Revenue", table.GetCell(0, 1).Text);
            Assert.Equal(marker, table.GetCell(1, 0).Text);
            Assert.Equal("120", table.GetCell(1, 1).Text);
            Assert.Contains(marker,
                presentation.Slides[0].GetSpeakerNotesText());
            Assert.True(presentation.Slides.Sum(slide =>
                slide.Images.Count()) >= 1);
            PowerPointImage picture = Assert.Single(presentation.Slides[0].Images);
            Assert.InRange(picture.Left.ToPoints(), 279.9, 280.1);
            Assert.InRange(picture.Top.ToPoints(), 209.9, 210.1);
            Assert.InRange(picture.Width.ToPoints(), 239.9, 240.1);
            Assert.InRange(picture.Height.ToPoints(), 89.9, 90.1);
            PowerPointAutoShape rectangle = Assert.Single(
                presentation.Slides[0].Shapes.OfType<PowerPointAutoShape>());
            Assert.Equal(OfficeColor.Parse("D9EAF7"), rectangle.FillColor);
            Assert.Equal(OfficeColor.Parse("2563EB"), rectangle.OutlineColor);
            Assert.Equal(PowerPointSlideTransition.Fade,
                presentation.Slides[0].Transition);
            var errors = presentation.ValidateWithSchema();
            Assert.True(errors.Count == 0, string.Join(Environment.NewLine,
                errors.Select(error => error.PartUri + ": " + error.Description)));
        }
    }
}
