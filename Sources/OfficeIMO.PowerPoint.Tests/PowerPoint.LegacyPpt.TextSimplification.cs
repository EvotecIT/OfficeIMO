using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.LegacyPpt;
using OfficeIMO.PowerPoint.LegacyPpt.Model;
using OfficeIMO.PowerPoint.OpenXml;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace OfficeIMO.Tests {
    public partial class PowerPointLegacyPptTests {
        [Fact]
        public void BinarySaveAcceptsRunPropertiesThatOnlyStateDefaults() {
            using PowerPointDocument presentation = CreatePresentationWithText(new P.TextBody(
                new A.BodyProperties { RightToLeftColumns = false, Rotation = 0, ColumnCount = 1 },
                new A.ListStyle(),
                new A.Paragraph(
                    new A.ParagraphProperties { RightMargin = 0 },
                    new A.Run(
                        new A.RunProperties(
                            new A.EffectList(),
                            new A.LatinFont { Typeface = "Georgia", Panose = "02040502050405020303", PitchFamily = 18, CharacterSet = 0 },
                            new A.ComplexScriptFont { Typeface = "+mn-cs" }) {
                            FontSize = 2400, Bold = true, Strike = A.TextStrikeValues.NoStrike,
                            Capital = A.TextCapsValues.None, Spacing = 0, Kerning = 1200, NormalizeHeight = false
                        },
                        new A.Text("Default text")))));

            LegacyPptTextBody body = SaveTextAsPpt(presentation, OfficeLossPolicy.Fail, out OfficeConversionReport report);

            Assert.Empty(report.Diagnostics);
            Assert.Equal("Default text", body.Text);
            LegacyPptCharacterRun run = body.CharacterRuns[0];
            Assert.True(run.Bold == true);
            Assert.Equal((short)24, run.FontSizePoints);
            Assert.Equal("Georgia", run.Typeface);
        }

        [Fact]
        public void BinarySaveKeepsClosestTextFormattingAndReportsTheRest() {
            using PowerPointDocument presentation = CreatePresentationWithText(new P.TextBody(
                new A.BodyProperties(),
                new A.ListStyle(new A.Level1ParagraphProperties(new A.DefaultRunProperties { Italic = true })),
                new A.Paragraph(new A.Run(
                    new A.RunProperties { FontSize = 1050, Bold = true, Spacing = 300, Underline = A.TextUnderlineValues.Wavy },
                    new A.Text("Spaced")))));

            using var refused = new MemoryStream();
            Assert.Throws<OfficeConversionException>(() => presentation.Save(refused,
                new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
            LegacyPptTextBody body = SaveTextAsPpt(presentation, OfficeLossPolicy.Report, out OfficeConversionReport report);

            Assert.Contains(report.Diagnostics, diagnostic => diagnostic.Code == "ppt-write-rich-text");
            Assert.Equal("Spaced", body.Text);
            LegacyPptCharacterRun run = body.CharacterRuns[0];
            Assert.True(run.Bold == true);
            Assert.True(run.Italic == true);
            Assert.True(run.Underline == true);
            Assert.Equal((short)11, run.FontSizePoints);
        }

        [Fact]
        public void BinarySaveWritesShrunkTextAtTheSizeItShowsAndLeavesTheSourceAlone() {
            using PowerPointDocument presentation = CreatePresentationWithText(new P.TextBody(
                new A.BodyProperties(new A.NormalAutoFit { FontScale = 50000, LineSpaceReduction = 20000 }),
                new A.ListStyle(),
                new A.Paragraph(
                    new A.Run(new A.RunProperties { FontSize = 4000 }, new A.Text("Shrunk")),
                    new A.Break(new A.RunProperties { FontSize = 6000 }))));

            LegacyPptTextBody body = SaveTextAsPpt(presentation, OfficeLossPolicy.Report, out OfficeConversionReport report);

            Assert.Contains(report.Diagnostics, diagnostic => diagnostic.Code == "ppt-write-rich-text");
            Assert.Equal((short)20, body.CharacterRuns[0].FontSizePoints);
            Assert.Equal((short)30, body.CharacterRuns[1].FontSizePoints);
            Assert.Equal((short)80, body.ParagraphRuns[0].LineSpacing);
            PowerPointTextBox source = Assert.Single(presentation.Slides[0].TextBoxes);
            Assert.Equal(40D, source.Paragraphs[0].Runs[0].FontSize!.Value.ToPoints());
        }

        [Fact]
        public void BinarySaveKeepsTheHeightOfAnEmptyLineAndOneFontPerCharacterSet() {
            using PowerPointDocument presentation = CreatePresentationWithText(new P.TextBody(
                new A.BodyProperties(),
                new A.ListStyle(),
                new A.Paragraph(new A.ParagraphProperties(new A.DefaultRunProperties { FontSize = 4800 })),
                new A.Paragraph(
                    new A.Run(new A.RunProperties(new A.LatinFont { Typeface = "Georgia", CharacterSet = 0 }), new A.Text("West")),
                    new A.Run(new A.RunProperties(new A.LatinFont { Typeface = "Georgia", CharacterSet = -18 }), new A.Text("Central")))));

            using var output = new MemoryStream();
            presentation.Save(output, new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt, LossPolicy = OfficeLossPolicy.Report });

            LegacyPptDocument saved = LegacyPptDocument.Load(output.ToArray());
            LegacyPptTextBody body = Assert.Single(saved.Slides[0].Shapes, shape => shape.TextBody != null).TextBody!;
            Assert.Equal((short)48, body.CharacterRuns[0].FontSizePoints);
            Assert.Equal(new byte[] { 0, 238 }, saved.Fonts.Where(font => font.Typeface == "Georgia").Select(font => font.CharacterSet).OrderBy(value => value));
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void BinarySaveRefusesAComplexScriptThemeFontOnlyWhenHeadingsAndBodyDiffer(bool differ) {
            using PowerPointDocument presentation = CreatePresentationWithText(new P.TextBody(
                new A.BodyProperties(), new A.ListStyle(),
                new A.Paragraph(new A.Run(new A.RunProperties(new A.ComplexScriptFont { Typeface = "+mj-cs" }), new A.Text("Text")))));
            if (differ) {
                PowerPointPartRef theme = GetFixtureMaster(presentation).RelatedPart(PowerPointPartRef.ThemeRelationshipType);
                theme.Root.Child(OfficeXmlNamespaces.DrawingML, "themeElements").Child(OfficeXmlNamespaces.DrawingML, "fontScheme")
                    .Child(OfficeXmlNamespaces.DrawingML, "majorFont").Child(OfficeXmlNamespaces.DrawingML, "cs").SetAttribute("typeface", "Arial");
                theme.MarkEdited();
            }

            Assert.Equal(differ, presentation.AnalyzeLegacyPptWrite().Findings.Any(finding => finding.Code == "ppt-write-rich-text"));
        }

        [Fact]
        public void BinarySaveKeepsThePictureBulletOfTheListStyle() {
            using PowerPointDocument presentation = CreatePresentationWithText(new P.TextBody(
                new A.BodyProperties(), new A.ListStyle(), new A.Paragraph(new A.Run(new A.Text("Bullet")))));
            PowerPointSlide slide = presentation.Slides[0];
            const string imageName = "/ppt/media/list-bullet.png";
            presentation.EditablePackage!.CreateBinaryPart(imageName, "image/png", OfficeIMO.Tests.Pdf.PdfPngTestImages.CreateRgbPng(4, 4));
            string relationshipId = presentation.EditablePackage.AddRelationship(slide.PartRef.Name,
                OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "image", imageName);
            presentation.InvalidatePackageRelationships();
            PowerPointPackageFixture.SetTextBody(Assert.Single(slide.TextBoxes), new P.TextBody(
                new A.BodyProperties(),
                new A.ListStyle(new A.Level1ParagraphProperties(new A.PictureBullet(new A.Blip { Embed = relationshipId }))),
                new A.Paragraph(new A.Run(new A.Text("Bullet")))));

            LegacyPptTextBody body = SaveTextAsPpt(presentation, OfficeLossPolicy.Report, out _);

            Assert.NotNull(body.ParagraphRuns[0].PictureBullet);
        }

        [Fact]
        public void BinarySaveLeavesOutPromptsOfUnusedLayoutPlaceholders() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide(PowerPointSlideLayoutType.Title);
            foreach (PowerPointShape shape in slide.Shapes.ToArray()) shape.Remove();
            slide.AddTextBox("Only text");

            using var output = new MemoryStream();
            presentation.Save(output, new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt, LossPolicy = OfficeLossPolicy.Report });

            LegacyPptSlide saved = Assert.Single(LegacyPptDocument.Load(output.ToArray()).Slides);
            Assert.True(saved.Shapes.Count > 1);
            Assert.Equal("Only text", string.Concat(saved.Shapes.Select(shape => shape.TextBody?.Text)));
        }

        private static PowerPointDocument CreatePresentationWithText(P.TextBody body) {
            PowerPointDocument presentation = PowerPointDocument.Create();
            presentation.ClearThemeTextDefaults();
            PowerPointTextBox textBox = presentation.AddSlide(PowerPointSlideLayoutType.Blank).AddTextBox(string.Empty);
            PowerPointPackageFixture.SetTextBody(textBox, body);
            return presentation;
        }

        private static LegacyPptTextBody SaveTextAsPpt(PowerPointDocument presentation, OfficeLossPolicy policy,
            out OfficeConversionReport report) {
            using var output = new MemoryStream();
            report = presentation.Save(output, new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt, LossPolicy = policy });
            LegacyPptSlide slide = Assert.Single(LegacyPptDocument.Load(output.ToArray()).Slides);
            return Assert.Single(slide.Shapes, shape => shape.TextBody != null).TextBody!;
        }
    }
}
