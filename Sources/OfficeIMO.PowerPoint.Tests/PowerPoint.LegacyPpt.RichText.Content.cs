using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.Legacy;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.LegacyPpt;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Model;
using OfficeIMO.PowerPoint.LegacyPpt.Write;
using DocumentFormat.OpenXml.Packaging;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace OfficeIMO.Tests {
    public partial class PowerPointLegacyPptTests {
        [Fact]
        public void NormalAutoFit_IsExplicitlyBlockedAsNonRepresentable() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointTextBox textBox = presentation.AddSlide(
                    PowerPointSlideLayoutType.Blank)
                .AddTextBox("Shrink me");
            textBox.TextAutoFit = PowerPointTextAutoFit.Normal;

            PptWritePreflightReport preflight = presentation
                .AnalyzeLegacyPptWrite();

            Assert.False(preflight.CanWrite);
            PptWriteFinding finding = Assert.Single(
                preflight.Findings,
                item => item.Code == "ppt-write-rich-text");
            Assert.Contains("no lossless classic binary PowerPoint mapping",
                finding.Description, StringComparison.Ordinal);
        }

        [Fact]
        public void ExplicitLineBreak_FreshEditAndRemove_RoundTripsNatively() {
            byte[] sourceBytes;
            using (PowerPointDocument source =
                   PowerPointDocument.Create()) {
                PowerPointTextBox textBox = source.AddSlide(
                        PowerPointSlideLayoutType.Blank)
                    .AddTextBox(string.Empty);
                PowerPointPackageFixture.SetTextBody(textBox, new P.TextBody(new A.BodyProperties(),
                        new A.ListStyle(), new A.Paragraph(
                            new A.Run(new A.Text("Before")),
                            new A.Break {
                                RunProperties = new A.RunProperties {
                                    Bold = true,
                                    FontSize = 1800
                                }
                            },
                            new A.Run(new A.Text("After")),
                            new A.EndParagraphRunProperties())));

                PptWritePreflightReport preflight = source
                    .AnalyzeLegacyPptWrite();
                Assert.True(preflight.CanWrite,
                    string.Join(Environment.NewLine, preflight.Findings));
                sourceBytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument sourceLegacy = LegacyPptDocument.Load(
                sourceBytes);
            LegacyPptShape sourceShape = Assert.Single(
                Assert.Single(sourceLegacy.Slides).Shapes);
            Assert.Equal("Before\vAfter", sourceShape.Text);
            LegacyPptCharacterRun sourceBreak = Assert.Single(
                sourceShape.TextBody.CharacterRuns,
                run => run.Text == "\v");
            Assert.True(sourceBreak.Bold);
            Assert.Equal((short)18, sourceBreak.FontSizePoints);

            byte[] editedBytes;
            using (var input = new MemoryStream(sourceBytes,
                       writable: false))
            using (PowerPointDocument imported =
                   PowerPointDocument.Load(input)) {
                const int a = OfficeXmlNamespaces.DrawingML;
                var slide = imported.Slides[0].PartRef;
                var lineBreak = Assert.Single(slide.Root.ContentDescendants(a, "br"));
                var run = lineBreak.Child(a, "rPr");
                Assert.True(run.BooleanAttribute("b"));
                run.SetBooleanAttribute("b", false);
                run.SetBooleanAttribute("i", true);
                slide.MarkEdited();

                Assert.True(imported.AnalyzeLegacyPptWrite().CanWrite);
                editedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument edited = LegacyPptDocument.Load(
                editedBytes);
            LegacyPptCharacterRun editedBreak = Assert.Single(
                Assert.Single(Assert.Single(edited.Slides).Shapes)
                    .TextBody.CharacterRuns,
                run => run.Text == "\v");
            Assert.False(editedBreak.Bold);
            Assert.True(editedBreak.Italic);
            Assert.Equal(sourceLegacy.Package.UserEdits.Count + 1,
                edited.Package.UserEdits.Count);
            Assert.True(edited.Package.DocumentStream.AsSpan(0,
                    sourceLegacy.Package.DocumentStream.Length)
                .SequenceEqual(sourceLegacy.Package.DocumentStream));

            byte[] removedBytes;
            using (var input = new MemoryStream(editedBytes,
                       writable: false))
            using (PowerPointDocument imported =
                   PowerPointDocument.Load(input)) {
                var slide = imported.Slides[0].PartRef;
                Assert.Single(slide.Root.ContentDescendants(OfficeXmlNamespaces.DrawingML, "br")).Remove();
                slide.MarkEdited();
                Assert.True(imported.AnalyzeLegacyPptWrite().CanWrite);
                removedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument removed = LegacyPptDocument.Load(
                removedBytes);
            Assert.Equal("BeforeAfter", Assert.Single(
                Assert.Single(removed.Slides).Shapes).Text);
            Assert.DoesNotContain(Assert.Single(Assert.Single(
                    removed.Slides).Shapes).TextBody.CharacterRuns,
                run => run.Text == "\v");
            Assert.Equal(edited.Package.UserEdits.Count + 1,
                removed.Package.UserEdits.Count);
            Assert.True(removed.Package.DocumentStream.AsSpan(0,
                    edited.Package.DocumentStream.Length)
                .SequenceEqual(edited.Package.DocumentStream));
        }

    }
}
