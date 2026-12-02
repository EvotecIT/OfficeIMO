using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.OpenXml;
using DocumentFormat.OpenXml.Presentation;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.LegacyPpt;
using OfficeIMO.PowerPoint.LegacyPpt.Model;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;

namespace OfficeIMO.Tests {
    public class PowerPointLegacyPptHeaderFooterTests {
        private static string FixturePath => Path.Combine(AppContext.BaseDirectory,
            "Documents", "LegacyPptCorpus", "BasicPowerPoint.ppt");

        [Fact]
        public void BinaryCorpus_DecodesAndProjectsHeaderFooterScopes() {
            LegacyPptDocument legacy = LegacyPptDocument.Load(FixturePath);
            LegacyPptHeaderFooterSettings slideDefaults = Assert.IsType<LegacyPptHeaderFooterSettings>(
                legacy.SlideHeaderFooterDefaults);
            LegacyPptHeaderFooterSettings notesDefaults = Assert.IsType<LegacyPptHeaderFooterSettings>(
                legacy.NotesHeaderFooterDefaults);
            Assert.InRange(slideDefaults.DateTimeFormatId, (short)0, (short)13);
            Assert.InRange(notesDefaults.DateTimeFormatId, (short)0, (short)13);
            Assert.True(legacy.CreateImportReport().HeaderFooterScopeCount >= 2);

            LegacyPptMaster mainMaster = legacy.Masters.First(master => master.IsMainMaster);
            LegacyPptHeaderFooterSettings effective = mainMaster.HeaderFooter
                ?? slideDefaults;
            using PowerPointDocument projected = PowerPointDocument.Load(FixturePath);
            using var saved = PowerPointPackageFixture.Open(projected);
            SlideMaster projectedMaster = saved.PresentationPart!
                .SlideMasterParts.First().SlideMaster!;
            HeaderFooter masterHeaderFooter = Assert.IsType<HeaderFooter>(
                projectedMaster.GetFirstChild<HeaderFooter>());
            Assert.Equal(effective.ShowDate, masterHeaderFooter.DateTime?.Value);
            Assert.Equal(effective.ShowFooter, masterHeaderFooter.Footer?.Value);
            Assert.Equal(effective.ShowSlideNumber,
                masterHeaderFooter.SlideNumber?.Value);

            NotesMaster notesMaster = saved.PresentationPart!
                .NotesMasterPart!.NotesMaster!;
            HeaderFooter notesHeaderFooter = Assert.IsType<HeaderFooter>(
                notesMaster.GetFirstChild<HeaderFooter>());
            Assert.Equal(notesDefaults.ShowHeader, notesHeaderFooter.Header?.Value);
            Assert.Equal(notesDefaults.ShowFooter, notesHeaderFooter.Footer?.Value);
            Assert.Empty(projected.ValidateWithSchema());
        }

        [Fact]
        public void NativeWriter_AuthorsPerSlideFooterDateAndNumberSettings() {
            byte[] bytes;
            using (PowerPointDocument source = PowerPointDocument.Create()) {
                source.AddSlide();
                source.EnsureLayoutFooterPlaceholderTextBox(text: "Confidential");
                source.EnsureLayoutDateTimePlaceholderTextBox(text: "15 July 2026");
                source.EnsureLayoutSlideNumberPlaceholderTextBox(text: "1");

                Assert.True(source.AnalyzeLegacyPptWrite().CanWrite);
                bytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptDocument legacy = LegacyPptDocument.Load(bytes);
            LegacyPptHeaderFooterSettings settings = Assert.IsType<LegacyPptHeaderFooterSettings>(
                Assert.Single(legacy.Slides).HeaderFooter);
            Assert.True(settings.ShowDate);
            Assert.True(settings.UseUserDate);
            Assert.False(settings.UseAutomaticDateTime);
            Assert.True(settings.ShowFooter);
            Assert.True(settings.ShowSlideNumber);
            Assert.Equal("15 July 2026", settings.UserDateText);
            Assert.Equal("Confidential", settings.FooterText);

            using var input = new MemoryStream(bytes, writable: false);
            using PowerPointDocument projected = PowerPointDocument.Load(input);
            var layout = new SlideLayout(Encoding.UTF8.GetString(PowerPointPackageFixture.LayoutPart(projected.Slides[0]).Root.OuterXml()));
            HeaderFooter headerFooter = Assert.IsType<HeaderFooter>(
                layout.GetFirstChild<HeaderFooter>());
            Assert.True(headerFooter.DateTime?.Value);
            Assert.True(headerFooter.Footer?.Value);
            Assert.True(headerFooter.SlideNumber?.Value);
            Assert.Contains(layout.CommonSlideData!.ShapeTree!.Elements<Shape>(), shape =>
                shape.NonVisualShapeProperties?.ApplicationNonVisualDrawingProperties?
                    .PlaceholderShape?.Type?.Value == PlaceholderValues.Footer
                && string.Concat(shape.TextBody!.Descendants<A.Text>()
                    .Select(text => text.Text)) == "Confidential");
            Assert.Empty(projected.ValidateWithSchema());
        }

        [Fact]
        public void NativeWriter_AuthorsDocumentAndNotesHeaderFooterDefaults() {
            byte[] bytes;
            using (PowerPointDocument source = PowerPointDocument.Create()) {
                PowerPointSlide slide = source.AddSlide();
                slide.Notes.Text = "Speaker note";
                using var fixture = PowerPointPackageFixture.LoadEdited(source, package => {
                    SlideMaster slideMaster = package.PresentationPart!
                        .SlideMasterParts.First().SlideMaster!;
                    slideMaster.Append(new HeaderFooter {
                        DateTime = true,
                        Footer = true,
                        Header = false,
                        SlideNumber = true
                    });
                    NotesMaster notesMaster = package.PresentationPart!
                        .NotesMasterPart!.NotesMaster!;
                    notesMaster.Append(new HeaderFooter {
                        DateTime = true,
                        Footer = true,
                        Header = true,
                        SlideNumber = true
                    });
                });

                bytes = fixture.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptDocument legacy = LegacyPptDocument.Load(bytes);
            LegacyPptHeaderFooterSettings slideDefaults = Assert.IsType<LegacyPptHeaderFooterSettings>(
                legacy.SlideHeaderFooterDefaults);
            Assert.True(slideDefaults.ShowDate);
            Assert.True(slideDefaults.ShowFooter);
            Assert.True(slideDefaults.ShowSlideNumber);
            Assert.False(slideDefaults.ShowHeader);
            LegacyPptHeaderFooterSettings notesDefaults = Assert.IsType<LegacyPptHeaderFooterSettings>(
                legacy.NotesHeaderFooterDefaults);
            Assert.True(notesDefaults.ShowDate);
            Assert.True(notesDefaults.ShowFooter);
            Assert.True(notesDefaults.ShowHeader);
            Assert.True(notesDefaults.ShowSlideNumber);
        }

        [Fact]
        public void ImportedPerSlideHeaderFooterEdit_AppendsPreservingRecord() {
            byte[] sourceBytes;
            using (PowerPointDocument source = PowerPointDocument.Create()) {
                source.AddSlide();
                source.EnsureLayoutFooterPlaceholderTextBox(text: "Original footer");
                source.EnsureLayoutSlideNumberPlaceholderTextBox(text: "1");
                sourceBytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument original = LegacyPptDocument.Load(sourceBytes);

            byte[] savedBytes;
            using (var input = new MemoryStream(sourceBytes, writable: false))
            using (PowerPointDocument imported = PowerPointDocument.Load(input)) {
                const int p = OfficeXmlNamespaces.PresentationML, a = OfficeXmlNamespaces.DrawingML;
                PowerPointPartRef layout = PowerPointPackageFixture.LayoutPart(imported.Slides[0]);
                var headerFooter = layout.Root.Child(p, "hf");
                headerFooter.SetBooleanAttribute("ftr", true);
                headerFooter.SetBooleanAttribute("sldNum", false);
                var footer = PowerPointPackageFixture.ShapeTree(layout).Children(p, "sp").ToList().First(shape =>
                    shape.Child(p, "nvSpPr").Child(p, "nvPr").Child(p, "ph").Attribute("type") == "ftr");
                footer.ContentDescendants(a, "t").First().SetInnerText("Updated footer with more text");
                layout.MarkEdited();

                Assert.True(imported.AnalyzeLegacyPptWrite().CanWrite);
                savedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptDocument saved = LegacyPptDocument.Load(savedBytes);
            LegacyPptHeaderFooterSettings settings = Assert.IsType<LegacyPptHeaderFooterSettings>(
                Assert.Single(saved.Slides).HeaderFooter);
            Assert.True(settings.ShowFooter);
            Assert.False(settings.ShowSlideNumber);
            Assert.Equal("Updated footer with more text", settings.FooterText);
            Assert.True(saved.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));
        }
    }
}
