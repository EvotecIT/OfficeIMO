using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void LineNumberingVerticalAlignmentAndHyphenationRoundTrip() {
            byte[] saved;
            using (var document = WordDocument.Create()) {
                document.AddParagraph("Numbered");
                WordSection section = document.Sections[0];
                section.LineNumbering.CountBy = 5;
                section.LineNumbering.Start = 10;
                section.LineNumbering.Distance = OfficeLength.Points(18);
                section.LineNumbering.Restart = WordLineNumberRestart.NewSection;
                section.VerticalAlignment = OfficeSectionVerticalAlignment.Center;
                document.Settings.AutoHyphenation = true;
                document.Settings.HyphenationZone = OfficeLength.Points(18);
                document.Settings.ConsecutiveHyphenLimit = 2;
                document.Settings.DoNotHyphenateCaps = true;
                saved = document.ToBytes();
            }

            using (var package = WordprocessingDocument.Open(new MemoryStream(saved), false)) {
                SectionProperties properties = package.MainDocumentPart!.Document.Body!.GetFirstChild<SectionProperties>()!;
                LineNumberType numbering = properties.GetFirstChild<LineNumberType>()!;
                Assert.Equal(5, numbering.CountBy!.Value);
                Assert.Equal(9, numbering.Start!.Value);
                Assert.Equal("360", numbering.Distance!.Value);
                Assert.Equal(LineNumberRestartValues.NewSection, numbering.Restart!.Value);
                Assert.Equal(VerticalJustificationValues.Center, properties.GetFirstChild<VerticalTextAlignmentOnPage>()!.Val!.Value);
                Settings settings = package.MainDocumentPart.DocumentSettingsPart!.Settings;
                Assert.NotNull(settings.GetFirstChild<AutoHyphenation>());
                Assert.Equal("360", settings.GetFirstChild<HyphenationZone>()!.Val!.Value);
                Assert.Equal(2, settings.GetFirstChild<ConsecutiveHyphenLimit>()!.Val!.Value);
            }

            using (var reloaded = WordDocument.Load(new MemoryStream(saved))) {
                WordSection section = reloaded.Sections[0];
                Assert.True(section.LineNumbering.Enabled);
                Assert.Equal(5, section.LineNumbering.CountBy);
                Assert.Equal(10, section.LineNumbering.Start);
                Assert.Equal(18, section.LineNumbering.Distance!.Value.ToPoints(), 3);
                Assert.Equal(WordLineNumberRestart.NewSection, section.LineNumbering.Restart);
                Assert.Equal(OfficeSectionVerticalAlignment.Center, section.VerticalAlignment);
                Assert.True(reloaded.Settings.AutoHyphenation);
                Assert.Equal(18, reloaded.Settings.HyphenationZone!.Value.ToPoints(), 3);
                Assert.Equal(2, reloaded.Settings.ConsecutiveHyphenLimit);
                Assert.True(reloaded.Settings.DoNotHyphenateCaps);

                section.LineNumbering.Enabled = false;
                section.VerticalAlignment = OfficeSectionVerticalAlignment.Top;
                reloaded.Settings.AutoHyphenation = false;
                saved = reloaded.ToBytes();
            }

            using var cleared = WordprocessingDocument.Open(new MemoryStream(saved), false);
            SectionProperties clearedSection = cleared.MainDocumentPart!.Document.Body!.GetFirstChild<SectionProperties>()!;
            Assert.Null(clearedSection.GetFirstChild<LineNumberType>());
            Assert.Null(clearedSection.GetFirstChild<VerticalTextAlignmentOnPage>());
            Assert.Null(cleared.MainDocumentPart.DocumentSettingsPart!.Settings.GetFirstChild<AutoHyphenation>());
        }
    }
}
