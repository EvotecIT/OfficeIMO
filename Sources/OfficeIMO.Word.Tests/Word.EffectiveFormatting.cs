using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Word;
using Xunit;
using Sdk = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void EffectiveFormattingResolvesDirectStyleChainDefaultsAndTheme() {
            using var document = WordDocument.Create();
            WordStyle body = document.Styles.AddParagraphStyle("ReportBody", "Report Body");
            body.ThemeFont = WordThemeFont.Major;
            body.FontSize = OfficeLength.Points(13);
            body.ParagraphAlignment = WordParagraphAlignment.Center;
            body.LineSpacingAfter = OfficeLength.Points(9);
            WordStyle note = document.Styles.AddParagraphStyle("ReportNote", "Report Note");
            note.BasedOnStyleId = body.StyleId;
            note.Italic = true;
            note.Color = OfficeColor.Parse("#336699");
            WordStyle term = document.Styles.AddCharacterStyle("ReportTerm", "Report Term");
            term.Bold = true;

            WordParagraph inherited = document.AddParagraph("Inherited").Style(note);
            WordParagraph direct = inherited.AddText(" direct").CharacterStyle(term);
            direct.Italic = false;
            direct.ParagraphAlignment = WordParagraphAlignment.Right;

            WordEffectiveFormatting fromStyles = inherited.EffectiveFormatting;
            Assert.Equal(document.Theme.MajorFont, fromStyles.FontFamily);
            Assert.Equal(13, fromStyles.FontSize!.Value.ToPoints(), 3);
            Assert.True(fromStyles.Italic);
            Assert.False(fromStyles.Bold);
            Assert.Equal(OfficeColor.Parse("#336699"), fromStyles.Color);
            Assert.Equal(9, fromStyles.SpacingAfter!.Value.ToPoints(), 3);

            WordEffectiveFormatting overridden = direct.EffectiveFormatting;
            Assert.True(overridden.Bold);
            Assert.False(overridden.Italic);
            Assert.Equal(WordParagraphAlignment.Right, overridden.Alignment);

            WordParagraph plain = document.AddParagraph("Plain");
            WordEffectiveFormatting defaults = plain.EffectiveFormatting;
            Assert.NotEqual(OfficeColor.Parse("#336699"), defaults.Color);
            Assert.False(defaults.Italic);
            Assert.NotNull(defaults.FontFamily);
            Assert.NotNull(defaults.FontSize);
        }

        [Fact]
        public void EffectiveBoldCombinesParagraphAndCharacterStylesAsToggles() {
            using var document = WordDocument.Create();
            WordStyle heading = document.Styles.AddParagraphStyle("BoldBody", "Bold Body");
            heading.Bold = true;
            WordStyle strong = document.Styles.AddCharacterStyle("BoldTerm", "Bold Term");
            strong.Bold = true;

            WordParagraph paragraph = document.AddParagraph("Bold").Style(heading);
            WordParagraph term = paragraph.AddText(" flipped").CharacterStyle(strong);
            Assert.True(paragraph.EffectiveFormatting.Bold);
            // Two styles that both turn bold on cancel out, as Word shows them.
            Assert.False(term.EffectiveFormatting.Bold);

            // Direct formatting stays absolute.
            term.Bold = true;
            Assert.True(term.EffectiveFormatting.Bold);
        }

        [Fact]
        public void EffectiveBoldTakesTheDocumentDefaultForStyleLevelsThatDontSetIt() {
            using var stream = new MemoryStream();
            using (WordDocument created = WordDocument.Create(stream)) {
                WordStyle body = created.Styles.AddParagraphStyle("BoldBody", "Bold Body");
                body.Bold = true;
                WordStyle term = created.Styles.AddCharacterStyle("BoldTerm", "Bold Term");
                term.Bold = true;
                created.AddParagraph("Both").Style(body).AddText(" styles").CharacterStyle(term);
                created.AddParagraph("Plain");
                created.Save();
            }
            using (WordprocessingDocument package = WordprocessingDocument.Open(stream, true)) {
                Sdk.Styles styles = package.MainDocumentPart!.StyleDefinitionsPart!.Styles!;
                Sdk.DocDefaults defaults = styles.DocDefaults ??= new Sdk.DocDefaults();
                Sdk.RunPropertiesDefault runDefaults = defaults.RunPropertiesDefault ??= new Sdk.RunPropertiesDefault();
                Sdk.RunPropertiesBaseStyle properties = runDefaults.RunPropertiesBaseStyle ??= new Sdk.RunPropertiesBaseStyle();
                properties.Bold = new Sdk.Bold();
            }
            stream.Position = 0;

            using WordDocument document = WordDocument.Load(stream);
            Assert.True(document.Paragraphs.Single(paragraph => paragraph.Text == " styles").EffectiveFormatting.Bold);
            Assert.True(document.Paragraphs.Single(paragraph => paragraph.Text == "Plain").EffectiveFormatting.Bold);
        }

        [Theory]
        [InlineData("start", "left", 72, 36)]
        [InlineData("left", "start", 72, 36)]
        public void EffectiveIndentationTakesDirectStartOrLeftOverTheStyleEquivalent(string direct, string inherited, double before, double after) {
            using var stream = new MemoryStream();
            using (WordDocument created = WordDocument.Create(stream)) {
                WordStyle indented = created.Styles.AddParagraphStyle("Indented", "Indented");
                created.AddParagraph("Indented").Style(indented);
                created.Save();
            }
            using (WordprocessingDocument package = WordprocessingDocument.Open(stream, true)) {
                Sdk.Style style = package.MainDocumentPart!.StyleDefinitionsPart!.Styles!.Elements<Sdk.Style>().Single(item => item.StyleId == "Indented");
                Sdk.StyleParagraphProperties styleProperties = style.StyleParagraphProperties ??= new Sdk.StyleParagraphProperties();
                styleProperties.Append(IndentationElement(inherited, "720", inherited == "left" ? "right" : "end", "1440"));
                Sdk.Paragraph paragraph = package.MainDocumentPart.Document!.Body!.Elements<Sdk.Paragraph>().First();
                paragraph.ParagraphProperties!.Append(IndentationElement(direct, "1440", direct == "left" ? "right" : "end", "720"));
            }
            stream.Position = 0;

            using WordDocument document = WordDocument.Load(stream);
            WordEffectiveFormatting formatting = document.Paragraphs[0].EffectiveFormatting;
            Assert.Equal(before, formatting.IndentationBefore!.Value.ToPoints(), 3);
            Assert.Equal(after, formatting.IndentationAfter!.Value.ToPoints(), 3);
        }

        private static Sdk.Indentation IndentationElement(string beforeName, string before, string afterName, string after) {
            var indentation = new Sdk.Indentation();
            indentation.SetAttribute(new DocumentFormat.OpenXml.OpenXmlAttribute("w", beforeName, "http://schemas.openxmlformats.org/wordprocessingml/2006/main", before));
            indentation.SetAttribute(new DocumentFormat.OpenXml.OpenXmlAttribute("w", afterName, "http://schemas.openxmlformats.org/wordprocessingml/2006/main", after));
            return indentation;
        }
    }
}
