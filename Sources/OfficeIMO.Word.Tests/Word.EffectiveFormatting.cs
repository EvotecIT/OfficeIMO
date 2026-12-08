using OfficeIMO.Word;
using Xunit;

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
    }
}
