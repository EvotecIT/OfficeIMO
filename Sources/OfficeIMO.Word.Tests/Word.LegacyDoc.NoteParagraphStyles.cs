using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void LegacyDoc_RejectsDeepNoteParagraphStyleChains(bool endnote) {
        using WordDocument document = WordDocument.Create();
        WordParagraph body = document.AddParagraph("Note marker");
        if (endnote) body.AddEndNote("Note body"); else body.AddFootNote("Note body");
        string noteStyleId = endnote ? "EndnoteText" : "FootnoteText";
        WordPartXml.EditStyles(document, styles => {
            Style note = styles.Elements<Style>().Single(style => style.StyleId == noteStyleId);
            note.BasedOn = new BasedOn { Val = "DeepParagraph255" };
            note.StyleParagraphProperties?.SpacingBetweenLines = null;
            for (int index = 0; index < 256; index++) {
                var style = new Style { Type = StyleValues.Paragraph, StyleId = "DeepParagraph" + index };
                if (index > 0) style.BasedOn = new BasedOn { Val = "DeepParagraph" + (index - 1) };
                styles.Append(style);
            }
        });
        void UseNoteStyle(OpenXmlCompositeElement noteRoot) {
            foreach (Paragraph paragraph in noteRoot.Descendants<Paragraph>()) {
                paragraph.ParagraphProperties ??= new ParagraphProperties();
                paragraph.ParagraphProperties.SpacingBetweenLines = null;
                paragraph.ParagraphProperties.ParagraphStyleId = new ParagraphStyleId { Val = noteStyleId };
            }
        }
        if (endnote) WordPartXml.EditEndnotes(document, notes => UseNoteStyle(notes.Elements<Endnote>().Single(item => item.Id?.Value > 0)));
        else WordPartXml.EditFootnotes(document, notes => UseNoteStyle(notes.Elements<Footnote>().Single(item => item.Id?.Value > 0)));

        OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() => document.ToBytes(WordFileFormat.Doc));
        Assert.Contains("note paragraph style chains", exception.Message);
    }

    [Theory]
    [InlineData(false, false, false)]
    [InlineData(false, true, false)]
    [InlineData(true, false, false)]
    [InlineData(true, true, false)]
    [InlineData(false, false, true)]
    [InlineData(false, true, true)]
    [InlineData(true, false, true)]
    [InlineData(true, true, true)]
    public void LegacyDoc_NoteParagraphStylesUseTheSharedStyleSheet(bool endnote, bool contentControl, bool customStyle) {
        using WordDocument source = WordDocument.Create();
        WordParagraph body = source.AddParagraph("Body reference");
        body.Style = WordParagraphStyles.ListParagraph;
        body.Style = WordParagraphStyles.Normal;
        if (endnote) body.AddEndNote("Styled note"); else body.AddFootNote("Styled note");
        string targetStyleId = customStyle ? "CustomNoteParagraph" : "ListParagraph";
        string expectedName = string.Empty;
        WordPartXml.EditStyles(source, styles => {
            Style target = styles.Elements<Style>().Single(style => style.StyleId?.Value == "ListParagraph");
            if (customStyle) {
                target = (Style)target.CloneNode(true);
                target.StyleId = targetStyleId;
                target.CustomStyle = true;
                target.StyleName = new StyleName { Val = "Custom note paragraph" };
                styles.Append(target);
            }
            target.StyleParagraphProperties!.SpacingBetweenLines = new SpacingBetweenLines { After = "280" };
            target.StyleParagraphProperties.ContextualSpacing = new ContextualSpacing { Val = true };
            expectedName = target.StyleName!.Val!.Value!;
        });
        void StyleNote(OpenXmlCompositeElement note) {
            Paragraph paragraph = note.Elements<Paragraph>().Single();
            paragraph.ParagraphProperties!.ParagraphStyleId = new ParagraphStyleId { Val = targetStyleId };
            if (contentControl) {
                paragraph.Remove();
                note.Append(new SdtBlock(new SdtContentBlock(paragraph)));
            }
            note.Append(new Paragraph(new ParagraphProperties(new ParagraphStyleId { Val = endnote ? "EndnoteText" : "FootnoteText" }),
                new Run(new Text("Default note control"))));
        }
        if (endnote) WordPartXml.EditEndnotes(source, notes => StyleNote(notes.Elements<Endnote>().Single(item => item.Id?.Value > 0)));
        else WordPartXml.EditFootnotes(source, notes => StyleNote(notes.Elements<Footnote>().Single(item => item.Id?.Value > 0)));
        string originalStyles = WordPartXml.Styles(source).OuterXml;
        byte[] bytes = source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc });
        for (int save = 0; save < 2; save++) {
            using WordDocument reopened = WordDocument.Load(new MemoryStream(bytes));
            OpenXmlCompositeElement importedNote = endnote
                ? WordPartXml.Endnotes(reopened)!.Elements<Endnote>().Single(item => item.Id?.Value > 0)
                : WordPartXml.Footnotes(reopened)!.Elements<Footnote>().Single(item => item.Id?.Value > 0);
            Paragraph actual = importedNote.Descendants<Paragraph>().Single(item => item.InnerText.Contains("Styled note"));
            string? styleId = actual.ParagraphProperties?.ParagraphStyleId?.Val?.Value;
            Style actualStyle = WordPartXml.Styles(reopened).Elements<Style>()
                .Single(item => item.StyleId?.Value == styleId);
            Assert.Equal(expectedName, actualStyle.StyleName!.Val!.Value);
            Assert.Equal("280", actualStyle.StyleParagraphProperties!.SpacingBetweenLines!.After!.Value);
            Assert.True(actualStyle.StyleParagraphProperties.ContextualSpacing!.Val!.Value);
            Paragraph defaultParagraph = importedNote.Descendants<Paragraph>().Single(item => item.InnerText.Contains("Default note control"));
            Assert.NotEqual(styleId, defaultParagraph.ParagraphProperties?.ParagraphStyleId?.Val?.Value);
            Assert.Empty(reopened.ValidateDocument());
            if (save == 0) bytes = reopened.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc });
        }
        Assert.Equal(originalStyles, WordPartXml.Styles(source).OuterXml);
    }
}
