using System.Text.RegularExpressions;
using OfficeIMO.Core;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests;

public sealed class WordPdfNoteNumberingTests {
    [Fact]
    public void RepeatedLetterLabelsRejectExcessiveSingleExpansion() {
        Assert.Throws<InvalidDataException>(() =>
            OfficeNumberFormatter.Format(106_497, OfficeNumberStyle.RepeatedLowerLetter));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void LongChicagoLabelsFallBackToDecimalWithinTheCumulativeLimit(bool mixWithLetterLabels) {
        using WordDocument source = WordDocument.Create();
        source.Sections[0].AddEndnoteProperties(WordNumberFormat.Chicago,
            WordEndnotePosition.DocumentEnd, WordNoteNumberRestart.Continuous, startNumber: 3981);
        for (int index = 0; index < 110; index++)
            source.AddParagraph("REF").AddEndnote("BODY");

        if (mixWithLetterLabels) {
            source.Sections[0].AddFootnoteProperties(WordNumberFormat.LowerLetter,
                WordFootnotePosition.PageBottom, WordNoteNumberRestart.Continuous, startNumber: 65_535);
            source.AddParagraph("LAST").AddFootnote("FOOT");
        }
        var result = source.ConvertToPdfWithEvidence(new WordPdfExportOptions { IncludePageNumbers = false });
        Assert.Contains(result.Report.Warnings, warning => warning.Code == "native-note-number-format-unsupported");
        using var pdf = PdfPigDocument.Open(result.Value.ToBytes());
        string text = Regex.Replace(string.Concat(pdf.GetPages().Select(page => page.Text)), @"\s+", "");
        Assert.Contains("REF4090", text);
        Assert.Contains("4090BODY", text);
    }

    [Fact]
    public void ChicagoExpansionLeavesRoomForLaterDecimalFallbacks() {
        using WordDocument source = WordDocument.Create();
        source.Sections[0].AddEndnoteProperties(WordNumberFormat.Chicago);
        var labels = new WordNoteLabels(source);
        labels.BeginSection(source.Sections[0]);
        const int count = 22_218;
        int length = 0;
        for (int i = 0; i < count; i++) {
            length += labels.Next(endnote: true, maxChicagoLength: 100_000 / count).Length;
        }
        Assert.InRange(length, 1, 100_000);
    }

    [Fact]
    public void AnEarlierSectionKeepsItsNumbersWhileTheNextOneRestarts() {
        using WordDocument source = WordDocument.Create();
        source.Sections[0].AddEndnoteProperties(restartNumbering: WordNoteNumberRestart.EachSection, startNumber: 3);
        WordSection next = source.AddSection();
        next.AddEndnoteProperties(restartNumbering: WordNoteNumberRestart.EachSection, startNumber: 7);
        WordNoteLabels first = new WordNoteLabels(source).ForSection(source.Sections[0]);
        string body = first.Next(endnote: true);
        WordNoteLabels second = first.ForSection(next);

        // The footer of a section is read after the next section has begun.
        Assert.Equal(new[] { "iii", "vii", "iv", "viii" }, new[] { body, second.Next(endnote: true), first.Next(endnote: true), second.Next(endnote: true) });
    }

    // The numbers are those that Word prints for these sections of three notes each.
    [Theory]
    [InlineData(true, "1 2 3 4 5 6 16 17 18")]
    [InlineData(false, "5 6 7 4 5 6 16 17 18")]
    public void ContinuousNumbersAddTheStartOfTheirSectionToAllEarlierNotes(bool word2013, string expected) {
        using WordDocument source = WordDocument.Create();
        source.CompatibilitySettings.CompatibilityMode = word2013 ? WordCompatibilityMode.Word2013 : WordCompatibilityMode.Word2010;
        foreach ((WordNoteNumberRestart restart, int start) in new[] {
            (WordNoteNumberRestart.EachPage, 5), (WordNoteNumberRestart.Continuous, 1), (WordNoteNumberRestart.Continuous, 10)
        }) {
            WordSection section = start == 5 ? source.Sections[0] : source.AddSection();
            section.AddFootnoteProperties(restartNumbering: restart, startNumber: start);
            for (int note = 0; note < 3; note++) section.AddParagraph("REF").AddFootnote("BODY");
            section.AddParagraph("END");
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(source.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        string text = Regex.Replace(string.Concat(pdf.GetPages().Select(page => page.Text)), @"\s+", "");
        Assert.Equal(expected, string.Join(" ", Regex.Matches(text, @"REF(\d+)(?=REF|END)").Cast<Match>().Select(match => match.Groups[1].Value)));
    }

    [Fact]
    public void ImportedNoteLabelsRejectExcessiveCumulativeExpansion() {
        using WordDocument source = WordDocument.Create();
        source.Sections[0].AddFootnoteProperties(WordNumberFormat.LowerLetter,
            WordFootnotePosition.PageBottom, WordNoteNumberRestart.Continuous, startNumber: 65_535);
        for (int index = 0; index < 40; index++)
            source.AddParagraph("REF").AddFootnote("BODY");

        Assert.Throws<InvalidDataException>(() => source.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false
        }).ToBytes());
    }

    [Theory]
    [InlineData(WordNumberFormat.Decimal, false, "0", "1")]
    [InlineData(WordNumberFormat.UpperLetter, false, "", "A")]
    [InlineData(WordNumberFormat.LowerLetter, false, "", "a")]
    [InlineData(WordNumberFormat.UpperRoman, false, "", "I")]
    [InlineData(WordNumberFormat.LowerRoman, false, "", "i")]
    [InlineData(WordNumberFormat.Decimal, true, "0", "1")]
    [InlineData(WordNumberFormat.UpperLetter, true, "", "A")]
    [InlineData(WordNumberFormat.LowerLetter, true, "", "a")]
    [InlineData(WordNumberFormat.UpperRoman, true, "", "I")]
    [InlineData(WordNumberFormat.LowerRoman, true, "", "i")]
    public void ZeroStartPreservesBothNoteKindsAndContinuesTheirNumbering(
        WordNumberFormat format, bool documentWide, string firstLabel, string secondLabel) {
        using WordDocument source = WordDocument.Create();
        source.Sections[0].AddFootnoteProperties(format, WordFootnotePosition.PageBottom,
            WordNoteNumberRestart.Continuous, startNumber: 0);
        source.Sections[0].AddEndnoteProperties(format, WordEndnotePosition.DocumentEnd,
            WordNoteNumberRestart.Continuous, startNumber: 0);
        if (documentWide) {
            var section = WordPartXml.SectionProperties(source.Sections[0]);
            var foot = section.GetFirstChild<W.FootnoteProperties>()!;
            var end = section.GetFirstChild<W.EndnoteProperties>()!;
            WordPartXml.EditSettings(source, settings => {
                settings.AddChild(new W.FootnoteDocumentWideProperties(foot.ChildElements.Select(x => x.CloneNode(true))), true);
                settings.AddChild(new W.EndnoteDocumentWideProperties(end.ChildElements.Select(x => x.CloneNode(true))), true);
            });
            WordPartXml.EditSectionProperties(source.Sections[0], properties => {
                properties.RemoveAllChildren<W.FootnoteProperties>();
                properties.RemoveAllChildren<W.EndnoteProperties>();
            });
        }
        source.AddParagraph("FIRSTREF").AddFootnote("FIRSTBODY");
        source.AddParagraph("SECONDREF").AddFootnote("SECONDBODY");
        source.AddParagraph("ENDREF").AddEndnote("ENDBODY");
        source.AddParagraph("NEXTENDREF").AddEndnote("NEXTENDBODY");

        string text = ReadPdfText(source, false);
        Assert.Contains("FIRSTREF" + firstLabel + "SECONDREF" + secondLabel, text);
        Assert.Contains("ENDREF" + firstLabel + "NEXTENDREF" + secondLabel, text);
        Assert.Contains(firstLabel + "FIRSTBODY" + secondLabel + "SECONDBODY", text);
        Assert.Contains(firstLabel + "ENDBODY" + secondLabel + "NEXTENDBODY", text);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void ConfiguredNoteLabelsReachReferencesAndNoteBodies(bool native, bool table) {
        using WordDocument source = WordDocument.Create();
        source.Sections[0].AddFootnoteProperties(WordNumberFormat.UpperLetter,
            WordFootnotePosition.PageBottom, WordNoteNumberRestart.Continuous, startNumber: 3);
        source.Sections[0].AddEndnoteProperties(WordNumberFormat.LowerLetter,
            WordEndnotePosition.DocumentEnd, WordNoteNumberRestart.Continuous, startNumber: 9);
        WordParagraph foot = table ? source.AddTable(1, 1, WordTableStyle.TableGrid).Rows[0].Cells[0].Paragraphs[0] : source.AddParagraph();
        foot.Text = "FOOTREF";
        foot.AddFootnote("FOOTBODY");
        WordParagraph end = table ? source.Tables[0].Rows[0].Cells[0].AddParagraph() : source.AddParagraph();
        end.Text = "ENDREF";
        end.AddEndnote("ENDBODY");

        string text = ReadPdfText(source, native);
        Assert.Contains("FOOTREFC", text);
        Assert.Contains("ENDREFi", text);
        Assert.Contains("CFOOTBODY", text);
        Assert.Contains("iENDBODY", text);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void DefaultFootnoteAndEndnoteLabelsUseTheirDistinctFormats(bool native) {
        using WordDocument source = WordDocument.Create();
        source.AddParagraph("FOOTREF").AddFootnote("FOOTBODY");
        source.AddParagraph("ENDREF").AddEndnote("ENDBODY");

        string text = ReadPdfText(source, native);
        Assert.Contains("FOOTREF1", text);
        Assert.Contains("ENDREFi", text);
        Assert.Contains("1FOOTBODY", text);
        Assert.Contains("iENDBODY", text);
    }

    private static string ReadPdfText(WordDocument source, bool native) {
        using WordDocument restored = WordDocument.Load(new MemoryStream(
            source.ToBytes(native ? WordFileFormat.Doc : WordFileFormat.Docx)));
        using var pdf = PdfPigDocument.Open(restored.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = { FontFamily = "Arial" }
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        return Regex.Replace(string.Concat(pdf.GetPages().Select(page => page.Text)), @"\s+", "");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SectionRestartUsesRepeatedLabelsWithoutLosingReferenceIdentity(bool restart) {
        using WordDocument source = WordDocument.Create();
        WordNoteNumberRestart policy = restart ? WordNoteNumberRestart.EachSection : WordNoteNumberRestart.Continuous;
        source.Sections[0].AddFootnoteProperties(WordNumberFormat.UpperLetter,
            WordFootnotePosition.PageBottom, policy, startNumber: 3);
        source.AddParagraph("FIRSTREF").AddFootnote("FIRSTBODY");
        WordSection second = source.AddSection();
        second.AddFootnoteProperties(WordNumberFormat.UpperLetter,
            WordFootnotePosition.PageBottom, policy, startNumber: 3);
        second.AddParagraph("SECONDREF").AddFootnote("SECONDBODY");

        string text = ReadPdfText(source, false);
        Assert.Contains("FIRSTREFC", text);
        Assert.Contains("CFIRSTBODY", text);
        Assert.Contains("SECONDREF" + (restart ? "C" : "D"), text);
        Assert.Contains((restart ? "C" : "D") + "SECONDBODY", text);
    }

    [Fact]
    public void FirstNoteAfterAnEmptySectionUsesTheContainingSectionsStart() {
        using WordDocument source = WordDocument.Create();
        source.AddParagraph("INTRODUCTION");
        WordSection section = source.AddSection();
        section.AddFootnoteProperties(WordNumberFormat.UpperLetter,
            WordFootnotePosition.PageBottom, WordNoteNumberRestart.Continuous, startNumber: 3);
        section.AddParagraph("FOOTREF").AddFootnote("FOOTBODY");
        string text = ReadPdfText(source, false);
        Assert.Contains("FOOTREFC", text);
        Assert.Contains("CFOOTBODY", text);
    }

    [Fact]
    public void PageRestartOfEndnotesIsReportedWithTheRenderedResult() {
        using WordDocument source = WordDocument.Create();
        source.Sections[0].AddEndnoteProperties(WordNumberFormat.UpperLetter,
            WordEndnotePosition.DocumentEnd, WordNoteNumberRestart.EachPage, startNumber: 3);
        source.AddParagraph("ENDREF").AddEndnote("ENDBODY");
        var result = source.ConvertToPdfWithEvidence(new WordPdfExportOptions { IncludePageNumbers = false });
        Assert.Contains(result.Report.Warnings, warning => warning.Code == "native-note-page-restart-approximated");
        using var pdf = PdfPigDocument.Open(result.Value.ToBytes());
        Assert.Contains("ENDREFC", Regex.Replace(pdf.GetPage(1).Text, @"\s+", ""));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void LetterNotesAfterZUseWordsRepeatedLetterSequence(bool native) {
        using WordDocument source = WordDocument.Create();
        source.Sections[0].AddFootnoteProperties(WordNumberFormat.LowerLetter,
            WordFootnotePosition.PageBottom, WordNoteNumberRestart.Continuous, startNumber: 28);
        source.Sections[0].AddEndnoteProperties(WordNumberFormat.UpperLetter,
            WordEndnotePosition.DocumentEnd, WordNoteNumberRestart.Continuous, startNumber: 28);
        source.AddParagraph("FOOTREF").AddFootnote("FOOTBODY");
        source.AddParagraph("ENDREF").AddEndnote("ENDBODY");
        string text = ReadPdfText(source, native);
        Assert.Contains("FOOTREFbb", text);
        Assert.Contains("ENDREFBB", text);
        Assert.Contains("bbFOOTBODY", text);
        Assert.Contains("BBENDBODY", text);
    }
}
