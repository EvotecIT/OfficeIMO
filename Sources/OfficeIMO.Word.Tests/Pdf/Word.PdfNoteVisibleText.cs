using OfficeIMO.OpenXml.Internal;
using DocumentFormat.OpenXml;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData(WordPdfMarkupView.Final)]
    [InlineData(WordPdfMarkupView.Inline)]
    public void SaveAsPdf_BodyAndEndnotesFollowTheSelectedRevisionView(WordPdfMarkupView view) {
        using WordDocument source = CreateFootnoteDiagnosticDocument();
        source.AddParagraph("BODYREFERENCE").Edit(body => AppendNoteRevisionVisibilityProbe(body, "BODY", firstRevisionId: 100));
        source.AddParagraph("ENDREFERENCE").AddEndnote("ENDVISIBLE");
        WordPartXml.EditEndnotes(source, endnotes => {
            W.Paragraph note = endnotes.Elements<W.Endnote>().Single(item => item.Id?.Value > 0).Elements<W.Paragraph>().Single();
            AppendNoteRevisionVisibilityProbe(note, "END", firstRevisionId: 200);
        });
        Assert.Empty(source.ValidateDocument());

        using WordDocument document = WordDocument.Load(new MemoryStream(source.ToBytes()));
        Assert.Empty(document.ValidateDocument());
        string bodyBefore = WordPartXml.Document(document).OuterXml;
        string notesBefore = WordPartXml.Endnotes(document)!.OuterXml;
        Assert.Equal("BODYREFERENCEBODYKEPT", WordParagraph.ReadVisibleText(WordNodeXml.Node(WordPartXml.Body(document).Elements<W.Paragraph>().First())));
        var options = FootnoteDiagnosticOptions();
        options.Markup = view;
        var result = document.ConvertToPdfWithEvidence(options);

        for (int serialization = 0; serialization < 2; serialization++) {
            using var pdf = PdfPigDocument.Open(result.ToBytes());
            string text = string.Concat(pdf.GetPages().Select(page => page.Text));
            foreach (string visible in new[] { "BODYREFERENCE", "BODYKEPT", "ENDREFERENCE", "ENDVISIBLE", "ENDKEPT" })
                Assert.Single(System.Text.RegularExpressions.Regex.Matches(text, visible));
            foreach (string revision in new[] { "BODYDELETEDSENTINEL", "BODYMOVEDFROMSENTINEL", "ENDDELETEDSENTINEL", "ENDMOVEDFROMSENTINEL" }) {
                if (view == WordPdfMarkupView.Final) Assert.DoesNotContain(revision, text, StringComparison.Ordinal);
                else Assert.Contains(revision, text, StringComparison.Ordinal);
            }
            Assert.DoesNotContain(result.Warnings, warning => warning.Code == "native-footnote-placement-approximated");
        }
        Assert.Equal(bodyBefore, WordPartXml.Document(document).OuterXml);
        Assert.Equal(notesBefore, WordPartXml.Endnotes(document)!.OuterXml);
        Assert.Empty(document.ValidateDocument());
    }

    [Theory]
    [InlineData(WordPdfMarkupView.AllMarkup, true)]
    [InlineData(WordPdfMarkupView.Final, false)]
    public void SaveAsPdf_DeletedCachedFieldKeepsTheNoteOnItsReferencePage(WordPdfMarkupView view, bool showDeletion) {
        using WordDocument source = CreateFootnoteDiagnosticDocument();
        source.AddParagraph("REFERENCE").AddFootnote("NOTEBODY");
        source.AddPageBreak();
        source.AddParagraph("LATERBODY");
        WordPartXml.EditFootnotes(source, footnotes => {
            W.Paragraph note = footnotes.Elements<W.Footnote>().Single(item => item.Id?.Value > 0).Elements<W.Paragraph>().Single();
            note.Append(new W.DeletedRun(
                new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.Begin }),
                new W.Run(new W.DeletedFieldCode("ADDIN HIDDENINSTRUCTION")),
                new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.Separate }),
                new W.Run(new W.DeletedText("OLDCITATION")),
                new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.End })) {
                Id = "1", Author = "OfficeIMO Tests"
            });
        });
        Assert.Empty(source.ValidateDocument());
        var options = FootnoteDiagnosticOptions();
        options.Markup = view;
        var result = source.ConvertToPdfWithEvidence(options);
        using var pdf = PdfPigDocument.Open(result.ToBytes());
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Contains("NOTEBODY", pdf.GetPage(1).Text);
        Assert.Contains("LATERBODY", pdf.GetPage(2).Text);
        Assert.Equal(showDeletion, pdf.GetPage(1).Text.Contains("OLDCITATION"));
        Assert.DoesNotContain("HIDDENINSTRUCTION", string.Concat(pdf.GetPages().Select(page => page.Text)));
        Assert.DoesNotContain(result.Warnings, warning => warning.Code == "native-footnote-placement-approximated");
    }

    [Fact]
    public void SaveAsPdf_ComplexFieldFootnoteFallbackRetainsCachedDisplayWithoutInstructionsOrRemovedRevisions() {
        using WordDocument source = CreateFootnoteDiagnosticDocument();
        source.AddParagraph("FOOTREFERENCE").AddFootnote("FOOTVISIBLE");
        WordPartXml.EditFootnotes(source, footnotes => {
            W.Paragraph note = footnotes.Elements<W.Footnote>().Single(item => item.Id?.Value > 0).Elements<W.Paragraph>().Single();
            AppendNoteRevisionVisibilityProbe(note, "FOOT", firstRevisionId: 300);
            note.Append(new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.Begin }),
                new W.Run(new W.FieldCode(" PRIVATE FOOTINSTRUCTIONSENTINEL ") { Space = SpaceProcessingModeValues.Preserve }),
                new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.Separate }),
                new W.Run(new W.Text("FOOTCACHEDDISPLAY")),
                new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.End }));
        });
        Assert.Empty(source.ValidateDocument());

        using WordDocument document = WordDocument.Load(new MemoryStream(source.ToBytes()));
        Assert.Empty(document.ValidateDocument());
        string bodyBefore = WordPartXml.Document(document).OuterXml;
        string notesBefore = WordPartXml.Footnotes(document)!.OuterXml;
        var result = document.ConvertToPdfWithEvidence(FootnoteDiagnosticOptions());

        for (int serialization = 0; serialization < 2; serialization++) {
            using var pdf = PdfPigDocument.Open(result.ToBytes());
            string text = string.Concat(pdf.GetPages().Select(page => page.Text));
            foreach (string visible in new[] { "FOOTREFERENCE", "FOOTVISIBLE", "FOOTKEPT", "FOOTCACHEDDISPLAY" })
                Assert.Single(System.Text.RegularExpressions.Regex.Matches(text, visible));
            foreach (string removed in new[] { "FOOTDELETEDSENTINEL", "FOOTMOVEDFROMSENTINEL", "FOOTINSTRUCTIONSENTINEL", "PRIVATE" })
                Assert.DoesNotContain(removed, text, StringComparison.Ordinal);
            Assert.Single(result.Warnings, warning => warning.Code == "native-footnote-placement-approximated");
            Assert.True(result.HasLoss);
            Assert.ThrowsAny<OfficeConversionException>(() => result.ThrowIfLoss());
        }
        Assert.Equal(bodyBefore, WordPartXml.Document(document).OuterXml);
        Assert.Equal(notesBefore, WordPartXml.Footnotes(document)!.OuterXml);
        Assert.Empty(document.ValidateDocument());
    }

    private static void AppendNoteRevisionVisibilityProbe(W.Paragraph paragraph, string prefix, int firstRevisionId) {
        DateTime revisionDate = new(2026, 10, 20, 0, 0, 0, DateTimeKind.Utc);
        paragraph.Append(new W.DeletedRun(new W.Run(new W.DeletedText(prefix + "DELETEDSENTINEL"))) {
            Id = firstRevisionId.ToString(System.Globalization.CultureInfo.InvariantCulture), Author = "OfficeIMO Tests", Date = revisionDate
        }, new W.MoveFromRun(new W.Run(new W.Text(prefix + "MOVEDFROMSENTINEL"))) {
            Id = (firstRevisionId + 1).ToString(System.Globalization.CultureInfo.InvariantCulture), Author = "OfficeIMO Tests", Date = revisionDate
        }, new W.Run(new W.Text(prefix + "KEPT")));
    }
}
