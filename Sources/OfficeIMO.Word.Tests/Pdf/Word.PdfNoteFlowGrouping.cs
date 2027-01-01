using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void SaveAsPdf_FallbackNoteStoriesKeepOneSeparatorAndSourceOrderWithinEachKind(bool sectionEnd) {
        using WordDocument source = CreateFootnoteDiagnosticDocument();
        source.AddEndnoteProperties(position: sectionEnd ? WordEndnotePosition.SectionEnd : WordEndnotePosition.DocumentEnd);

        source.AddParagraph("REFALPHA").AddFootnote("FOOTFIRST");
        source.AddParagraph("REFBETA").AddEndnote("ENDFIRST");
        source.AddParagraph("REFGAMMA").AddFootnote("FOOTSECOND");
        source.AddParagraph("REFDELTA").AddEndnote("ENDSECOND");
        source.AddParagraph("BODYTAIL");
        ConfigureMixedNoteFlowSeparators(source);
        // A field without an end keeps the notes of its section out of the foot of the page.
        WordPartXml.EditFootnotes(source, notes => notes.Descendants<W.Paragraph>().Last().AppendChild(
            new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.Begin })));
        Assert.Empty(source.ValidateDocument());

        // Import the saved DOCX through the ordinary conversion boundary; the
        // flow fallback must remain explicit rather than become a native
        // page-placement fidelity assertion.
        byte[] input = source.ToBytes();
        using WordDocument document = WordDocument.Load(new MemoryStream(input));
        Assert.Empty(document.ValidateDocument());
        W.Document main = WordPartXml.Document(document);
        string documentBefore = main.OuterXml;
        string footnotesBefore = WordPartXml.Footnotes(document)!.OuterXml;
        string endnotesBefore = WordPartXml.Endnotes(document)!.OuterXml;
        var references = main.Descendants<W.FootnoteReference>()
            .Select(reference => "OfficeIMO.Footnote." + reference.Id!.Value)
            .Concat(main.Descendants<W.EndnoteReference>()
                .Select(reference => "OfficeIMO.Endnote." + reference.Id!.Value)).ToArray();

        var result = document.ConvertToPdfWithEvidence(FootnoteDiagnosticOptions());
        for (int serialization = 0; serialization < 2; serialization++) {
            byte[] bytes = result.ToBytes();
            using var pdf = PdfPigDocument.Open(bytes);
            string text = Regex.Replace(string.Concat(pdf.GetPages().Select(page => page.Text)), @"\s+", string.Empty);
            foreach (string token in new[] { "FOOTSEPARATOR", "ENDSEPARATOR", "FOOTFIRST", "FOOTSECOND", "ENDFIRST", "ENDSECOND" }) {
                Assert.Single(Regex.Matches(text, Regex.Escape(token)).Cast<Match>());
            }
            string[] order = { "BODYTAIL", "FOOTSEPARATOR", "FOOTFIRST", "FOOTSECOND", "ENDSEPARATOR", "ENDFIRST", "ENDSECOND" };
            for (int i = 1; i < order.Length; i++)
                Assert.True(text.IndexOf(order[i - 1], StringComparison.Ordinal) < text.IndexOf(order[i], StringComparison.Ordinal), text);
            // Grouping note stories must not alter the authored reference
            // positions or the independent numbering sequences.
            foreach (string marker in new[] { "REFALPHA1", "REFBETAi", "REFGAMMA2", "REFDELTAii" })
                Assert.Contains(marker, text, StringComparison.Ordinal);
            PdfDocumentInfo navigation = PdfInspector.Inspect(bytes);
            foreach (string destinationName in references) {
                PdfNamedDestination destination = Assert.Single(navigation.NamedDestinations, item => item.Name == destinationName);
                PdfLinkAnnotation link = Assert.Single(navigation.LinkAnnotations, item => item.DestinationName == destinationName);
                Assert.True(link.IsNamedDestinationLink);
                Assert.True(link.Width > 0D && link.Height > 0D);
                Assert.NotNull(destination.PageNumber);
                Assert.InRange(destination.PageNumber.Value, 1, pdf.NumberOfPages);
            }
        }
        Assert.Single(result.Warnings, warning => warning.Code == "native-footnote-placement-approximated");
        Assert.DoesNotContain(result.Warnings, warning => warning.Code == "native-note-flow-separator-omitted");
        Assert.Equal(documentBefore, WordPartXml.Document(document).OuterXml);
        Assert.Equal(footnotesBefore, WordPartXml.Footnotes(document)!.OuterXml);
        Assert.Equal(endnotesBefore, WordPartXml.Endnotes(document)!.OuterXml);
        Assert.Empty(document.ValidateDocument());
    }

    private static void ConfigureMixedNoteFlowSeparators(WordDocument document) {
        int footId = 0, endId = 0;
        WordPartXml.EditFootnotes(document, footnotes => {
            W.Footnote foot = footnotes.Elements<W.Footnote>()
                .Single(note => note.Type?.Value == W.FootnoteEndnoteValues.Separator);
            SetSeparatorText(foot, "FOOTSEPARATOR");
            footId = (int)foot.Id!.Value;
        });
        WordPartXml.EditEndnotes(document, endnotes => {
            W.Endnote? end = endnotes.Elements<W.Endnote>()
                .SingleOrDefault(note => note.Type?.Value == W.FootnoteEndnoteValues.Separator);
            if (end == null) {
                end = new W.Endnote { Id = -1, Type = W.FootnoteEndnoteValues.Separator };
                endnotes.PrependChild(end);
            }
            SetSeparatorText(end, "ENDSEPARATOR");
            endId = (int)end.Id!.Value;
        });
        WordPartXml.EditSettings(document, settings => {
            W.FootnoteDocumentWideProperties? footProperties = settings.GetFirstChild<W.FootnoteDocumentWideProperties>();
            if (footProperties == null) {
                footProperties = new W.FootnoteDocumentWideProperties();
                settings.AddChild(footProperties, true);
            }
            if (!footProperties.Elements<W.FootnoteSpecialReference>().Any(reference => reference.Id?.Value == footId))
                footProperties.Append(new W.FootnoteSpecialReference { Id = footId });
            W.EndnoteDocumentWideProperties? endProperties = settings.GetFirstChild<W.EndnoteDocumentWideProperties>();
            if (endProperties == null) {
                endProperties = new W.EndnoteDocumentWideProperties();
                settings.AddChild(endProperties, true);
            }
            if (!endProperties.Elements<W.EndnoteSpecialReference>().Any(reference => reference.Id?.Value == endId))
                endProperties.Append(new W.EndnoteSpecialReference { Id = endId });
        });

        static void SetSeparatorText(W.FootnoteEndnoteType note, string text) {
            note.RemoveAllChildren();
            note.Append(new W.Paragraph(new W.ParagraphProperties(new W.SpacingBetweenLines {
                Before = "0", After = "0", Line = "240", LineRule = W.LineSpacingRuleValues.Exact
            }), new W.Run(new W.Text(text))));
        }
    }
}
