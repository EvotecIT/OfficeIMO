using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfTextSearchSourceTests {
    private const PdfTextSearchSources All = PdfTextSearchSources.PageText | PdfTextSearchSources.AnnotationText | PdfTextSearchSources.FormFieldValues;

    [Fact]
    public void FindSaysWhichPartOfAnIndependentFileHoldsEachMatch() {
        using PdfDocument form = PdfDocument.Load(Corpus("qpdf-form-utf8-appearances.pdf"));
        Assert.Empty(form.TextEditor.Find("Salad", new PdfTextSearchOptions { MatchCase = true, Sources = PdfTextSearchSources.PageText }).Where(static match => match.Source != PdfTextSearchSources.PageText));
        PdfTextMatch note = Assert.Single(form.TextEditor.Find("salad", new PdfTextSearchOptions { Sources = PdfTextSearchSources.AnnotationText }));
        Assert.Equal((PdfTextSearchSources.AnnotationText, "Text", 1), (note.Source, note.Annotation!.Subtype, note.PageNumber));
        Assert.Null(note.FormField);
        PdfTextMatch value = Assert.Single(form.TextEditor.Find("abcde", new PdfTextSearchOptions { Sources = PdfTextSearchSources.FormFieldValues }));
        Assert.Equal((PdfTextSearchSources.FormFieldValues, "text", 1), (value.Source, value.FormField!.Name, value.PageNumber));
        Assert.True(value.Width > 0D && value.VisualBounds.TopRight.X > value.VisualBounds.TopLeft.X);

        using PdfDocument highlighted = PdfDocument.Load(Corpus("pdf20-utf8-annotation.pdf"));
        Assert.Equal("Highlight", Assert.Single(highlighted.TextEditor.Find("\u0E44\u0E2E\u0E44\u0E25\u0E15\u0E4C", new PdfTextSearchOptions { Sources = PdfTextSearchSources.AnnotationText })).Annotation!.Subtype);
    }

    [Fact]
    public void FindOrdersSourcesWithinAPageAndOnlyPageTextCanBeReplaced() {
        using PdfDocument document = PdfDocument.Load(PdfDocument.Create()
            .Paragraph(static text => text.AddText("Ticket 4711")).TextAnnotation("Ask about 4711, not 47110").TextField("Id", value: "4711").ToBytes());
        var options = new PdfTextSearchOptions { WholeWords = true, Sources = All };

        IReadOnlyList<PdfTextMatch> matches = document.TextEditor.Find("4711", options);

        Assert.Equal(new[] { PdfTextSearchSources.PageText, PdfTextSearchSources.AnnotationText, PdfTextSearchSources.FormFieldValues }, matches.Select(static match => match.Source));
        Assert.Equal(PdfTextSearchSources.PageText, Assert.Single(document.TextEditor.Find("4711")).Source);
        Assert.Throws<NotSupportedException>(() => document.TextEditor.ReplaceAll("4711", "0000", options));
        Assert.Throws<NotSupportedException>(() => document.TextEditor.Replace(matches[2], "0000"));
    }

    [Fact]
    public void RedactionVerificationReportsMarkersLeftInAnnotationsAndFieldValues() {
        byte[] pdf = PdfDocument.Create().TextAnnotation("Call Ada\nLovelace").TextField("Owner", value: "Grace Hopper").ToBytes();
        var options = new PdfRedactionVerificationOptions { MatchCase = false, CheckRawPdfBytes = false, CheckEncodedPdfStrings = false, CheckDecodedPdfStreams = false };
        options.RemovedTextMarkers.Add("Ada Lovelace");
        options.RemovedTextMarkers.Add("grace hopper");
        options.RemovedTextMarkers.Add("Absent");

        PdfRedactionVerificationReport report = PdfRedactionVerification.Verify(pdf, options);

        Assert.Equal(new[] { "RemovedAnnotationMarker:Ada Lovelace", "RemovedFormFieldMarker:grace hopper" },
            report.Issues.Where(static issue => issue.Feature is "RemovedAnnotationMarker" or "RemovedFormFieldMarker").Select(static issue => issue.Feature + ":" + issue.Marker));
    }

    private static string Corpus(string name) =>
        Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Pdf", "IndependentCorpus", name);
}
