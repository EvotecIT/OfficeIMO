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
    public void RepeatedAnnotationReadsChargeRichTextOnce() {
        // The two field values and the annotation each decode 32 bytes. There is no room for a second read.
        var document = PdfReadDocument.Open(BuildRichTextStreamPdf(), new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxTotalDecodedStreamBytes = 96 }
        });
        var page = Assert.Single(document.Pages);
        System.Threading.Tasks.Parallel.For(0, 16, index => {
            if (index % 2 == 0) {
                Assert.Equal(2, document.FormFields.Count);
            } else {
                var annotation = Assert.Single(page.GetAnnotations(), item => item.RichContents != null);
                Assert.Equal("Secret café", annotation.RichContentsPlainText);
            }
        });
        Assert.Equal(96L, document.DecodedStreamBudget.UsedBytes);
    }

    private static byte[] BuildRichTextStreamPdf() {
        // The XML is UTF-8 without a byte order mark, as rich text usually is.
        string rich = PdfEncoding.Latin1GetString(System.Text.Encoding.UTF8.GetBytes("<body><p>Secret café</p></body>"));
        return PdfEncoding.Latin1GetBytes($"""
            %PDF-1.7
            1 0 obj
            <</Type/Catalog/Pages 2 0 R/AcroForm<</Fields[6 0 R 7 0 R]>>>>
            endobj
            2 0 obj
            <</Type/Pages/Kids[3 0 R]/Count 1>>
            endobj
            3 0 obj
            <</Type/Page/Parent 2 0 R/MediaBox[0 0 200 200]/Annots[4 0 R 6 0 R 7 0 R]>>
            endobj
            4 0 obj
            <</Type/Annot/Subtype/Text/Rect[10 10 30 30]/RC 5 0 R>>
            endobj
            5 0 obj
            <</Length {rich.Length}>>
            stream
            {rich}
            endstream
            endobj
            6 0 obj
            <</Type/Annot/Subtype/Widget/FT/Tx/T(Rich)/V()/RV 5 0 R/Rect[10 50 90 70]>>
            endobj
            7 0 obj
            <</Type/Annot/Subtype/Widget/FT/Tx/T(Long)/V 5 0 R/Rect[10 80 90 100]>>
            endobj
            trailer
            <</Root 1 0 R/Size 8>>
            %%EOF
            """);
    }

    [Fact]
    public void RichTextStreamsAreSearchedAndVerificationReportsThoseTooLargeToRead() {
        byte[] pdf = BuildRichTextStreamPdf();
        var options = new PdfRedactionVerificationOptions { CheckRawPdfBytes = false, CheckEncodedPdfStrings = false, CheckDecodedPdfStreams = false, CheckManagedRendering = false };
        options.RemovedTextMarkers.Add("Secret café");

        Assert.Equal(new[] { "RemovedAnnotationMarker", "RemovedFormFieldMarker" }, PdfRedactionVerification.Verify(pdf, options).Issues.Select(static issue => issue.Feature));
        var limited = new PdfLoadOptions { Limits = new PdfReadLimits { MaxDecodedStreamBytes = 10 } };
        Assert.Equal("UninspectedText", Assert.Single(PdfRedactionVerification.Verify(pdf, options, limited).Issues).Feature);
        options.CheckDecodedPdfStreams = true;
        Assert.Contains(PdfRedactionVerification.Verify(pdf, options, limited).Issues, static issue => issue.Feature == "UninspectedText");

        using PdfDocument document = PdfDocument.Load(pdf);
        IReadOnlyList<PdfTextMatch> matches = document.TextEditor.Find("Secret", new PdfTextSearchOptions { Sources = All });
        Assert.Equal(PdfTextSearchSources.AnnotationText, matches[0].Source);
        Assert.Equal(new[] { "Rich", "Long" }, matches.Skip(1).Select(static match => match.FormField!.Name));
        Assert.Equal(PdfTextSearchSources.AnnotationText, document.TextEditor.Find("café", new PdfTextSearchOptions { Sources = All })[0].Source);

        // A value that can't be read is left out of an export, not reported as empty.
        Assert.Equal(new[] { "Rich", "Long" }, document.Forms.ExportData().Fields.Select(static field => field.Name));
        using PdfDocument unreadable = PdfDocument.Load(pdf, limited);
        Assert.Equal("Rich", Assert.Single(unreadable.Forms.ExportData().Fields).Name);

        // The two fields read 64 bytes together, which counts toward the limit for the whole document.
        using PdfDocument small = PdfDocument.Load(pdf, new PdfLoadOptions { Limits = new PdfReadLimits { MaxTotalDecodedStreamBytes = 40 } });
        Assert.Throws<OfficeLimitExceededException>(() => small.TextEditor.Find("Secret", new PdfTextSearchOptions { Sources = PdfTextSearchSources.FormFieldValues }));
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

    [Fact]
    public void SearchUsesTheSelectedOptionAndVerificationReadsOverriddenParentValues() {
        byte[] pdf = System.Text.Encoding.ASCII.GetBytes("""
            %PDF-1.7
            1 0 obj
            <</Type/Catalog/Pages 2 0 R/AcroForm<</Fields[4 0 R 6 0 R]>>>>
            endobj
            2 0 obj
            <</Type/Pages/Kids[3 0 R]/Count 1>>
            endobj
            3 0 obj
            <</Type/Page/Parent 2 0 R/MediaBox[0 0 200 200]/Annots[5 0 R 6 0 R]>>
            endobj
            4 0 obj
            <</FT/Tx/T(Person)/V(Secret)/Kids[5 0 R]>>
            endobj
            5 0 obj
            <</Type/Annot/Subtype/Widget/Parent 4 0 R/T(Name)/V(Public)/Rect[10 10 90 30]>>
            endobj
            6 0 obj
            <</Type/Annot/Subtype/Widget/FT/Ch/T(Pick)/V(x)/I[1]/Opt[[(x)(First)][(x)(Second)]]/Rect[10 50 90 90]>>
            endobj
            trailer
            <</Root 1 0 R/Size 7>>
            %%EOF
            """);
        using PdfDocument document = PdfDocument.Load(pdf);
        var fields = new PdfTextSearchOptions { Sources = PdfTextSearchSources.FormFieldValues };
        Assert.Equal("Pick", Assert.Single(document.TextEditor.Find("Second", fields)).FormField!.Name);
        Assert.Empty(document.TextEditor.Find("First", fields));

        var options = new PdfRedactionVerificationOptions { CheckRawPdfBytes = false, CheckEncodedPdfStrings = false, CheckDecodedPdfStreams = false };
        options.RemovedTextMarkers.Add("Secret");
        Assert.Contains(PdfRedactionVerification.Verify(pdf, options).Issues, static issue => issue.Feature == "RemovedFormFieldMarker");
    }

    private static string Corpus(string name) =>
        Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Pdf", "IndependentCorpus", name);
}
