using OfficeIMO;
using OfficeIMO.Epub;
using OfficeIMO.Word;
using OfficeIMO.OpenDocument;
using OfficeIMO.Workflows;
using System.Text;

internal static class ManuscriptImportFixtures {
    internal static async Task<(Dictionary<string, EpubPublication> Imports, Dictionary<string, byte[]> Catalog)> CreateAsync() {
        using var word = WordDocument.Create();
        word.Properties.Title = "Word manuscript";
        word.Properties.Author = "OfficeIMO";
        word.AddParagraph("Opening").Style(WordParagraphStyle.Heading1);
        word.AddParagraph("This chapter has a note.").AddFootnote("A note from the Word manuscript.");
        word.AddParagraph("Closing").Style(WordParagraphStyle.Heading1);
        word.AddParagraph("The end of the manuscript.");

        const string markdown = """
            ---
            title: Markdown manuscript
            ---
            # Opening

            [Next chapter](#closing) and a note.[^source]

            # Closing

            The end of the manuscript.

            [^source]: A note from the Markdown manuscript.
            """;
        const string html = """
            <!DOCTYPE html>
            <html lang="en"><head><title>HTML manuscript</title></head><body>
            <h1>Opening</h1><p><a href="#closing">Next chapter</a></p>
            <h1 id="closing">Closing</h1><p>The end of the manuscript.</p>
            </body></html>
            """;

        var publications = new Dictionary<string, EpubPublication>(StringComparer.Ordinal);
        var catalog = new Dictionary<string, byte[]>(StringComparer.Ordinal);
        OfficeWorkflow.RegisterConversions();
        await AddAsync("word", ".docx", OfficeDocumentFormat.Word, word.ToBytes());
        await AddAsync("markdown", ".md", OfficeDocumentFormat.Markdown, Encoding.UTF8.GetBytes(markdown));
        await AddAsync("html", ".html", OfficeDocumentFormat.Html, Encoding.UTF8.GetBytes(html));
        byte[] text = Encoding.Unicode.GetPreamble().Concat(Encoding.Unicode.GetBytes(
            "Chapter I: Arrival\r\n\r\nCafé at the river.\r\n\r\nChapter II: Return\r\n\r\nThe end.")).ToArray();
        await AddAsync("txt", ".txt", OfficeDocumentFormat.Text, text, "Plain-text manuscript");
        byte[] rtf = Encoding.ASCII.GetBytes(
            @"{\rtf1\ansi{\info{\title RTF manuscript}{\author OfficeIMO}}A {\b formatted} manuscript.\par}");
        await AddAsync("rtf", ".rtf", OfficeDocumentFormat.Rtf, rtf, expectedChapters: 1);

        using var odt = OdtDocument.Create();
        odt.Properties.Title = "OpenDocument manuscript";
        odt.AddHeading("Opening");
        odt.AddParagraph("The opening from OpenDocument.");
        odt.AddHeading("Closing");
        odt.AddParagraph("The end from OpenDocument.");
        using var odtBytes = new MemoryStream();
        await odt.SaveAsync(odtBytes);
        await AddAsync("odt", ".odt", OfficeDocumentFormat.OpenDocument, odtBytes.ToArray(),
            expectedLoss: "section-layout-flattened");
        return (publications, catalog);

        async Task AddAsync(string format, string extension, OfficeDocumentFormat sourceFormat, byte[] bytes, string? title = null, int expectedChapters = 2,
            string? expectedLoss = null) {
            var options = new EpubManuscriptOptions { Title = title, Identifier = "urn:officeimo:fixture:manuscript:" + format };
            OfficeConversionResult<EpubPublication, EpubManuscriptReport> result;
            using (var source = new MemoryStream(bytes, writable: false)) result = await BookManuscriptImporter.LoadAsync(source, "manuscript" + extension, options);
            VerifyReport(result.Report, expectedLoss);
            EpubPublication publication = result.Value;
            if (publication.Spine.Count != expectedChapters) throw new InvalidDataException("Unexpected chapter count in the " + format + " manuscript.");
            publication.AccessibilityMetadata(new EpubAccessibilityMetadata {
                AccessModes = ["textual"],
                SufficientAccessModes = [new[] { "textual" }],
                Features = ["structuralNavigation", "tableOfContents"],
                Hazards = ["none"]
            });
            publications.Add("manuscript-" + format, publication);

            using var input = new MemoryStream(bytes, writable: false);
            using var output = new MemoryStream();
            OfficeConversionReport report = await OfficeConverter.ConvertAsync(input, sourceFormat, output, OfficeDocumentFormat.Epub,
                new OfficeConversionOptions {
                    SourceName = "manuscript" + extension,
                    RouteOptions = new OfficeWorkflowRouteOptions { EpubManuscript = options }
                });
            VerifyReport(report, expectedLoss);
            catalog.Add("catalog-manuscript-" + format, output.ToArray());
        }
    }

    private static void VerifyReport(OfficeConversionReport report, string? expectedLoss) {
        if (expectedLoss == null) {
            report.ThrowIfLoss();
            return;
        }
        var losses = report.Diagnostics.Where(diagnostic => diagnostic.LossKind != OfficeConversionLossKind.None).ToArray();
        if (losses.Length == 0 || losses.Any(diagnostic =>
            diagnostic.Code != expectedLoss || diagnostic.LossKind == OfficeConversionLossKind.Failure))
            throw new InvalidDataException("Unexpected manuscript conversion findings: " + string.Join(", ", losses.Select(item => item.Code)));
    }
}
