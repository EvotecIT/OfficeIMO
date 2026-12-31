using System.Globalization;
using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Email;
using OfficeIMO.Ocr;
using OfficeIMO.Pdf;
using OfficeIMO.Reader;
using OfficeIMO.Reader.Email;
using OfficeIMO.Reader.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ReaderPdfContentLossTests {
    private const string Helvetica = "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>";

    [Theory]
    [InlineData(ReaderProjection.Full)]
    [InlineData(ReaderProjection.TextAndMetadata)]
    [InlineData(ReaderProjection.Text)]
    public void FilledFormValuesAreReadOnceAtTheirPlaceWithoutPasswords(ReaderProjection projection) {
        OfficeDocumentReadResult result = Read(CreateForm(), projection);

        string text = result.GetText();
        int[] positions = new[] { "Name:", "Ann Example", "Country:", "Poland", "Closing line" }
            .Select(part => text.IndexOf(part, StringComparison.Ordinal)).ToArray();
        Assert.DoesNotContain(-1, positions);
        Assert.Equal(positions.OrderBy(static position => position), positions);
        Assert.Equal(positions[1], text.LastIndexOf("Ann Example", StringComparison.Ordinal));
        Assert.Contains("Shown twice", text);
        Assert.Equal(text.IndexOf("Shown twice", StringComparison.Ordinal), text.LastIndexOf("Shown twice", StringComparison.Ordinal));
        Assert.Contains("Eve", text.Split('\n').Select(static line => line.Trim()));
        Assert.DoesNotContain("Concealed", text);
        // The whole result, including Markdown, form fields, and metadata, must not carry the password.
        Assert.DoesNotContain("hunter2", result.ToJson());
    }

    [Theory]
    [InlineData(ReaderProjection.Full, null)]
    [InlineData(ReaderProjection.TextAndMetadata, null)]
    [InlineData(ReaderProjection.Full, "42")]
    public void UnreadablePageKeepsItsNumberAndIsReported(ReaderProjection projection, string? damagedPage) {
        byte[] pdf = BuildPdf("<< /Type /Catalog /Pages 2 0 R >>", "<< /Type /Pages /Kids [3 0 R 5 0 R 6 0 R] /Count 3 >>",
            Page(7), Helvetica, damagedPage, Page(8), Stream(Line("First page", 700)), Stream(Line("Third page", 700)));

        OfficeDocumentReadResult result = Read(pdf, projection);

        Assert.Equal(new int?[] { 1, 2, 3 }, result.Pages.Select(static page => page.Number));
        Assert.Equal(3, Assert.Single(result.Chunks, chunk => chunk.Text.Contains("Third page")).Location.PageNumber);
        OfficeDocumentDiagnostic report = Assert.Single(result.Diagnostics, item => item.Code == "pdf-page-unreadable");
        Assert.Equal(2, report.Location!.PageNumber);
    }

    [Fact]
    public void TextWithoutAUnicodeMappingIsReportedWithItsPage() {
        const string content = "BT /F2 12 Tf 72 700 Td <00210022> Tj ET BT /F1 12 Tf 72 600 Td (Visible) Tj ET";
        byte[] pdf = BuildPdf("<< /Type /Catalog /Pages 2 0 R >>", "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 5 0 R /Resources << /Font << /F1 4 0 R /F2 6 0 R >> >> >>",
            Helvetica, Stream(content),
            "<< /Type /Font /Subtype /Type0 /BaseFont /ABCDEF+Example /Encoding /Identity-H /DescendantFonts [7 0 R] >>",
            "<< /Type /Font /Subtype /CIDFontType2 /BaseFont /ABCDEF+Example /CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> /FontDescriptor 8 0 R >>",
            "<< /Type /FontDescriptor /FontName /ABCDEF+Example /Flags 4 >>");

        OfficeDocumentReadResult result = Read(pdf, ReaderProjection.Full);

        Assert.Contains("Visible", result.GetText());
        OfficeDocumentDiagnostic report = Assert.Single(result.Diagnostics, item => item.Code == "pdf-page-unmappable-text");
        Assert.Equal(1, report.Location!.PageNumber);
        Assert.Contains("/F2", report.Message);
    }

    [Theory]
    [InlineData(false, true)]
    [InlineData(true, true)]
    [InlineData(false, false)]
    [InlineData(true, false)]
    public async Task ScanTilesAreRecognizedInOrderAndPlacedAtTheirPage(bool attached, bool chunkByPage) {
        // The first page shows two scans, one above the other; the second page has its own text.
        byte[] pdf = BuildPdf("<< /Type /Catalog /Pages 2 0 R >>", "<< /Type /Pages /Kids [3 0 R 5 0 R] /Count 2 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 6 0 R /Resources << /XObject << /Lower 8 0 R /Upper 9 0 R >> >> >>",
            Helvetica, Page(7),
            Stream("q 612 0 0 396 0 0 cm /Lower Do Q q 612 0 0 200 0 592 cm /Upper Do Q"),
            Stream(Line("Second page", 700)), Image('A'), Image('z'));
        OfficeDocumentReadResult source = attached ? ReadAttached(pdf, chunkByPage)
            : PdfReaderAdapter.ReadDocument(pdf, "document.pdf", pdfOptions: new ReaderPdfOptions { ChunkByPage = chunkByPage });
        var engine = new DelegateOcrEngine("fixture", (request, _) => Task.FromResult(new OcrResult {
            Text = request.Region!.Y > 0 ? "Upper half" : "Lower half"
        }));

        OfficeDocumentReadResult result = (await source.ApplyOcrTreeAsync(engine)).Document;

        foreach (string text in new[] { result.GetText(), result.Markdown!, string.Join("\n", result.Chunks.Select(static chunk => chunk.Text)) }) {
            int[] positions = new[] { "Upper half", "Lower half", "Second page" }
                .Select(part => text.IndexOf(part, StringComparison.Ordinal)).ToArray();
            Assert.DoesNotContain(-1, positions);
            Assert.Equal(positions.OrderBy(static position => position), positions);
        }
        Assert.DoesNotContain(result.Diagnostics, static item => item.Code == "ocr-needed");
    }

    [Theory]
    [InlineData(true, 8000, false)]
    [InlineData(true, 8000, true)]
    // One chunk for the whole document, and one that is cut inside a page.
    [InlineData(false, 8000, false)]
    [InlineData(false, 8000, true)]
    [InlineData(false, 30, false)]
    [InlineData(false, 30, true)]
    public void RecognizedTextStandsAtEachSelectionOfItsPage(bool chunkByPage, int maxChars, bool lastPageFirst) {
        OfficeDocumentReadResult result = ReadSelectedTwice(new ReaderPdfOptions { ChunkByPage = chunkByPage }, new ReaderOptions { MaxChars = maxChars });
        string[] candidates = result.OcrCandidates.Select(static candidate => candidate.Id).ToArray();
        OfficeDocumentOcrTextResult[] texts = candidates.Select(static (id, index) => new OfficeDocumentOcrTextResult { CandidateId = id, Text = "Scan " + (index + 1) }).ToArray();

        if (!lastPageFirst) result = result.ApplyOcrResults(texts).Document;
        else foreach (OfficeDocumentOcrTextResult recognized in Enumerable.Reverse(texts)) result = result.ApplyOcrResults(new[] { recognized }).Document;

        const string expected = "FirstpageScan1SecondpageScan2FirstpageScan3";
        Assert.Equal(expected, Letters(result.Markdown!));
        string text = Letters(string.Concat(result.Chunks.Select(static chunk => chunk.Text)));
        // Parts of a document hold more of its text than of its Markdown, and the place in the Markdown counts.
        if (maxChars < 8000) Assert.Equal("FirstpageSecondpageFirstpage", System.Text.RegularExpressions.Regex.Replace(text, "Scan[1-3]", string.Empty));
        else Assert.Equal(expected, text);
        Assert.Equal(expected, Letters(string.Concat(result.Chunks.Select(static chunk => chunk.Markdown))));
        Assert.Equal(expected, Letters(string.Concat(result.Blocks.Select(static block => block.Text))));
        Assert.Equal(expected, Letters(string.Concat(result.Pages.SelectMany(static page => page.Blocks).Select(static block => block.Text))));
        Assert.Equal(new int?[] { 1, 2, 1 }, result.Blocks.Where(static block => block.Kind == "ocr-text").Select(static block => block.Location.PageNumber));

        static string Letters(string text) => string.Concat(System.Text.RegularExpressions.Regex.Replace(text, @"\[Image[^\]]*\]", string.Empty).Where(static character => !char.IsWhiteSpace(character)));
    }

    [Theory]
    // The text projection reports the pages without candidates to recognize.
    [InlineData(ReaderProjection.TextAndMetadata, 0, new[] { "1/0", "2/1", "1/2" })]
    [InlineData(ReaderProjection.Full, 0, new[] { "1/0", "2/1", "1/2" })]
    [InlineData(ReaderProjection.Full, 1, new[] { "2/1", "1/2" })]
    // The other part of the first page is still not recognized.
    [InlineData(ReaderProjection.Full, 1, new[] { "1/0", "2/1", "1/2" }, "q 0 500 612 200 re W n 612 0 0 500 0 200 cm /Upper Do Q q 0 200 612 200 re W n 612 0 0 500 0 200 cm /Upper Do Q")]
    [InlineData(ReaderProjection.Full, 3, new string[0])]
    public void EveryPageThatIsNotRecognizedKeepsOneWarning(ReaderProjection projection, int recognized, string[] expected, string? scans = null) {
        OfficeDocumentReadResult source = ReadSelectedTwice(new ReaderPdfOptions(), new ReaderOptions { Projection = projection }, scans);

        OfficeDocumentReadResult result = source.ApplyOcrResults(source.OcrCandidates.Take(recognized)
            .Select(static candidate => new OfficeDocumentOcrTextResult { CandidateId = candidate.Id, Text = "Recognized" })).Document;

        Assert.Equal(expected, result.Diagnostics.Where(static item => item.Code == "ocr-needed")
            .Select(static item => item.Location!.PageNumber + "/" + item.Location.SourceBlockIndex));
    }

    /// <summary>Reads pages 1, 2 and 1 again of a file whose pages have a line of text above and a scan below.</summary>
    private static OfficeDocumentReadResult ReadSelectedTwice(ReaderPdfOptions options, ReaderOptions readerOptions, string? scans = null) {
        scans ??= "q 612 0 0 500 0 200 cm /Upper Do Q";
        byte[] pdf = BuildPdf("<< /Type /Catalog /Pages 2 0 R >>", "<< /Type /Pages /Kids [3 0 R 5 0 R] /Count 2 >>",
            MixedPage(6), Helvetica, MixedPage(7), Stream(Line("First page", 20) + scans), Stream(Line("Second page", 20) + scans), Image('A'));
        options.IncludeMixedPageOcrCandidates = options.AllowPartialPageResults = true;
        options.LoadOptions = new PdfLoadOptions { PageSelector = OfficePageSelector.From(1, 2, 1) };
        return PdfReaderAdapter.ReadDocument(pdf, "document.pdf", readerOptions, options);
    }

    [Fact]
    public void AHeadingThatWrapsIsOneBlock() {
        byte[] pdf = BuildPdf("<< /Type /Catalog /Pages 2 0 R /MarkInfo << /Marked true >> /StructTreeRoot 6 0 R >>", "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 5 0 R /StructParents 0 /Resources << /Font << /F1 4 0 R >> >> >>", Helvetica,
            Stream("/H1 << /MCID 0 >> BDC BT /F1 24 Tf 72 700 Td (Quarterly review of) Tj 0 -28 Td (regional programmes) Tj ET EMC\n/P << /MCID 1 >> BDC " + Line("Body text", 600) + "EMC"),
            "<< /Type /StructTreeRoot /K [7 0 R 8 0 R] /ParentTree 9 0 R /ParentTreeNextKey 1 >>", "<< /Type /StructElem /S /H1 /P 6 0 R /Pg 3 0 R /K 0 >>",
            "<< /Type /StructElem /S /P /P 6 0 R /Pg 3 0 R /K 1 >>", "<< /Nums [0 [7 0 R 8 0 R]] >>");

        OfficeDocumentReadResult result = Read(pdf, ReaderProjection.Full);

        Assert.Equal(new[] { "heading:Quarterly review of regional programmes", "text-block:Body text" },
            result.Blocks.Select(static block => block.Kind + ":" + block.Text));
    }

    [Theory]
    [InlineData(1)]
    [InlineData(3)]
    [InlineData(4)]
    public void SplitMarkdownKeepsCharactersOutsideTheBasicPlaneWhole(int maxChars) {
        const string text = "a\U0001F600\U0001F601b\U0001F602\U0001F603";
        byte[] pdf = BuildPdf("<< /Type /Catalog /Pages 2 0 R >>", "<< /Type /Pages /Kids [3 0 R] /Count 1 >>", Page(5),
            "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /ToUnicode 6 0 R >>", Stream(Line("aBCbDE", 700)),
            Stream("1 begincodespacerange <00> <FF> endcodespacerange 6 beginbfchar <61> <0061> <42> <D83DDE00> <43> <D83DDE01> <62> <0062> <44> <D83DDE02> <45> <D83DDE03> endbfchar"));

        OfficeDocumentReadResult result = PdfReaderAdapter.ReadDocument(pdf, "document.pdf", new ReaderOptions { MaxChars = maxChars });

        OfficeDocumentReadResult restored = OfficeDocumentReadResult.Parse(result.ToJson());
        Assert.Equal(text, string.Concat(restored.Chunks.Select(static chunk => chunk.Markdown)));
        Assert.Equal(text, string.Concat(restored.Chunks.Select(static chunk => chunk.Text)));
    }

    [Theory]
    [InlineData("(Later text) Tj ET EMC")]
    [InlineData("(Later text) Tj ET EMC\n/Note << /MCID 1 >> BDC BT /F1 10 Tf 50 80 Td (and goes on over the page) Tj ET EMC")]
    public async Task RecognizedTextStaysOnAPageWithFootnotes(string lastPage) {
        const string page = "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 4 0 R >> /XObject << /Upper 16 0 R >> >> ";
        byte[] pdf = BuildPdf("<< /Type /Catalog /Pages 2 0 R /MarkInfo << /Marked true >> /StructTreeRoot 8 0 R >>",
            "<< /Type /Pages /Kids [3 0 R 5 0 R] /Count 2 >>",
            page + "/Contents 6 0 R /StructParents 0 >>", Helvetica, page + "/Contents 7 0 R /StructParents 1 >>",
            Stream("/P << /MCID 0 >> BDC BT /F1 12 Tf 50 700 Td (Body text) Tj ET EMC\n/Reference << /MCID 1 >> BDC BT /F1 7 Tf 103 705 Td (1) Tj ET EMC\n"
                + "/Note << /MCID 2 >> BDC BT /F1 10 Tf 50 80 Td (1 First note) Tj ET EMC\nq 612 0 0 500 0 150 cm /Upper Do Q"),
            Stream("/P << /MCID 0 >> BDC BT /F1 12 Tf 50 700 Td " + lastPage),
            "<< /Type /StructTreeRoot /K [9 0 R] /ParentTree 15 0 R /ParentTreeNextKey 2 >>",
            "<< /Type /StructElem /S /Document /P 8 0 R /K [10 0 R 13 0 R] >>",
            "<< /Type /StructElem /S /P /P 9 0 R /Pg 3 0 R /K [0 11 0 R 12 0 R] >>",
            "<< /Type /StructElem /S /Reference /P 10 0 R /Pg 3 0 R /K 1 >>",
            "<< /Type /StructElem /S /Note /P 10 0 R /Pg 3 0 R /K 2 >>",
            "<< /Type /StructElem /S /P /P 9 0 R /Pg 5 0 R /K [0 14 0 R] >>",
            "<< /Type /StructElem /S /Note /P 13 0 R /Pg 5 0 R /K 1 >>",
            "<< /Nums [0 [10 0 R 11 0 R 12 0 R] 1 [13 0 R 14 0 R]] >>", Image('A'));
        OfficeDocumentReadResult source = new OfficeDocumentReaderBuilder()
            .AddPdfHandler(new ReaderPdfOptions { IncludeMixedPageOcrCandidates = true }).Build().ReadDocument(pdf, "document.pdf");
        Assert.Contains("Body text[^1]", source.Markdown);
        var engine = new DelegateOcrEngine("fixture", (_, _) => Task.FromResult(new OcrResult { Text = "Scanned part" }));

        string markdown = (await source.ApplyOcrAsync(engine)).Document.Markdown!;

        int[] positions = new[] { "Body text[^1]", "Scanned part", "Later text" }
            .Select(part => markdown.IndexOf(part, StringComparison.Ordinal)).ToArray();
        Assert.DoesNotContain(-1, positions);
        Assert.Equal(positions.OrderBy(static position => position), positions);
    }

    [Fact]
    public void EveryReadableTileOfAMixedPageIsOfferedForRecognition() {
        // Tiles of 60, 20 and 3 percent of the page around its own footer, and a mark too small for text.
        byte[] pdf = BuildPdf("<< /Type /Catalog /Pages 2 0 R >>", "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 5 0 R /Resources << /Font << /F1 4 0 R >> /XObject << /A 6 0 R /B 7 0 R /C 8 0 R /D 9 0 R >> >> >>",
            Helvetica, Stream(Line("Footer", 20) + "q 612 0 0 475 0 317 cm /A Do Q q 612 0 0 158 0 159 cm /B Do Q q 612 0 0 24 0 135 cm /C Do Q q 12 0 0 12 500 20 cm /D Do Q"),
            Image('A'), Image('z'), Image('5'), Image('m'));

        OfficeDocumentReadResult result = new OfficeDocumentReaderBuilder()
            .AddPdfHandler(new ReaderPdfOptions { IncludeMixedPageOcrCandidates = true }).Build().ReadDocument(pdf, "document.pdf");

        Assert.Equal(new[] { 475D, 158D, 24D }, result.OcrCandidates.Select(static candidate => candidate.Region!.Height));
        Assert.Single(result.Diagnostics, item => item.Code == "ocr-needed");
    }

    [Theory]
    // Half of each image is clipped away; its left half is light and its right half dark.
    [InlineData("q 0 396 306 396 re W n 612 0 0 396 0 396 cm /A Do Q q 0 0 306 396 re W n 612 0 0 396 0 0 cm /B Do Q", 2)]
    [InlineData("q 0 0 306 792 re W n 612 0 0 792 0 0 cm /A Do Q", 1)]
    // Mirrored, and turned by 90 degrees.
    [InlineData("q 306 0 306 792 re W n -612 0 0 792 612 0 cm /A Do Q", 1)]
    [InlineData("q 0 0 612 396 re W n 0 792 -612 0 612 0 cm /A Do Q", 1)]
    // Half of the image lies outside the page.
    [InlineData("q 612 0 0 792 306 0 cm /A Do Q", 1)]
    // One image that is painted in two parts, with something hidden between them and without.
    [InlineData("q 0 500 306 292 re W n 612 0 0 792 0 0 cm /A Do Q q 0 0 306 292 re W n 612 0 0 792 0 0 cm /A Do Q", 2)]
    [InlineData("q 0 396 306 396 re W n 612 0 0 792 0 0 cm /A Do Q q 0 0 306 396 re W n 612 0 0 792 0 0 cm /A Do Q", 1)]
    public async Task OnlyTheVisiblePartOfAClippedScanIsRecognized(string content, int expectedCalls) {
        OfficeDocumentReadResult source = ReadScans(content);
        var payloads = new List<byte[]>();
        var engine = new DelegateOcrEngine("fixture", (request, _) => {
            lock (payloads) payloads.Add(request.Payload);
            return Task.FromResult(new OcrResult { Text = "Visible part" });
        });

        OfficeDocumentReadResult result = (await source.ApplyOcrAsync(engine)).Document;

        Assert.Equal(expectedCalls, payloads.Count);
        Assert.Contains("Visible part", result.GetText());
        Assert.All(payloads, payload => {
            Assert.True(OfficeRasterImageDecoder.TryDecode(payload, out OfficeRasterImage? decoded));
            OfficeRasterImage image = decoded!;
            // A scan that the page turns is recognized upright.
            Assert.Equal(10, content.Contains("0 792 -612 0") ? image.Height : image.Width);
            for (int y = 0; y < image.Height; y++) for (int x = 0; x < image.Width; x++) Assert.Equal((byte)'z', image.GetPixel(x, y).R);
        });
        Assert.All(source.OcrCandidates, static candidate => {
            Assert.InRange(candidate.Region!.X, 0D, 306D);
            Assert.InRange(candidate.Region.X + candidate.Region.Width, 306D, 612D);
        });
    }

    [Theory]
    [InlineData("q 0 396 m 612 792 l 612 396 l h W n 612 0 0 396 0 396 cm /A Do Q q 612 0 0 396 0 0 cm /B Do Q")]
    [InlineData("q 0 0 m 612 792 l 612 0 l h W n 612 0 0 792 0 0 cm /A Do Q")]
    // Slightly turned, so its visible part is not a rectangle of the image.
    [InlineData("q 0 0 306 792 re W n 600 50 -50 780 20 0 cm /A Do Q")]
    // A soft mask hides a part of the image.
    [InlineData("q /G gs 612 0 0 792 0 0 cm /A Do Q")]
    [InlineData("q /G gs 612 0 0 396 0 396 cm /A Do Q q 612 0 0 396 0 0 cm /B Do Q")]
    public async Task AClippedScanThatCannotBeCutIsLeftForReview(string content) {
        OfficeDocumentReadResult source = ReadScans(content);
        var engine = new DelegateOcrEngine("fixture", (_, _) => Task.FromResult(new OcrResult { Text = "Concealed" }));

        OfficeDocumentOcrExecutionResult result = await source.ApplyOcrAsync(engine);

        Assert.Single(source.OcrCandidates);
        Assert.Single(source.Diagnostics, item => item.Code == "ocr-needed");
        Assert.DoesNotContain("Concealed", result.Document.GetText());
        Assert.Single(result.Document.OcrCandidates);
    }

    [Theory]
    [InlineData("q 0 0 612 792 re W n 612 0 0 792 0 0 cm /A Do Q")]
    [InlineData("q 614 0 0 794 -1 -1 cm /A Do Q")]
    [InlineData("q 1 1 610 790 re W n 612 0 0 792 0 0 cm /A Do Q")]
    public void AScanWithoutHiddenTextKeepsItsOwnImage(string content) {
        OfficeDocumentReadResult source = ReadScans(content);

        Assert.Equal(Assert.Single(source.Assets).Id, Assert.Single(source.OcrCandidates).AssetId);
    }

    [Theory]
    // In strips, in columns, and in a grid.
    [InlineData(1, 200, 1D)]
    [InlineData(200, 1, 1D)]
    [InlineData(20, 30, 1D)]
    // Each piece overlaps the next one.
    [InlineData(1, 200, 1.5D)]
    public void AScanPaintedInPiecesIsRecognizedAsAWhole(int columns, int rows, double overlap) {
        OfficeDocumentReadResult source = ReadScans(Pieces(columns, rows, overlap), fine: true);

        Assert.Equal(Assert.Single(source.Assets).Id, Assert.Single(source.OcrCandidates).AssetId);
    }

    [Fact]
    public void PiecesAroundAHiddenAreaAreNotJoinedAcrossIt() {
        // The page shows everything but a square in the middle.
        OfficeDocumentReadResult source = ReadScans(string.Concat(new[] { "0 0 612 304", "0 488 612 304", "0 304 214 184", "398 304 214 184" }
            .Select(static clip => "q " + clip + " re W n 612 0 0 792 0 0 cm /A Do Q ")));

        Assert.Equal(4, source.OcrCandidates.Count);
        Assert.DoesNotContain(source.OcrCandidates, static candidate => candidate.Region is { } region &&
            region.X < 306D && region.X + region.Width > 306D && region.Y < 396D && region.Y + region.Height > 396D);
        Assert.DoesNotContain(source.OcrCandidates, candidate => candidate.AssetId == source.Assets[0].Id);
    }

    [Theory]
    // Rounding noise in the matrix does not matter, but on a page with a large unit a small value can be a real slant.
    [InlineData("0.000001", true)]
    [InlineData("0.0009", false)]
    public void ASlantedScanIsNotCutAsIfItWereStraight(string slant, bool cut) {
        foreach (string matrix in new[] { "0.1 " + slant + " 0 0.1 0 0", "0 0.1 -0.1 " + slant + " 0.1 0" }) {
            byte[] pdf = BuildPdf("<< /Type /Catalog /Pages 2 0 R >>", "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
                "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 0.1 0.1] /UserUnit 6000 /Contents 4 0 R /Resources << /XObject << /A 5 0 R >> >> >>",
                Stream("q 0 0 0.05 0.1 re W n " + matrix + " cm /A Do Q"), Image('A'));

            OfficeDocumentReadResult result = Read(pdf, ReaderProjection.Full);

            string? id = Assert.Single(result.OcrCandidates).AssetId;
            Assert.Equal(cut, Assert.Single(result.Assets, asset => asset.Id == id).PayloadBytes != null);
        }
    }

    [Fact]
    public void ScanTilesAreMeasuredInPointsOnPagesWithALargerUnit() {
        byte[] pdf = BuildPdf("<< /Type /Catalog /Pages 2 0 R >>", "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 61.2 79.2] /UserUnit 10 /Contents 4 0 R /Resources << /XObject << /A 5 0 R /B 6 0 R >> >> >>",
            Stream("q 61.2 0 0 60 0 19.2 cm /A Do Q q 61.2 0 0 6 0 10 cm /B Do Q"), Image('A'), Image('z'));

        Assert.Equal(new[] { 60D, 6D }, Read(pdf, ReaderProjection.Full).OcrCandidates.Select(static candidate => candidate.Region!.Height));
    }

    [Theory]
    // The lower part is painted first, and its left edge differs from the upper one by less than a pixel.
    [InlineData(0, 0D, new[] { 500D, 0D })]
    [InlineData(0, 0.2D, new[] { 500D, 0D })]
    // Turned by a half turn, the page shows its lower end first.
    [InlineData(180, 0D, new[] { 0D, 500D })]
    public void SeparatePartsOfAScanStayApartInReadingOrder(int rotation, double upperLeft, double[] expected) {
        OfficeDocumentReadResult source = ReadScans(string.Concat(new[] { "0 0 612 292", upperLeft.ToString(CultureInfo.InvariantCulture) + " 500 612 292" }
            .Select(static clip => "q " + clip + " re W n 612 0 0 792 0 0 cm /A Do Q ")), fine: true, rotation);

        Assert.Equal(expected, source.OcrCandidates.Select(static candidate => Math.Round(candidate.Region!.Y)));
    }

    [Theory]
    // Strips with hidden rows between them cut through lines of text.
    [InlineData(1, 200, 0.5D)]
    // Hairlines with gaps thinner than a pixel.
    [InlineData(1, 4000, 0.5D)]
    // More separate parts than one page can reasonably have.
    [InlineData(8, 9, 0.5D)]
    // Parts that overlap without forming a rectangle would repeat most of the image.
    [InlineData(0, 6, 0D)]
    public async Task ManySeparatePartsOfAScanAreLeftForReview(int columns, int rows, double shown) {
        OfficeDocumentReadResult source = ReadScans(columns > 0 ? Pieces(columns, rows, shown) : string.Concat(Enumerable.Range(0, rows)
            .Select(static index => "q " + index * 10 + " " + index * 10 + " 500 650 re W n 612 0 0 792 0 0 cm /A Do Q ")), fine: true);
        var engine = new DelegateOcrEngine("fixture", (_, _) => Task.FromResult(new OcrResult { Text = "Concealed" }));

        OfficeDocumentOcrExecutionResult result = await source.ApplyOcrAsync(engine);

        Assert.Single(source.OcrCandidates);
        Assert.Null(Assert.Single(source.Assets, static asset => asset.Id.Contains("-part-")).PayloadBytes);
        Assert.DoesNotContain("Concealed", result.Document.GetText());
    }

    [Theory]
    [InlineData(ReaderProjection.Full, false, 0)]
    [InlineData(ReaderProjection.Full, true, 1)]
    [InlineData(ReaderProjection.TextAndMetadata, true, 0)]
    public void VisiblePartsAreCutOutOnlyForRecognition(ReaderProjection projection, bool mixedPages, int expectedParts) {
        byte[] pdf = BuildPdf("<< /Type /Catalog /Pages 2 0 R >>", "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 5 0 R /Resources << /Font << /F1 4 0 R >> /XObject << /A 6 0 R >> >> >>",
            Helvetica, Stream(Line("Footer", 20) + "q 0 100 306 692 re W n 612 0 0 692 0 100 cm /A Do Q"), Image('A'));

        OfficeDocumentReadResult result = new OfficeDocumentReaderBuilder()
            .AddPdfHandler(new ReaderPdfOptions { IncludeMixedPageOcrCandidates = mixedPages }).Build()
            .ReadDocument(pdf, "document.pdf", new ReaderOptions { Projection = projection });

        Assert.Equal(expectedParts, result.OcrCandidates.Count);
        Assert.Equal(expectedParts, result.Assets.Count(static asset => asset.Id.Contains("-part-")));
    }

    /// <summary>Paints one page-size scan in clipped pieces, each showing the given share of its cell in both directions.</summary>
    /// <summary>
    /// A scan stored as 24 thin or 4 tall strips of three rows, whose first row tells their number. The matrix takes the bottom, height and
    /// top of a strip.
    /// </summary>
    [Theory]
    // Upright, painted from the bottom to the top, and with positions rounded to whole points.
    [InlineData("612 0 0 {1} 0 {0}", 30D, true)]
    [InlineData("612 0 0 {1} 0 {0}", 30.4D, true)]
    // A line of text can lie across the edge of tall strips as well.
    [InlineData("612 0 0 {1} 0 {0}", 198D, true)]
    // Mirrored so that the first row is at the bottom.
    [InlineData("612 0 0 -{1} 0 {2}", 30D, true)]
    // Gaps show that these are separate pictures.
    [InlineData("612 0 0 20 0 {0}", 30D, false)]
    // The page hides a part of every strip.
    [InlineData("612 0 0 {1} 306 {0}", 30D, false)]
    public void AScanStoredInStripsIsRecognizedAsOnePicture(string matrix, double pitch, bool joined) {
        int count = pitch > 36 ? 4 : 24;
        var content = new StringBuilder();
        for (int strip = count - 1; strip >= 0; strip--) {
            double bottom = Math.Round(792 - pitch * (strip + 1)), top = Math.Round(792 - pitch * strip);
            content.Append("q ").AppendFormat(CultureInfo.InvariantCulture, matrix, bottom, top - bottom, top).Append(" cm /S").Append(strip).Append(" Do Q ");
        }
        string[] images = Enumerable.Range(0, count).Select(static strip => Image('z').Replace("/Height 13", "/Height 3").Replace("/Length 260", "/Length 60")
            .Replace(new string('z', 260), new string((char)('A' + strip), 20) + new string('z', 40))).ToArray();
        byte[] pdf = BuildPdf(new[] { "<< /Type /Catalog /Pages 2 0 R >>", "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /XObject << " +
            string.Concat(Enumerable.Range(0, count).Select(static strip => "/S" + strip + " " + (strip + 5) + " 0 R ")) + ">> >> >>", Stream(content.ToString()) }
            .Concat(images).ToArray());

        OfficeDocumentReadResult result = Read(pdf, ReaderProjection.Full);

        OfficeDocumentOcrCandidate candidate = Assert.Single(result.OcrCandidates);
        Assert.Equal(joined ? "image" : "page", candidate.Kind);
        Assert.Equal(count + (joined ? 1 : 0), result.Assets.Count);
        if (!joined) return;
        OfficeDocumentAsset asset = Assert.Single(result.Assets, item => item.Id == candidate.AssetId);
        Assert.True(OfficeRasterImageDecoder.TryDecode(asset.PayloadBytes!, out OfficeRasterImage? raster));
        Assert.Equal((20, 3 * count), (raster!.Width, raster.Height));
        int[] rows = Enumerable.Range(0, count).ToArray();
        // Mirrored strips continue upwards.
        Assert.Equal(rows.Select(strip => (byte)('A' + (matrix.Contains(" -") ? count - 1 - strip : strip))), rows.Select(strip => raster.GetPixel(0, strip * 3).R));
        Assert.Equal((0D, 792D - Math.Round(pitch * count), 612D), (candidate.Region!.X, Math.Round(candidate.Region.Y), candidate.Region.Width));
        Assert.Empty(Read(pdf, ReaderProjection.TextAndMetadata).Assets);
    }

    /// <summary>Strips on a page of 1200 points, each named by its image and bottom edge, and the images of the scans found.</summary>
    [Theory]
    [InlineData("A400 B200 C0 A400 B200", "ABC")]
    // Two scans can start with the same image.
    [InlineData("A650 B450 A200 C0", "AB AC")]
    // They can also share all images in another order.
    [InlineData("A650 B450 B200 A0", "AB BA")]
    // A scan between two that share an image keeps its place.
    [InlineData("A1000 B800 D550 A250 C50", "AB D AC")]
    public void EveryJoinedScanIsOfferedOnceWithItsOwnImages(string strips, string expected) {
        string content = string.Concat(strips.Split(' ').Select(static strip => "q 600 0 0 200 0 " + strip.Substring(1) + " cm /" + strip[0] + " Do Q "));

        OfficeDocumentReadResult result = Read(BuildPdf("<< /Type /Catalog /Pages 2 0 R >>", "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 1200] /Contents 4 0 R /Resources << /XObject << /A 5 0 R /B 6 0 R /C 7 0 R /D 8 0 R >> >> >>",
            Stream(content), Image('A'), Image('B'), Image('C'), Image('D').Replace("/Width 20", "/Width 21").Replace("/Length 260", "/Length 273").Replace(new string('D', 260), new string('D', 273))), ReaderProjection.Full);

        Assert.Equal(expected.Split(' '), result.OcrCandidates.Select(candidate => {
            OfficeRasterImage raster = OfficeRasterImageDecoder.Decode(result.Assets.First(asset => asset.Id == candidate.AssetId).PayloadBytes!);
            return new string(Enumerable.Range(0, raster.Height / 13).Select(strip => (char)raster.GetPixel(0, strip * 13).R).ToArray());
        }));
        Assert.Equal(result.Assets.Count, result.Assets.Select(static asset => asset.Id).Distinct().Count());
    }

    /// <summary>JPEG stores the height of a picture in 16 bits, so a longer scan is written in PNG.</summary>
    [Fact]
    public void AJoinedScanCanBeLongerThanAJpegPicture() {
        string Strip(byte value) {
            string jpeg = string.Concat(new OfficeRasterImage(8, 40_000, OfficeColor.FromRgb(value, value, value)).ToBytes(OfficeImageExportFormat.Jpeg).Select(static data => data.ToString("x2", CultureInfo.InvariantCulture))) + ">";
            return "<< /Type /XObject /Subtype /Image /Width 8 /Height 40000 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter [/ASCIIHexDecode /DCTDecode] /Length " + jpeg.Length + " >>\nstream\n" + jpeg + "\nendstream";
        }

        OfficeDocumentReadResult result = Read(BuildPdf("<< /Type /Catalog /Pages 2 0 R >>", "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /XObject << /A 5 0 R /B 6 0 R >> >> >>",
            Stream("q 612 0 0 396 0 396 cm /A Do Q q 612 0 0 396 0 0 cm /B Do Q"), Strip(40), Strip(200)), ReaderProjection.Full);

        OfficeDocumentAsset asset = result.Assets.Single(asset => asset.Id == Assert.Single(result.OcrCandidates).AssetId);
        Assert.Equal((8, 80_000, "image/png"), (asset.Width, asset.Height, asset.MediaType));
    }

    /// <summary>Two slanted strips that would make too little of the page when joined, above seven thin images.</summary>
    [Fact]
    public void ImagesStaySeparateWhenThePageIsNotRecognizedWithItsStripsJoined() {
        string Sized(char sample, int width) => Image(sample).Replace("/Width 20 /Height 13", "/Width " + width + " /Height 20").Replace("/Length 260", "/Length " + width * 20)
            .Replace(new string(sample, 260), new string(sample, width * 20));
        string content = "q 549.24624 28.78478 -5.23360 99.86295 10 650 cm /I0 Do Q q 549.24624 28.78478 -5.23360 99.86295 15.23360 550.13705 cm /I1 Do Q " +
            string.Concat(Enumerable.Range(0, 7).Select(static index => "q 550 0 0 35 10 " + (10 + index * 40) + " cm /I" + (index + 2) + " Do Q "));

        OfficeDocumentReadResult result = Read(BuildPdf(new[] { "<< /Type /Catalog /Pages 2 0 R >>", "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /XObject << " +
            string.Concat(Enumerable.Range(0, 9).Select(static index => "/I" + index + " " + (index + 5) + " 0 R ")) + ">> >> >>", Stream(content), Sized('A', 110), Sized('B', 110) }
            .Concat(Enumerable.Range(0, 7).Select(index => Sized((char)('C' + index), 20 + index))).ToArray()), ReaderProjection.Full);

        Assert.Equal(9, result.OcrCandidates.Count);
        Assert.All(result.OcrCandidates, static candidate => Assert.Equal("image", candidate.Kind));
    }

    private static string Pieces(int columns, int rows, double shown) {
        double width = 612D / columns, height = 792D / rows;
        return string.Concat(Enumerable.Range(0, columns * rows).Select(index => string.Format(CultureInfo.InvariantCulture,
            "q {0:0.###} {1:0.###} {2:0.###} {3:0.###} re W n 612 0 0 792 0 0 cm /A Do Q ",
            index % columns * width, index / columns * height, columns == 1 ? 612D : width * shown, rows == 1 ? 792D : height * shown)));
    }

    private static OfficeDocumentReadResult ReadScans(string content, bool fine = false, int rotation = 0) {
        string samples = string.Concat(Enumerable.Repeat(new string('z', 10) + new string('A', 10), 13));
        string image = Image('A').Replace(new string('A', 260), samples);
        if (fine) {
            // Enough pixels to tell the pieces of the page apart.
            samples = string.Concat(Enumerable.Repeat(new string('z', 306) + new string('A', 306), 792));
            image = Image('A').Replace("/Width 20 /Height 13", "/Width 612 /Height 792").Replace("/Length 260", "/Length " + samples.Length)
                .Replace(new string('A', 260), samples);
        }
        return Read(BuildPdf("<< /Type /Catalog /Pages 2 0 R >>", "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Rotate " + rotation + " /Contents 4 0 R /Resources << /XObject << " +
            (content.Contains("/B Do") ? "/A 5 0 R /B 6 0 R" : "/A 5 0 R") + " >> /ExtGState << /G << /SMask << /S /Luminosity /G 7 0 R >> >> >> >> >>",
            Stream(content), image, image.Replace("/Length", "/Intent /Perceptual /Length"),
            "<< /Type /XObject /Subtype /Form /BBox [0 0 306 792] /Group << /S /Transparency /CS /DeviceGray >> /Length 21 >>\nstream\n1 g 0 0 306 792 re f \nendstream"), ReaderProjection.Full);
    }

    private static string MixedPage(int contents) =>
        "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents " + contents + " 0 R /Resources << /Font << /F1 4 0 R >> /XObject << /Upper 8 0 R >> >> >>";

    [Theory]
    [InlineData(196)]
    // The rectangle covers the letters but not the line they stand on.
    [InlineData(203)]
    public void LinksAndPicturesCarryTheTextAReaderSees(int linkBottom) {
        const string content = "/P << /MCID 0 >> BDC BT /F1 12 Tf 20 200 Td (Read the ) Tj (city guide) Tj ( first) Tj ET EMC\n" +
            "/Figure << /MCID 1 >> BDC q 80 0 0 40 20 100 cm /Im0 Do Q EMC\n";
        // The address holds the UTF-8 bytes of "Kraków"; the annotation covers "city guide" only.
        byte[] pdf = BuildPdf("<< /Type /Catalog /Pages 2 0 R /MarkInfo << /Marked true >> /StructTreeRoot 5 0 R >>",
            "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 300] /StructParents 0 /Annots [9 0 R] " +
                "/Resources << /Font << /F1 10 0 R >> /XObject << /Im0 8 0 R >> >> /Contents 4 0 R >>",
            Stream(content),
            "<< /Type /StructTreeRoot /K [6 0 R 7 0 R] >>",
            "<< /Type /StructElem /S /P /P 5 0 R /Pg 3 0 R /K 0 >>",
            "<< /Type /StructElem /S /Figure /P 5 0 R /Pg 3 0 R /Alt (Map of the old town) /K 1 >>",
            Image('A'),
            "<< /Type /Annot /Subtype /Link /Rect [84 " + linkBottom + " 157 212] /A << /S /URI /URI (https://example.com/Krak\\303\\263w) >> >>",
            "<< /Type /Font /Subtype /Type1 /BaseFont /Courier >>");

        OfficeDocumentReadResult result = Read(pdf, ReaderProjection.Full);

        OfficeDocumentLink link = Assert.Single(result.Links);
        Assert.Equal("https://example.com/Krak\u00F3w", link.Uri);
        Assert.Equal("city guide", link.Text);
        Assert.Equal("Map of the old town", Assert.Single(result.Assets).AltText);
    }

    private static OfficeDocumentReadResult Read(byte[] pdf, ReaderProjection projection) =>
        new OfficeDocumentReaderBuilder().AddPdfHandler().Build().ReadDocument(pdf, "document.pdf", new ReaderOptions { Projection = projection });

    private static OfficeDocumentReadResult ReadAttached(byte[] pdf, bool chunkByPage = true) {
        EmailDocument message = EmailDocument.Create();
        message.Body.Text = "Message body";
        message.AddAttachment(new EmailAttachment { FileName = "scan.pdf", ContentType = "application/pdf", Content = pdf });
        return new OfficeDocumentReaderBuilder().AddEmailHandlers().AddPdfHandler(new ReaderPdfOptions { ChunkByPage = chunkByPage }).Build().ReadDocument(message.ToBytes(), "message.eml");
    }

    private static byte[] CreateForm() => BuildPdf(
        "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R 7 0 R 8 0 R 9 0 R 10 0 R 11 0 R] >> >>",
        "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
        "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 5 0 R /Resources << /Font << /F1 4 0 R >> >> /Annots [6 0 R 7 0 R 8 0 R 9 0 R 10 0 R 11 0 R] >>",
        Helvetica,
        Stream(Line("Name:", 700) + Line("Secret:", 640) + Line("Country:", 580) + Line("Shown twice", 520, 152) + Line("Eve's name:", 460) + Line("Closing line", 400)),
        "<< /Type /Annot /Subtype /Widget /FT /Tx /T (customer) /V (Ann Example) /Rect [150 695 300 715] /P 3 0 R /F 4 >>",
        "<< /Type /Annot /Subtype /Widget /FT /Tx /T (secret) /V (hunter2) /DV (hunter2) /Ff 8192 /Rect [150 635 300 655] /P 3 0 R /F 4 >>",
        "<< /Type /Annot /Subtype /Widget /FT /Ch /T (country) /V (PL) /Opt [[(PL) (Poland)] [(DE) (Germany)]] /Ff 131072 /Rect [150 575 300 595] /P 3 0 R /F 4 >>",
        // The page content already draws the value of this one.
        "<< /Type /Annot /Subtype /Widget /FT /Tx /T (note) /V (Shown twice) /Rect [150 515 300 535] /P 3 0 R /F 4 >>",
        // The label holds the same letters and reaches into the field, but not with them.
        "<< /Type /Annot /Subtype /Widget /FT /Tx /T (person) /V (Eve) /Rect [120 455 300 475] /P 3 0 R /F 4 >>",
        // NoView: only printed.
        "<< /Type /Annot /Subtype /Widget /FT /Tx /T (printed) /V (Concealed) /Rect [350 455 500 475] /P 3 0 R /F 36 >>");

    private static string Page(int contents) =>
        "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents " + contents + " 0 R /Resources << /Font << /F1 4 0 R >> >> >>";

    private static string Line(string text, int y, int x = 72) => "BT /F1 12 Tf " + x + " " + y + " Td (" + text + ") Tj ET\n";

    private static string Stream(string content) => "<< /Length " + content.Length + " >>\nstream\n" + content + "\nendstream";

    private static string Image(char sample) =>
        "<< /Type /XObject /Subtype /Image /Width 20 /Height 13 /ColorSpace /DeviceGray /BitsPerComponent 8 /Length 260 >>\nstream\n" +
        new string(sample, 260) + "\nendstream";

    /// <summary>Writes the objects numbered from 1; a null object is listed as free.</summary>
    private static byte[] BuildPdf(params string?[] objects) {
        var pdf = new StringBuilder("%PDF-1.7\n");
        var table = new StringBuilder("0000000000 65535 f \n");
        for (int index = 0; index < objects.Length; index++) {
            table.Append(objects[index] is null ? "0000000000 00000 f \n" : pdf.Length.ToString("D10", CultureInfo.InvariantCulture) + " 00000 n \n");
            if (objects[index] is string body) pdf.Append(index + 1).Append(" 0 obj\n").Append(body).Append("\nendobj\n");
        }
        int start = pdf.Length;
        pdf.Append("xref\n0 ").Append(objects.Length + 1).Append('\n').Append(table)
            .Append("trailer\n<< /Size ").Append(objects.Length + 1).Append(" /Root 1 0 R >>\nstartxref\n").Append(start).Append("\n%%EOF");
        return Encoding.ASCII.GetBytes(pdf.ToString());
    }
}
