using System.Globalization;
using System.Text;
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
    [InlineData(false)]
    [InlineData(true)]
    public async Task ScanTilesAreRecognizedInOrderAndPlacedAtTheirPage(bool attached) {
        // The first page is one scan stored as an upper and a lower half; the second page has its own text.
        byte[] pdf = BuildPdf("<< /Type /Catalog /Pages 2 0 R >>", "<< /Type /Pages /Kids [3 0 R 5 0 R] /Count 2 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 6 0 R /Resources << /XObject << /Lower 8 0 R /Upper 9 0 R >> >> >>",
            Helvetica, Page(7),
            Stream("q 612 0 0 396 0 0 cm /Lower Do Q q 612 0 0 396 0 396 cm /Upper Do Q"),
            Stream(Line("Second page", 700)), Image('A'), Image('z'));
        OfficeDocumentReadResult source = attached ? ReadAttached(pdf) : Read(pdf, ReaderProjection.Full);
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
    }

    [Fact]
    public async Task RecognizedTextOfAPageSelectedTwiceStaysWithEachSelection() {
        byte[] pdf = BuildPdf("<< /Type /Catalog /Pages 2 0 R >>", "<< /Type /Pages /Kids [3 0 R 5 0 R] /Count 2 >>",
            MixedPage(6), Helvetica, MixedPage(7),
            Stream(Line("First page", 20) + "q 612 0 0 500 0 200 cm /Upper Do Q"),
            Stream(Line("Second page", 20) + "q 612 0 0 500 0 200 cm /Upper Do Q"), Image('A'), Image('z'));
        OfficeDocumentReadResult source = new OfficeDocumentReaderBuilder().AddPdfHandler(new ReaderPdfOptions {
            IncludeMixedPageOcrCandidates = true, LoadOptions = new PdfLoadOptions { PageSelector = OfficePageSelector.From(1, 2, 1) }
        }).Build().ReadDocument(pdf, "document.pdf");
        int calls = 0;
        var engine = new DelegateOcrEngine("fixture", (_, _) => Task.FromResult(new OcrResult { Text = "Scan " + ++calls }));

        OfficeDocumentReadResult result = (await source.ApplyOcrAsync(engine)).Document;

        foreach (string text in new[] { result.Markdown!, string.Join("\n", result.Chunks.Select(static chunk => chunk.Text)) }) {
            Assert.Equal(new[] { "First page", "Scan 1", "Second page", "Scan 2", "First page", "Scan 3" },
                text.Split('\n').Select(static line => line.Trim()).Where(static line => line.Length > 0 && !line.StartsWith("[Image", StringComparison.Ordinal)));
        }
        Assert.Equal(new[] { "Scan 1", "Scan 2", "Scan 3" }, result.Pages.Select(static page => Assert.Single(page.Blocks, block => block.Kind == "ocr-text").Text));
    }

    [Theory]
    [InlineData("(Later text) Tj ET EMC")]
    [InlineData("(Later text) Tj ET EMC\n/Note << /MCID 1 >> BDC BT /F1 10 Tf 50 80 Td (and goes on over the page) Tj ET EMC")]
    public async Task RecognizedTextFollowsAPageWithFootnotes(string lastPage) {
        const string page = "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 4 0 R >> /XObject << /Upper 16 0 R /Lower 17 0 R >> >> ";
        byte[] pdf = BuildPdf("<< /Type /Catalog /Pages 2 0 R /MarkInfo << /Marked true >> /StructTreeRoot 8 0 R >>",
            "<< /Type /Pages /Kids [3 0 R 5 0 R 18 0 R] /Count 3 >>",
            page + "/Contents 6 0 R /StructParents 0 >>", Helvetica, page + "/Contents 7 0 R >>",
            Stream("/P << /MCID 0 >> BDC BT /F1 12 Tf 50 700 Td (Body text) Tj ET EMC\n/Reference << /MCID 1 >> BDC BT /F1 7 Tf 103 705 Td (1) Tj ET EMC\n"
                + "/Note << /MCID 2 >> BDC BT /F1 10 Tf 50 80 Td (1 First note) Tj ET EMC"),
            Stream("q 612 0 0 396 0 396 cm /Upper Do Q q 612 0 0 396 0 0 cm /Lower Do Q"),
            "<< /Type /StructTreeRoot /K [9 0 R] /ParentTree 15 0 R /ParentTreeNextKey 2 >>",
            "<< /Type /StructElem /S /Document /P 8 0 R /K [10 0 R 13 0 R] >>",
            "<< /Type /StructElem /S /P /P 9 0 R /Pg 3 0 R /K [0 11 0 R 12 0 R] >>",
            "<< /Type /StructElem /S /Reference /P 10 0 R /Pg 3 0 R /K 1 >>",
            "<< /Type /StructElem /S /Note /P 10 0 R /Pg 3 0 R /K 2 >>",
            "<< /Type /StructElem /S /P /P 9 0 R /Pg 18 0 R /K [0 14 0 R] >>",
            "<< /Type /StructElem /S /Note /P 13 0 R /Pg 18 0 R /K 1 >>",
            "<< /Nums [0 [10 0 R 11 0 R 12 0 R] 1 [13 0 R 14 0 R]] >>", Image('A'), Image('z'),
            page + "/Contents 19 0 R /StructParents 1 >>",
            Stream("/P << /MCID 0 >> BDC BT /F1 12 Tf 50 700 Td " + lastPage));
        OfficeDocumentReadResult source = Read(pdf, ReaderProjection.Full);
        Assert.Contains("Body text[^1]", source.Markdown);
        var engine = new DelegateOcrEngine("fixture", (request, _) => Task.FromResult(new OcrResult {
            Text = request.Region!.Y > 0 ? "Upper half" : "Lower half"
        }));

        string markdown = (await source.ApplyOcrAsync(engine)).Document.Markdown!;

        int[] positions = new[] { "Body text[^1]", "Upper half", "Lower half", "Later text" }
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

    private static string MixedPage(int contents) =>
        "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents " + contents + " 0 R /Resources << /Font << /F1 4 0 R >> /XObject << /Upper 8 0 R >> >> >>";

    private static OfficeDocumentReadResult Read(byte[] pdf, ReaderProjection projection) =>
        new OfficeDocumentReaderBuilder().AddPdfHandler().Build().ReadDocument(pdf, "document.pdf", new ReaderOptions { Projection = projection });

    private static OfficeDocumentReadResult ReadAttached(byte[] pdf) {
        EmailDocument message = EmailDocument.Create();
        message.Body.Text = "Message body";
        message.AddAttachment(new EmailAttachment { FileName = "scan.pdf", ContentType = "application/pdf", Content = pdf });
        return new OfficeDocumentReaderBuilder().AddEmailHandlers().AddPdfHandler().Build().ReadDocument(message.ToBytes(), "message.eml");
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
