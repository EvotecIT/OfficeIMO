using System.Text;
using OfficeIMO.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfPlainTextConverterTests {
    [Theory]
    [InlineData("")]
    [InlineData("BEFORE")]
    public void WidePreservedWhitespaceWrapsWithoutHidingFollowingText(string prefix) {
        var options = new PdfTextImportOptions();
        options.PdfOptions.PageSetup.Margins(new OfficeInsets(OfficeLength.Points(72), OfficeLength.Points(72), OfficeLength.Points(72), OfficeLength.Points(72)));
        byte[] bytes = PdfPlainTextConverter.ToPdfDocumentResult(prefix + new string(' ', 100) + "VISIBLE", options).ToBytes();
        using var pdf = PdfPigDocument.Open(bytes);
        var page = pdf.GetPage(1);
        Assert.Contains("VISIBLE", page.Text);
        Assert.All(page.Letters, letter => Assert.InRange(letter.StartBaseLine.X, 72, page.Width - 72));
        Assert.True(page.Letters.First(letter => letter.Value == "V").StartBaseLine.Y < page.Height - 90);
    }

    [Fact]
    public void StreamImportLeavesOwnershipAndPositionWithCallerAndEnforcesByteLimit() {
        using var input = new System.IO.MemoryStream(Encoding.UTF8.GetBytes("skip Stream text"));
        input.Position = 5;
        using var pdf = PdfPigDocument.Open(PdfPlainTextConverter.ToPdfDocumentResult(input).ToBytes());
        Assert.Contains("Stream text", pdf.GetPage(1).Text);
        Assert.Equal(5, input.Position); Assert.True(input.CanRead);
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => PdfPlainTextConverter.ToPdfDocumentResult(input, maximumInputBytes: 2));
        Assert.Equal(5, input.Position);
    }
    [Theory]
    [InlineData("", 1)]
    [InlineData("   \n\n", 1)]
    [InlineData("\f", 2)]
    public void EmptyPagesRemainValidPdfPages(string text, int pages) {
        using var pdf = PdfPigDocument.Open(PdfPlainTextConverter.ToPdfDocumentResult(text).ToBytes());
        Assert.Equal(pages, pdf.NumberOfPages);
    }

    [Fact]
    public void ACharacterNoFontCoversIsReportedAsReplaced() {
        var conversion = PdfPlainTextConverter.ToPdfDocumentResult("before \U0010FFFF after");
        using var output = new System.IO.MemoryStream();
        var result = conversion.TrySaveWithEvidence(output);
        Assert.Null(result.Exception);
        OfficeDiagnostic finding = Assert.Single(result.Report.Diagnostics, item => item.LossKind != OfficeConversionLossKind.None);
        Assert.Equal(OfficeDiagnosticCodes.TextGlyphReplaced, finding.Code);
        Assert.Contains("before \U0010FFFF after", PdfReadDocument.Open(output.ToArray()).ExtractText(), StringComparison.Ordinal);
    }

    [Fact]
    public void LiteralMarkupAndWhitespaceRenderWithoutInterpretation() {
        byte[] bytes = PdfPlainTextConverter.ToPdfDocumentResult("  # heading\r\n\r\n<b>literal</b>\tEND\fform feed").ToBytes();
        using var pdf = PdfPigDocument.Open(bytes);
        Assert.Equal(2, pdf.NumberOfPages);
        string text = pdf.GetPage(1).Text;
        Assert.Contains("# heading", text);
        Assert.Contains("<b>literal</b>", text);
        Assert.Contains("END", text);
        var letters = pdf.GetPage(1).Letters;
        double headingX = letters.First(letter => letter.Value == "#").StartBaseLine.X;
        double literalX = letters.First(letter => letter.Value == "<").StartBaseLine.X;
        Assert.InRange(headingX - literalX, 11.5, 12.5); // Two Courier spaces at 10 points.
        Assert.True(letters.First(letter => letter.Value == "#").StartBaseLine.Y >
            letters.First(letter => letter.Value == "<").StartBaseLine.Y + 20);
    }

    [Theory]
    [InlineData("utf-8")]
    [InlineData("utf-16")]
    [InlineData("utf-32")]
    public void UnicodeBomSelectsEncoding(string name) {
        Encoding encoding = Encoding.GetEncoding(name);
        byte[] input = encoding.GetPreamble().Concat(encoding.GetBytes("BOM text")).ToArray();
        using var pdf = PdfPigDocument.Open(PdfPlainTextConverter.ToPdfDocumentResult(input).ToBytes());
        Assert.Contains("BOM text", pdf.GetPage(1).Text);
    }

    [Fact]
    public void InvalidDecodingAndExpandedTextCannotSilentlyLoseContent() {
        Assert.Throws<DecoderFallbackException>(() => PdfPlainTextConverter.ToPdfDocumentResult(new byte[] { 0xff }));
        Assert.Throws<OfficeLimitExceededException>(() => PdfPlainTextConverter.ToPdfDocumentResult("\t", new PdfTextImportOptions { MaxCharacters = 2 }));
        byte[] utf16 = Encoding.Unicode.GetPreamble().Concat(Encoding.Unicode.GetBytes("A")).ToArray();
        Assert.Throws<System.IO.InvalidDataException>(() => PdfPlainTextConverter.ToPdfDocumentResult(utf16, new PdfTextImportOptions { EncodingName = "utf-8" }));
    }

    [Fact]
    public void GeneratedPageLimitIsEnforcedByTheRealWriter() {
        var conversion = PdfPlainTextConverter.ToPdfDocumentResult(new string('x', 4000), new PdfTextImportOptions {
            MaxPages = 1,
            PdfOptions = new PdfCreateOptions { PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(120), global::OfficeIMO.OfficeLength.Points(120)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(12), Right = global::OfficeIMO.OfficeLength.Points(12), Top = global::OfficeIMO.OfficeLength.Points(12), Bottom = global::OfficeIMO.OfficeLength.Points(12) }
            } }
        });
        Assert.Throws<OfficeLimitExceededException>(() => conversion.ToBytes());
    }

    [Fact]
    public void DenseSourceNewlinesStopDuringLayoutBeforeBuildingMillionsOfLines() {
        string text = string.Concat(Enumerable.Repeat("x\n", 100_001));
        var conversion = PdfPlainTextConverter.ToPdfDocumentResult(text,
            new PdfTextImportOptions { MaxPages = 1 });

        var error = Assert.Throws<System.IO.InvalidDataException>(() => conversion.ToBytes());
        Assert.Contains("100,000", error.Message);
    }

    [Fact]
    public void FormFeedsStopAtThePageLimitBeforeSplittingIntoPageStrings() {
        var error = Assert.Throws<OfficeLimitExceededException>(() =>
            PdfPlainTextConverter.ToPdfDocumentResult(new string('\f', 100_001),
                new PdfTextImportOptions { MaxPages = 2 }));
        Assert.Contains("explicit page limit", error.Message);
    }

    [Fact]
    public void PreservedWhitespaceCannotExpandIntoUnboundedBlankLines() {
        PdfDocument document = PdfDocument.Create(new PdfCreateOptions { TextWhitespaceMode = PdfTextWhitespaceMode.Preformatted });
        document.Paragraph(paragraph => paragraph.AddRuns(new[] {
            new PdfTextRun(new string(' ', 100) + "VISIBLE", fontSize: global::OfficeIMO.OfficeLength.Points(1_000_000_000D))
        }));

        var error = Assert.Throws<System.IO.InvalidDataException>(() => document.ToBytes());
        Assert.Contains("100,000-line limit", error.Message);
    }
}
