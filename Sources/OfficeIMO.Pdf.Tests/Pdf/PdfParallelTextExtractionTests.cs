using System.Globalization;
using System.Text;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

/// <summary>
/// Whole-document text extraction and logical reads take longer documents on several threads. The result must not depend on that:
/// the same text, and the same failure, as reading every page on the calling thread.
/// </summary>
public class PdfParallelTextExtractionTests {
    [Fact]
    public void ParallelExtractionReturnsTheSequentialTextForPagesSharingFontsAndForms() {
        byte[] pdf = BuildPdf(24, static page => string.Empty);
        string sequential = Extract(pdf, maxDegreeOfParallelism: 1);

        Assert.Contains("Page 1 body", sequential, StringComparison.Ordinal);
        Assert.Contains("Page 24 body", sequential, StringComparison.Ordinal);
        for (int run = 0; run < 5; run++) {
            Assert.Equal(sequential, Extract(pdf, maxDegreeOfParallelism: 4));
        }
    }

    [Fact]
    public void ParallelExtractionSurfacesTheFirstFailingPageInPageOrder() {
        // Page 6 has too many content operations; page 9, read at the same time, nests graphics states too deeply.
        var limits = new PdfReadLimits { MaxContentOperations = 400, MaxGraphicsStateDepth = 32 };
        byte[] pdf = BuildPdf(12, page => page switch {
            6 => string.Concat(Enumerable.Repeat("0 0 m ", 500)),
            9 => string.Concat(Enumerable.Repeat("q ", 40)) + string.Concat(Enumerable.Repeat("Q ", 40)),
            _ => string.Empty
        });

        OfficeLimitExceededException sequential = Assert.Throws<OfficeLimitExceededException>(() => Extract(pdf, 1, limits));
        Assert.Equal(nameof(PdfReadLimits.MaxContentOperations), sequential.LimitName);
        for (int run = 0; run < 5; run++) {
            OfficeLimitExceededException parallel = Assert.Throws<OfficeLimitExceededException>(() => Extract(pdf, 4, limits));
            Assert.Equal(sequential.LimitName, parallel.LimitName);
            Assert.Equal(sequential.Message, parallel.Message);
        }
    }

    [Theory]
    [InlineData(PdfReadProfile.Fast)]
    [InlineData(PdfReadProfile.Structured)]
    public void ParallelReadReturnsTheSequentialPagesAndTheFirstFailure(PdfReadProfile profile) {
        byte[] pdf = BuildPdf(24, static page => string.Empty);
        string[] sequential = Describe(pdf, 1);

        Assert.Equal(24, sequential.Length);
        Assert.Contains("Page 24 body", sequential[23], StringComparison.Ordinal);
        for (int run = 0; run < 5; run++) Assert.Equal(sequential, Describe(pdf, 4));

        var limits = new PdfReadLimits { MaxContentOperations = 400, MaxGraphicsStateDepth = 32 };
        byte[] failing = BuildPdf(12, page => page switch {
            6 => string.Concat(Enumerable.Repeat("0 0 m ", 500)),
            9 => string.Concat(Enumerable.Repeat("q ", 40)) + string.Concat(Enumerable.Repeat("Q ", 40)),
            _ => string.Empty
        });
        string message = Assert.Throws<OfficeLimitExceededException>(() => Describe(failing, 1, limits)).Message;
        for (int run = 0; run < 5; run++) Assert.Equal(message, Assert.Throws<OfficeLimitExceededException>(() => Describe(failing, 4, limits)).Message);

        string[] Describe(byte[] source, int maxDegreeOfParallelism, PdfReadLimits? readLimits = null) {
            using PdfDocument document = PdfDocument.Load(source, new PdfLoadOptions { Limits = readLimits ?? new PdfReadLimits() });
            return document.Read(new PdfLoadOptions { Profile = profile, MaxDegreeOfParallelism = maxDegreeOfParallelism, Limits = readLimits ?? new PdfReadLimits() })
                .Pages.Select(static page => page.PageNumber.ToString(CultureInfo.InvariantCulture) + ": " + string.Join("|", page.TextBlocks.Select(static block =>
                    FormattableString.Invariant($"{block.Text} {block.XStart:R} {block.BaselineY:R} {block.FontSize:R}")))).ToArray();
        }
    }

    [Theory]
    [InlineData(1)]
    [InlineData(4)]
    public void ALongReadStoresEqualDataOnceAndKeepsEveryPageAsReadAlone(int maxDegreeOfParallelism) {
        // The same words in styles that differ in one property each: color, scale, character spacing, mode and font.
        string[] styles = { "", "1 0 0 rg ", "90 Tz ", "2 Tc ", "3 Tr ", "/F2 12 Tf " };
        byte[] pdf = BuildPdf(24, page => "q BT /F1 12 Tf " + styles[page % styles.Length] + "72 600 Td (Repeated words) Tj ET Q ");
        using PdfDocument document = PdfDocument.Load(pdf);

        PdfDocumentReadResult read = document.Read(new PdfLoadOptions { MaxDegreeOfParallelism = maxDegreeOfParallelism });

        foreach (PdfLogicalPage page in read.Pages) {
            using PdfDocument alone = PdfDocument.Load(pdf);
            Assert.Equal(Describe(alone.Read(new PdfLoadOptions { PageSelector = OfficePageSelector.From(page.PageNumber) }).Pages[0]), Describe(page));
        }
        if (maxDegreeOfParallelism == 1) {
            string[] repeated = read.Pages.SelectMany(static page => page.Analysis!.Words).Select(static word => word.Text)
                .Where(static text => text == "Repeated").ToArray();
            Assert.Equal(24, repeated.Length);
            Assert.All(repeated, text => Assert.Same(repeated[0], text));
        }

        static string[] Describe(PdfLogicalPage page) => page.Analysis!.DecodedRuns.Select(static run => string.Join(" ", run.Text, run.RestampText,
                run.FontResource, run.BaseFont, run.Color, run.HorizontalScale.ToString("R", CultureInfo.InvariantCulture), run.TextRenderingMode,
                string.Join(",", run.CharacterAdvances!.Concat(run.GlyphPaintedAdvances!).Select(static value => value.ToString("R", CultureInfo.InvariantCulture))),
                string.Concat(run.GlyphBytes!.Select(static code => code[0].ToString("X2", CultureInfo.InvariantCulture))), run.ContentOrderKey is null, run.TextObjectOrderKey is null))
            .Concat(page.Analysis.Words.Select(static word => word.Text))
            .Concat(page.Analysis.Lines.Select(static line => line.Text + string.Join("|", line.Evidence.Select(static reason => reason.Message))))
            .Concat(page.Analysis.Regions.Select(static region => region.Text + string.Join("|", region.Evidence.Select(static reason => reason.Message)))).ToArray();
    }

    [Fact]
    public void ACallersStageSeesThePagesInOrderOnTheCallingThread() {
        var stage = new RecordingStage();
        using PdfDocument document = PdfDocument.Load(BuildPdf(12, static _ => string.Empty));

        document.Read(new PdfLoadOptions { MaxDegreeOfParallelism = 4, Pipeline = new PdfUnderstandingPipelineOptions { ReadingOrder = stage } });

        Assert.Equal(Enumerable.Range(1, 12).Select(static page => (page, Environment.CurrentManagedThreadId)), stage.Calls);
    }

    private sealed class RecordingStage : IPdfReadingOrderStage {
        internal List<(int Page, int Thread)> Calls { get; } = new();

        public IReadOnlyList<PdfUnderstandingRegion> Order(PdfUnderstandingPageContext context, IReadOnlyList<PdfUnderstandingRegion> regions) {
            lock (Calls) Calls.Add((context.PageNumber, Environment.CurrentManagedThreadId));
            return regions;
        }
    }

    [Fact]
    public void AReadStoppedByALimitLeavesNothingForTheNextReadOnTheThread() {
        // The first page stops inside a text object, after it has shown text and saved graphics states.
        byte[] stopped = BuildPdf(1, static _ => "q 1 0 0 rg BT /F1 30 Tf 100 Tz 90 90 Td (Left over) Tj " +
            string.Concat(Enumerable.Repeat("0 0 Td ", 100)) + "ET Q ");
        byte[] pdf = BuildPdf(2, static _ => string.Empty);
        string expected = Extract(pdf, maxDegreeOfParallelism: 1);

        Assert.Throws<OfficeLimitExceededException>(() => Extract(stopped, 1, new PdfReadLimits { MaxContentOperations = 50 }));

        Assert.Equal(expected, Extract(pdf, maxDegreeOfParallelism: 1));
    }

    private static string Extract(byte[] pdf, int maxDegreeOfParallelism, PdfReadLimits? limits = null) {
        using PdfDocument document = PdfDocument.Load(pdf, new PdfLoadOptions {
            MaxDegreeOfParallelism = maxDegreeOfParallelism,
            Limits = limits ?? new PdfReadLimits()
        });
        return document.ExtractText();
    }

    // Every page uses the same font and draws the same form, which has its own text.
    private static byte[] BuildPdf(int pageCount, Func<int, string> extraContent) {
        var objects = new List<string> {
            "<< /Type /Catalog /Pages 2 0 R >>",
            "<< /Type /Pages /Kids [" + string.Join(" ", Enumerable.Range(0, pageCount).Select(index =>
                (5 + index * 2).ToString(CultureInfo.InvariantCulture) + " 0 R")) + "] /Count " +
                pageCount.ToString(CultureInfo.InvariantCulture) + " >>",
            "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
            Stream("<< /Type /XObject /Subtype /Form /BBox [0 0 612 100] /Resources << /Font << /F1 3 0 R >> >>",
                "BT /F1 10 Tf 72 40 Td (Shared form footer) Tj ET")
        };
        for (int page = 1; page <= pageCount; page++) {
            int contentObject = 6 + (page - 1) * 2;
            objects.Add("<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 3 0 R " +
                "/F2 << /Type /Font /Subtype /Type1 /BaseFont /Courier /Encoding /WinAnsiEncoding >> >> " +
                "/XObject << /X1 4 0 R >> >> /Contents " + contentObject.ToString(CultureInfo.InvariantCulture) + " 0 R >>");
            string pageText = "Page " + page.ToString(CultureInfo.InvariantCulture) + " body";
            objects.Add(Stream("<<", extraContent(page) + "BT /F1 12 Tf 72 700 Td (" + pageText + ") Tj ET /X1 Do"));
        }

        var output = new StringBuilder("%PDF-1.7\n");
        var offsets = new List<int>();
        for (int index = 0; index < objects.Count; index++) {
            offsets.Add(output.Length);
            output.Append((index + 1).ToString(CultureInfo.InvariantCulture)).Append(" 0 obj\n")
                .Append(objects[index]).Append("\nendobj\n");
        }
        int xref = output.Length;
        output.Append("xref\n0 ").Append((objects.Count + 1).ToString(CultureInfo.InvariantCulture))
            .Append("\n0000000000 65535 f \n");
        foreach (int offset in offsets) {
            output.Append(offset.ToString("D10", CultureInfo.InvariantCulture)).Append(" 00000 n \n");
        }
        output.Append("trailer\n<< /Size ").Append((objects.Count + 1).ToString(CultureInfo.InvariantCulture))
            .Append(" /Root 1 0 R >>\nstartxref\n").Append(xref.ToString(CultureInfo.InvariantCulture)).Append("\n%%EOF\n");
        return Encoding.ASCII.GetBytes(output.ToString());
    }

    private static string Stream(string dictionaryStart, string content) =>
        dictionaryStart + " /Length " + content.Length.ToString(CultureInfo.InvariantCulture) + " >>\nstream\n" +
        content + "\nendstream";
}
