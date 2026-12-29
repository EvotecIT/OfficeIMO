using System.Globalization;
using System.Text;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Filters;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

/// <summary>Scanned documents reach tens of megabytes; their size must not stop a redaction or its checks.</summary>
public sealed class PdfRedactionLargeFileTests {
    // An uncompressed A4 page at 300 dpi.
    private const int ScanWidth = 2480, ScanHeight = 3508;

    [Fact]
    public void ApplyRedactsSeveralPagesOfAFileLargerThanTwentyMegabytes() {
        byte[] source = BuildScannedPdf(ScanWidth, ScanHeight, "Case ALPHA-17 open", "Nothing here", "Again ALPHA-17 and BETA-42", "Last BETA-42 entry");
        Assert.True(source.Length > 20_000_000);
        PdfDocument document = PdfDocument.Load(source);
        PdfRedactionPlan plan = document.Redactions.Search(new PdfRedactionSearchOptions {
            TextSelection = PdfRedactionTextSelection.MatchedGlyphs
        }.AddLiteral("ALPHA-17").AddRegex("BETA-[0-9]+"));

        PdfDocument redacted = document.Redactions.Apply(plan).ToDocument();

        Assert.Equal(new[] { 1, 3, 3, 4 }, plan.Areas.Select(static area => area.PageNumber).OrderBy(static page => page));
        string text = redacted.ExtractText();
        Assert.DoesNotContain("ALPHA-17", text, StringComparison.Ordinal);
        Assert.DoesNotContain("BETA-42", text, StringComparison.Ordinal);
        Assert.Contains("Nothing here", text, StringComparison.Ordinal);
        Assert.Contains("entry", text, StringComparison.Ordinal);
    }

    [Fact]
    public void VerificationReadsAnUncompressedScanToItsEnd() {
        var options = new PdfRedactionVerificationOptions { RequireCompleteStreamInspection = true }.RequireRemovedText("ALPHA-17");
        byte[] clean = BuildScannedPdf(ScanWidth, ScanHeight, "Nothing here");
        byte[] leftover = BuildScannedPdf(ScanWidth, ScanHeight, "Nothing here");
        byte[] marker = Encoding.ASCII.GetBytes("ALPHA-17");
        int scanEnd = Encoding.ASCII.GetString(leftover).LastIndexOf("\nendstream", StringComparison.Ordinal);
        marker.CopyTo(leftover, scanEnd - marker.Length);

        Assert.True(PdfRedactionVerification.Verify(clean, options).IsVerified);
        Assert.Contains(PdfRedactionVerification.Verify(leftover, options).Issues, static issue => issue.Feature == "RemovedDecodedStreamMarker");
        // A stream beyond the document's own limit stays unchecked, so the verification still fails.
        Assert.Contains(PdfRedactionVerification.Verify(clean, options, new PdfLoadOptions { Limits = new PdfReadLimits { MaxDecodedStreamBytes = 1024 * 1024 } }).Issues,
            static issue => issue.Feature == "UndecodablePdfStream");
    }

    // The page image repeats under the text, so both areas have to be blacked out in the pixels of both paintings.
    [Theory]
    [InlineData(1)]
    [InlineData(2)]
    public void ApplyPaintsEveryAreaOnAPageIntoEachPaintingOfItsImage(int paintings) {
        const int width = 595, height = 842;
        PdfDocument document = PdfDocument.Load(BuildScannedPdf(width, height, paintings, "Again ALPHA-17 and BETA-42"));
        PdfRedactionPlan plan = document.Redactions.Search(new PdfRedactionSearchOptions {
            TextSelection = PdfRedactionTextSelection.MatchedGlyphs
        }.AddLiteral("ALPHA-17").AddRegex("ALPHA-[0-9]+").AddLiteral("BETA-42"));

        byte[] redacted = document.Redactions.Apply(plan).ToDocument().ToBytes();

        PdfReadDocument result = PdfReadDocument.Open(redacted);
        IReadOnlyList<PdfImagePlacement> placements = PdfDocument.Load(redacted).Images.GetPlacements();
        Assert.Equal(paintings, placements.Count);
        foreach (PdfImagePlacement placement in placements) {
            byte[] pixels = StreamDecoder.DecodeRequired((PdfStream)result.Objects[placement.ObjectNumber].Value, result.Objects, int.MaxValue);
            foreach (PdfRedactionArea area in plan.Areas) {
                int row = (int)(height - area.Y - area.Height / 2D), column = (int)(area.X + area.Width / 2D);
                Assert.Equal(0, pixels[(row * width + column) * 3]);
            }
            Assert.Equal((byte)'(', pixels[0]);
        }
    }

    private static byte[] BuildScannedPdf(int scanWidth, int scanHeight, params string[] pages) => BuildScannedPdf(scanWidth, scanHeight, 1, pages);

    private static byte[] BuildScannedPdf(int scanWidth, int scanHeight, int paintings, params string[] pages) {
        using var output = new MemoryStream();
        var offsets = new List<long>();
        int scan = 4 + pages.Length * 2;
        Write("%PDF-1.7\n");
        Add("<< /Type /Catalog /Pages 2 0 R >>");
        Add("<< /Type /Pages /Count " + pages.Length + " /Kids [" + string.Join(" ", pages.Select(static (_, index) => 4 + index * 2 + " 0 R")) + "] >>");
        Add("<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>");
        foreach (string page in pages) {
            int number = offsets.Count + 1;
            Add("<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /Font << /F1 3 0 R >> /XObject << /Im1 " + scan + " 0 R >> >> /Contents " + (number + 1) + " 0 R >>");
            string content = string.Concat(Enumerable.Repeat("q 595 0 0 842 0 0 cm /Im1 Do Q ", paintings)) + "BT /F1 12 Tf 72 700 Td (" + page + ") Tj ET";
            Add("<< /Length " + content.Length + " >>\nstream\n" + content + "\nendstream");
        }
        // A dark scan whose gray value is also an opening parenthesis: the string scan must not restart at each of them.
        byte[] samples = Encoding.ASCII.GetBytes(new string('(', scanWidth * scanHeight * 3));
        offsets.Add(output.Position);
        Write(scan + " 0 obj\n<< /Type /XObject /Subtype /Image /Width " + scanWidth + " /Height " + scanHeight +
            " /ColorSpace /DeviceRGB /BitsPerComponent 8 /Length " + samples.Length + " >>\nstream\n");
        output.Write(samples, 0, samples.Length);
        Write("\nendstream\nendobj\n");
        long xref = output.Position;
        Write("xref\n0 " + (offsets.Count + 1) + "\n0000000000 65535 f \n");
        foreach (long offset in offsets) Write(offset.ToString("D10", CultureInfo.InvariantCulture) + " 00000 n \n");
        Write("trailer << /Root 1 0 R /Size " + (offsets.Count + 1) + " >>\nstartxref\n" + xref + "\n%%EOF\n");
        return output.ToArray();

        void Add(string value) {
            offsets.Add(output.Position);
            Write(offsets.Count + " 0 obj\n" + value + "\nendobj\n");
        }

        void Write(string value) {
            byte[] bytes = Encoding.ASCII.GetBytes(value);
            output.Write(bytes, 0, bytes.Length);
        }
    }
}
