using System.Text;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfReadLimitConfigurationTests {
    [Fact]
    public async Task ConfiguredInputLimitAdmitsAFileOfThatSizeAndRejectsALargerOne() {
        byte[] pdf = CreatePdf(pages: 3);
        string path = Path.Combine(Path.GetTempPath(), "officeimo-pdf-input-limit-" + Guid.NewGuid().ToString("N") + ".pdf");
        File.WriteAllBytes(path, pdf);
        try {
            PdfLoadOptions atSize = WithLimits(new PdfReadLimits { MaxInputBytes = pdf.Length });
            Assert.Equal(3, PdfDocument.Load(pdf, atSize).Inspect().PageCount);
            using (PdfDocument fromPath = await PdfDocument.LoadAsync(path, atSize)) Assert.Equal(3, fromPath.Inspect().PageCount);

            PdfLoadOptions below = WithLimits(new PdfReadLimits { MaxInputBytes = pdf.Length - 1 });
            AssertInputLimit(Assert.Throws<OfficeLimitExceededException>(() => PdfDocument.Load(pdf, below)), pdf.Length);
            AssertInputLimit(await Assert.ThrowsAsync<OfficeLimitExceededException>(() => PdfDocument.LoadAsync(path, below)), pdf.Length);
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void ConfiguredPageLimitAdmitsThatManyPagesAndRejectsMore() {
        byte[] pdf = CreatePdf(pages: 5);

        Assert.Equal(5, PdfDocument.Load(pdf, WithLimits(new PdfReadLimits { MaxPages = 5 })).Inspect().PageCount);

        OfficeLimitExceededException error = Assert.ThrowsAny<OfficeLimitExceededException>(
            () => PdfDocument.Load(pdf, WithLimits(new PdfReadLimits { MaxPages = 4 })).Inspect());
        Assert.Equal(nameof(PdfReadLimits.MaxPages), error.LimitName);
        Assert.Equal(4, error.Limit);
        Assert.Contains("PdfReadLimits.MaxPages", error.Message, StringComparison.Ordinal);
    }

    private static void AssertInputLimit(OfficeLimitExceededException error, int actual) {
        Assert.Equal(nameof(PdfLoadOptions.MaxInputBytes), error.LimitName);
        Assert.Equal(actual - 1, error.Limit);
        Assert.Equal(actual, error.Actual);
        Assert.Contains("PdfLoadOptions.MaxInputBytes", error.Message, StringComparison.Ordinal);
    }

    private static PdfLoadOptions WithLimits(PdfReadLimits limits) => new() { Limits = limits };

    private static byte[] CreatePdf(int pages) {
        var objects = new List<string> {
            "<< /Type /Catalog /Pages 2 0 R >>",
            $"<< /Type /Pages /Count {pages} /Kids [{string.Join(" ", Enumerable.Range(0, pages).Select(page => $"{4 + page} 0 R"))}] >>",
            "<< /Length 0 >>\nstream\n\nendstream"
        };
        for (int page = 0; page < pages; page++) objects.Add("<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 3 0 R >>");
        var output = new StringBuilder("%PDF-1.7\n");
        var offsets = new List<int>();
        for (int index = 0; index < objects.Count; index++) {
            offsets.Add(output.Length);
            output.Append(index + 1).Append(" 0 obj\n").Append(objects[index]).Append("\nendobj\n");
        }
        int xref = output.Length;
        output.Append("xref\n0 ").Append(objects.Count + 1).Append("\n0000000000 65535 f \n");
        foreach (int offset in offsets) output.Append(offset.ToString("D10")).Append(" 00000 n \n");
        output.Append("trailer << /Root 1 0 R /Size ").Append(objects.Count + 1).Append(" >>\nstartxref\n").Append(xref).Append("\n%%EOF\n");
        return Encoding.ASCII.GetBytes(output.ToString());
    }
}
