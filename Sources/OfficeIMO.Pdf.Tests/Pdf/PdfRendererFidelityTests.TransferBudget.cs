using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed partial class PdfRendererFidelityTests {
    [Theory]
    [InlineData(2, false, true)]
    [InlineData(256, false, false)]
    [InlineData(300, true, true)]
    public void SoftMaskTransferTablesShareThePageWorkBudget(int maximum, bool calculator, bool exceeds) {
        byte[] group = Encoding.ASCII.GetBytes("0.25 g 0 0 100 100 re f");
        byte[] code = Encoding.ASCII.GetBytes("{ 1 exch sub }");
        var function = calculator
            ? ("<< /FunctionType 4 /Domain [0 1] /Range [0 1] /Length " + code.Length + " >>", code)
            : ("<< /FunctionType 2 /Domain [0 1] /C0 [1] /C1 [0] /N 1 >>", Array.Empty<byte>());
        var objects = new List<(string, byte[])> {
            ("<< /Type /XObject /Subtype /Form /BBox [0 0 100 100] /Group << /S /Transparency /CS /DeviceRGB >> /Length " + group.Length + " >>", group),
            function
        };
        byte[] pdf = BuildPdf("/G1 gs /G1 gs /G1 gs 1 0 0 rg 10 10 80 80 re f",
            "<< /ExtGState << /G1 << /SMask << /Type /Mask /S /Luminosity /G 5 0 R /TR 6 0 R >> >> >> >>", objects: objects);
        PdfReadPage page = PdfReadDocument.Open(pdf, new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxFunctionShadingEvaluationWork = maximum }
        }).Pages[0];
        if (exceeds) {
            PdfReadLimitException error = Assert.Throws<PdfReadLimitException>(() => page.ToImage(OfficeImageExportFormat.Png));
            Assert.Equal(PdfReadLimitKind.FunctionShadingEvaluationWork, error.Kind);
        } else {
            OfficeImageExportResult result = page.ToImage(OfficeImageExportFormat.Png);
            AssertColor(PdfRendererQualitySupport.Decode(result.Bytes), 50, 50, 255, 64, 64, tolerance: 3);
        }
    }
    // The page is read by several passes (the table ruling check, the effect timeline, the paint pass) that share one
    // work budget. A transfer function that fails part way still did the work up to the failure, and that work is
    // charged once per page read, as a working transfer's is, even for a soft mask the content never selects.
    [Fact]
    public void FailingSoftMaskTransferIsChargedOncePerPageRead() {
        // 255 x rounds to 10 on the eleventh sample, where 1 / (255 x - 10) has no value.
        byte[] code = Encoding.ASCII.GetBytes("{ 255 mul round 10 sub 1 exch div }");
        byte[] group = Encoding.ASCII.GetBytes("0.25 g 0 0 100 100 re f");
        var content = new StringBuilder("0 g 1 w\n");
        foreach (int y in new[] { 700, 680, 660, 640 }) content.Append("72 ").Append(y).Append(" m 372 ").Append(y).Append(" l S\n");
        foreach (int x in new[] { 72, 172, 272, 372 }) content.Append(x).Append(" 700 m ").Append(x).Append(" 640 l S\n");
        string[][] cells = { new[] { "Code", "Name", "Qty" }, new[] { "A1", "Alpha", "10" }, new[] { "B2", "Beta", "20" } };
        for (int row = 0; row < cells.Length; row++) {
            for (int column = 0; column < cells[row].Length; column++) {
                content.Append("BT /F1 10 Tf 1 0 0 1 ").Append(76 + column * 100).Append(' ').Append(686 - row * 20)
                    .Append(" Tm (").Append(cells[row][column]).Append(") Tj ET\n");
            }
        }
        byte[] pdf = BuildPdf(content.ToString(),
            "<< /Font << /F1 5 0 R >> /ExtGState << /Masked << /SMask << /Type /Mask /S /Luminosity /G 6 0 R /TR 7 0 R >> >> >> >>",
            mediaBox: "0 0 612 792",
            objects: new List<(string, byte[])> {
                ("<< /Type /Font /Subtype /Type1 /BaseFont /Courier >>", Array.Empty<byte>()),
                ("<< /Type /XObject /Subtype /Form /BBox [0 0 100 100] /Group << /S /Transparency /CS /DeviceRGB >> /Length " + group.Length + " >>", group),
                ("<< /FunctionType 4 /Domain [0 1] /Range [0 1] /Length " + code.Length + " >>", code)
            });
        // Eleven samples at eight units each; the limit holds one failed evaluation but not two.
        using PdfDocument document = PdfDocument.Load(pdf, new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxFunctionShadingEvaluationWork = 132 }
        });

        PdfLogicalTable table = Assert.Single(Assert.Single(document.Read().Pages).Tables);

        Assert.Equal(cells, table.Rows.Select(row => row.ToArray()));
    }
}
