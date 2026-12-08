using System.Security.Cryptography;
using System.Text.Json;
using System.Text.RegularExpressions;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfMultilingualLayoutTests {
    [Fact]
    public void SearchableSelectionBoxesWithDifferentGlyphHeightsRemainOneLine() {
        byte[] bytes = PdfDocument.Create().Canvas(canvas => canvas
            .SearchableText("Raport", 47D, 55.429D, 84.45D, 21.356D)
            .SearchableText("jakosci", 138.913D, 53.509D, 86.61D, 23.276D)
            .SearchableText("dokumentu", 236.321D, 54.709D, 142.03D, 17.517D)
            .SearchableText("Separate row", 47D, 90D, 160D, 21D))
            .ToBytes();
        PdfLogicalPage page = Assert.Single(PdfDocument.Load(bytes)
            .Read(new PdfLoadOptions { Profile = PdfReadProfile.Structured }).Pages);
        Assert.Equal(new[] { "Raport jakosci dokumentu", "Separate row" },
            page.Analysis.Lines.Select(static line => line.Text));
        PdfUnderstandingLine heading = page.Analysis.Lines[0];
        Assert.Equal(3, heading.Words.Count);
        // The layout correction must not rewrite the distinct baselines used by selection boxes.
        Assert.True(heading.Words.Max(static word => word.BaselineY) -
            heading.Words.Min(static word => word.BaselineY) > 4D);
        Assert.All(heading.Words.SelectMany(static word => word.SourceRuns),
            run => Assert.Contains(run, page.Analysis.DecodedRuns));
    }

    [Theory]
    [InlineData("latin-0")]
    [InlineData("latin-90")]
    [InlineData("latin-180")]
    [InlineData("latin-270")]
    [InlineData("rtl-0")]
    [InlineData("rtl-90")]
    [InlineData("rtl-180")]
    [InlineData("rtl-270")]
    public void IndependentNativeLayoutPreservesTextOrderTablesCaptionsAndSourceGeometry(string id) {
        string root = Path.Combine(AppContext.BaseDirectory, "MultilingualLayout");
        using JsonDocument manifest = JsonDocument.Parse(File.ReadAllBytes(Path.Combine(root, "manifest.json")));
        JsonElement fixture = manifest.RootElement.GetProperty("cases").EnumerateArray()
            .Single(value => value.GetProperty("id").GetString() == id);
        byte[] source = File.ReadAllBytes(Path.Combine(root, id + "-native.pdf"));
        using (SHA256 digest = SHA256.Create()) {
            string hash = BitConverter.ToString(digest.ComputeHash(source)).Replace("-", string.Empty);
            Assert.Equal(fixture.GetProperty("files").GetProperty("native.pdf").GetString()!.ToUpperInvariant(), hash);
        }
        string[] expected = fixture.GetProperty("readingOrder").EnumerateArray().Select(value => value.GetString()!).ToArray();
        PdfDocumentReadResult read = PdfDocument.Load(source).Read(new PdfLoadOptions { Profile = PdfReadProfile.Structured });
        Assert.Equal(Normalize(string.Join(" ", expected)), Normalize(read.Text));
        PdfLogicalPage page = Assert.Single(read.Pages);
        PdfLogicalTable table = Assert.Single(page.Tables);
        string[][] expectedRows = fixture.GetProperty("table").EnumerateArray()
            .Select(row => row.EnumerateArray().Select(value => value.GetString()!).ToArray()).ToArray();
        Assert.Equal(expectedRows.Length, table.Rows.Count);
        for (int index = 0; index < expectedRows.Length; index++) Assert.Equal(expectedRows[index], table.Rows[index]);
        Assert.Equal(fixture.GetProperty("caption").GetString(), Assert.Single(page.Captions).Text);
        Assert.Contains(page.Headings, heading => heading.Text == expected[0]);

        double expectedAngle = fixture.GetProperty("clockwiseDegrees").GetInt32() switch { 90 => -90D, 180 => 180D, 270 => 90D, _ => 0D };
        Assert.All(page.Analysis.Lines, line => {
            Assert.InRange(Math.Abs(Math.Abs(line.RotationDegrees) - Math.Abs(expectedAngle)), 0D, 0.001D);
            Assert.All(line.Words.SelectMany(word => word.SourceRuns), run => Assert.Contains(run, page.Analysis.DecodedRuns));
            if (expectedAngle != 0D) {
                Assert.NotNull(line.VisualBounds);
                Assert.True(line.VisualBounds!.Right > line.VisualBounds.Left);
                Assert.True(line.VisualBounds.Bottom > line.VisualBounds.Top);
            }
        });
    }

    [Theory]
    [InlineData("latin-90", "latin-0")]
    [InlineData("latin-180", "latin-0")]
    [InlineData("latin-270", "latin-0")]
    [InlineData("rtl-90", "rtl-0")]
    [InlineData("rtl-180", "rtl-0")]
    [InlineData("rtl-270", "rtl-0")]
    public void PageTextOfQuarterTurnLayoutReadsLikeTheUprightLayout(string rotatedId, string uprightId) {
        string root = Path.Combine(AppContext.BaseDirectory, "MultilingualLayout");
        string upright = Assert.Single(PdfDocument.Load(Path.Combine(root, uprightId + "-native.pdf")).Pages).ExtractText();
        string rotated = Assert.Single(PdfDocument.Load(Path.Combine(root, rotatedId + "-native.pdf")).Pages).ExtractText();
        Assert.Equal(Lines(upright), Lines(rotated));
        string uprightColumns = PdfDocument.Load(Path.Combine(root, uprightId + "-native.pdf")).ExtractText(new PdfTextLayoutOptions());
        string rotatedColumns = PdfDocument.Load(Path.Combine(root, rotatedId + "-native.pdf")).ExtractText(new PdfTextLayoutOptions());
        Assert.Equal(Lines(uprightColumns), Lines(rotatedColumns));
    }

    [Theory]
    [InlineData(600D)]
    [InlineData(-600D)]
    public void PageTextOfNearlyQuarterTurnLinesKeepsTheirOrderFarAlongTheBaseline(double along) {
        // Text at 88.5°: the second line sits 12pt below the first in the text's frame but starts 600pt away
        // along the baseline, so ordering by the snapped 90° frame could read it first.
        double radians = 88.5D * Math.PI / 180D, cos = Math.Cos(radians), sin = Math.Sin(radians);
        string Line(double x, double y, string text) => string.Format(System.Globalization.CultureInfo.InvariantCulture,
            "BT /F1 10 Tf {0:0.######} {1:0.######} {2:0.######} {3:0.######} {4:0.###} {5:0.###} Tm ({6}) Tj ET\n",
            cos, sin, -sin, cos, x, y, text);
        string content = Line(300D, 400D, "First line")
            + Line(300D + 12D * sin + along * cos, 400D - 12D * cos + along * sin, "Second line");
        string text = Assert.Single(PdfReadDocument.Open(RawPage("[0 -400 800 1200]", content)).Pages).ExtractText();

        Assert.Equal(new[] { "First line", "Second line" }, Lines(text));
    }

    [Theory]
    [InlineData(90)]
    [InlineData(180)]
    [InlineData(270)]
    public void ColumnTextOfQuarterTurnTwoColumnPageReadsLikeTheUprightPage(int degrees) {
        // Rows of both columns share baselines, so ordering by position across the baseline alone interleaves them.
        string upright = PdfDocument.Load(TwoColumnPage(0)).ExtractText(new PdfTextLayoutOptions());
        string rotated = PdfDocument.Load(TwoColumnPage(degrees)).ExtractText(new PdfTextLayoutOptions());

        Assert.Equal(new[] {
            "Left line 1", "Left line 2", "Left line 3", "Left line 4",
            "Right line 1", "Right line 2", "Right line 3", "Right line 4"
        }, Lines(upright));
        Assert.Equal(Lines(upright), Lines(rotated));
    }

    // A two-column page whose content is turned by the given angle about the centre of a square page.
    private static byte[] TwoColumnPage(int degrees) {
        double radians = degrees * Math.PI / 180D, cos = Math.Cos(radians), sin = Math.Sin(radians);
        var content = new StringBuilder();
        void Line(double x, double y, string text) {
            double dx = x - 400D, dy = y - 400D;
            content.AppendFormat(System.Globalization.CultureInfo.InvariantCulture,
                "BT /F1 10 Tf {0:0.######} {1:0.######} {2:0.######} {3:0.######} {4:0.###} {5:0.###} Tm ({6}) Tj ET\n",
                cos, sin, -sin, cos, 400D + dx * cos - dy * sin, 400D + dx * sin + dy * cos, text);
        }
        for (int row = 1; row <= 4; row++) {
            Line(100D, 614D - row * 14D, "Left line " + row);
            Line(450D, 614D - row * 14D, "Right line " + row);
        }
        return RawPage("[0 0 800 800]", content.ToString());
    }

    private static byte[] RawPage(string mediaBox, string content) {
        var objects = new[] {
            "<< /Type /Catalog /Pages 2 0 R >>",
            "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox " + mediaBox + " /Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>",
            "<< /Length " + content.Length + " >>\nstream\n" + content + "\nendstream",
            "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>"
        };
        var pdf = new StringBuilder("%PDF-1.4\n");
        var offsets = new List<int>();
        for (int index = 0; index < objects.Length; index++) {
            offsets.Add(pdf.Length);
            pdf.Append(index + 1).Append(" 0 obj\n").Append(objects[index]).Append("\nendobj\n");
        }
        int xref = pdf.Length;
        pdf.Append("xref\n0 ").Append(objects.Length + 1).Append("\n0000000000 65535 f \n");
        foreach (int offset in offsets) pdf.Append(offset.ToString("0000000000")).Append(" 00000 n \n");
        pdf.Append("trailer\n<< /Size ").Append(objects.Length + 1).Append(" /Root 1 0 R >>\nstartxref\n").Append(xref).Append("\n%%EOF\n");
        return Encoding.ASCII.GetBytes(pdf.ToString());
    }

    private static string[] Lines(string value) =>
        value.Split('\n').Select(Normalize).Where(static line => line.Length > 0).ToArray();

    private static string Normalize(string value) => Regex.Replace(value.Normalize(NormalizationForm.FormC), @"\s+", " ").Trim();
}
