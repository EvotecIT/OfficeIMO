using System.IO.Compression;
using System.Text;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfRedactionHiddenCopyTests {
    private const string Font = "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>";

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void AreaRedactionRemovesCopiesNoPageShows(bool usePlan) {
        // Object 3 is the page, 4 the font. The field value, its appearance and XFA, the thumbnail, the comment and the
        // pattern that only filled the removed text all repeat the word.
        byte[] source = Build(
            "/AcroForm << /Fields [6 0 R] /XFA 8 0 R >>",
            "/Annots [6 0 R] /Thumb 9 0 R /PieceInfo << /App << /Private (HIDDENCOPY) >> >>",
            "/Pattern << /P0 10 0 R >>",
            "% HIDDENCOPY\nBT /F1 12 Tf 72 500 Td (Retained) Tj ET /Pattern cs /P0 scn BT /F1 12 Tf 72 700 Td (HIDDENCOPY) Tj ET",
            "<< /Type /Annot /Subtype /Widget /FT /Tx /T (Account) /V (HIDDENCOPY) /DV (HIDDENCOPY) /Rect [70 660 200 680] /P 3 0 R /AP << /N 7 0 R >> >>",
            Stream("/Type /XObject /Subtype /Form /BBox [0 0 130 20] /Resources << /Font << /F1 4 0 R >> >>", "/Tx BMC BT /F1 12 Tf 2 5 Td (HIDDENCOPY) Tj ET EMC"),
            Stream("", "<xdp><Account>HIDDENCOPY</Account></xdp>"),
            Stream("/Width 10 /Height 1 /BitsPerComponent 8 /ColorSpace /DeviceGray", "HIDDENCOPY"),
            Stream("/Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 100 100] /XStep 100 /YStep 100 /Resources << /Font << /F1 4 0 R >> >>", "BT /F1 12 Tf 0 0 Td (HIDDENCOPY) Tj ET"));
        PdfRedactionArea[] areas = { new PdfRedactionArea(1, 60, 650, 250, 70) };
        PdfDocument document = PdfDocument.Load(source);

        if (usePlan) document.Redactions.Apply(document.Redactions.Plan(areas)).ThrowIfUnverified();
        else document.Redactions.Apply(areas);

        byte[] output = document.ToBytes();
        Assert.DoesNotContain("HIDDENCOPY", AllContent(output), StringComparison.Ordinal);
        Assert.Contains("Retained", document.ExtractText(), StringComparison.Ordinal);
        Assert.Empty(PdfReadDocument.Open(output).FormFields);
    }

    [Fact]
    public void FieldShownOutsideTheAreaStaysWithoutItsValue() {
        byte[] source = Build("/AcroForm << /Fields [6 0 R] >>", "/Annots [7 0 R 8 0 R]", "", "BT /F1 12 Tf 72 500 Td (Retained) Tj ET",
            "<< /FT /Tx /T (Account) /V (HIDDENCOPY) /Kids [7 0 R 8 0 R] >>",
            "<< /Type /Annot /Subtype /Widget /Parent 6 0 R /Rect [70 660 200 680] /P 3 0 R >>",
            "<< /Type /Annot /Subtype /Widget /Parent 6 0 R /Rect [70 300 200 320] /P 3 0 R /AP << /N 9 0 R >> >>",
            Stream("/Type /XObject /Subtype /Form /BBox [0 0 130 20] /Resources << /Font << /F1 4 0 R >> >>", "/Tx BMC BT /F1 12 Tf 2 5 Td (HIDDENCOPY) Tj ET EMC"));
        PdfDocument document = PdfDocument.Load(source);

        document.Redactions.Apply(new[] { new PdfRedactionArea(1, 60, 650, 250, 40) });

        byte[] output = document.ToBytes();
        Assert.DoesNotContain("HIDDENCOPY", AllContent(output), StringComparison.Ordinal);
        PdfFormField field = Assert.Single(PdfReadDocument.Open(output).FormFields);
        Assert.Equal("Account", field.Name);
        Assert.Single(field.Widgets);
    }

    [Fact]
    public void PathInARepeatedFormGoesOnlyFromTheCoveredPlacement() {
        byte[] source = Build("", "", "/XObject << /Fm 6 0 R >>", "q 1 0 0 1 100 600 cm /Fm Do Q q 1 0 0 1 100 200 cm /Fm Do Q",
            Stream("/Type /XObject /Subtype /Form /BBox [0 0 50 50]", "0 0 40 40 re f"));
        PdfDocument document = PdfDocument.Load(source);

        document.Redactions.Apply(new[] { new PdfRedactionArea(1, 90, 590, 70, 70) });

        Assert.DoesNotContain(document.Redactions.Plan(new[] { new PdfRedactionArea(1, 110, 610, 5, 5) }).Matches, static match => match.Width is > 30 and < 50);
        Assert.Contains(document.Redactions.Plan(new[] { new PdfRedactionArea(1, 110, 210, 5, 5) }).Matches, static match => match.Kind == PdfRedactionMatchKind.VectorPath);
    }

    [Fact]
    public void TextOnlyAreaOverOcrTextRemovesTheScannedInk() {
        // Ten gray pixels, each its own letter, lie below invisible text.
        byte[] source = Build("", "", "/XObject << /Im 6 0 R >>", "q 100 0 0 20 72 695 cm /Im Do Q BT 3 Tr /F1 12 Tf 72 700 Td (HIDDENWORD) Tj ET",
            Stream("/Type /XObject /Subtype /Image /Width 10 /Height 1 /BitsPerComponent 8 /ColorSpace /DeviceGray", "SCANNEDINK"));
        PdfDocument document = PdfDocument.Load(source);
        PdfRedactionPlan plan = document.Redactions.Plan(new[] { new PdfRedactionArea(1, 70, 690, 110, 30, "scan", PdfRedactionContentScope.TextOnly) });

        Assert.Contains(plan.Findings, static finding => finding.Code == "redaction-plan-invisible-text-underlay");
        document.Redactions.Apply(plan).ThrowIfUnverified();
        Assert.DoesNotContain("SCANNEDINK", AllContent(document.ToBytes()), StringComparison.Ordinal);
    }

    [Fact]
    public void SearchRefusesToLeaveTheTextInsideAnAttachedDocument() {
        using var package = new MemoryStream();
        using (var archive = new ZipArchive(package, ZipArchiveMode.Create, leaveOpen: true))
        using (var writer = new StreamWriter(archive.CreateEntry("word/document.xml").Open())) writer.Write("<w:p><w:r><w:t>HIDDEN</w:t></w:r><w:r><w:t>COPY</w:t></w:r></w:p>");
        PdfDocument document = PdfDocument.Load(Build("/Names << /EmbeddedFiles << /Names [(a.docx) 6 0 R] >> >>", "", "", "BT /F1 12 Tf 72 700 Td (HIDDENCOPY) Tj ET",
            "<< /Type /Filespec /F (a.docx) /EF << /F 7 0 R >> >>", Stream("/Type /EmbeddedFile", PdfEncoding.Latin1GetString(package.ToArray()))));

        PdfRedactionPlan plan = document.Redactions.Search(new PdfRedactionSearchOptions().AddLiteral("HIDDENCOPY"));

        Assert.Throws<InvalidOperationException>(() => document.Redactions.Apply(plan));
        Assert.True(document.Redactions.Apply(plan, new PdfRedactionApplyOptions { CleanupScope = PdfRedactionCleanupScope.Attachments }).IsVerified);
    }

    [Fact]
    public void AreaPlanWarnsWhenTheCoveredTextIsAlsoABookmark() {
        const string page = "BT /F1 12 Tf 72 700 Td (Contoso merger) Tj ET";
        var areas = new[] { new PdfRedactionArea(1, 60, 690, 250, 30) };

        PdfRedactionPlan copied = PdfDocument.Load(Build("/Outlines 6 0 R", "", "", page, "<< /Type /Outlines /First 7 0 R /Last 7 0 R /Count 1 >>",
            "<< /Title (Contoso merger) /Parent 6 0 R /Dest [3 0 R /Fit] >>")).Redactions.Plan(areas);
        PdfRedactionPlan alone = PdfDocument.Load(Build("", "", "", page)).Redactions.Plan(areas);

        Assert.Contains(copied.Findings, static finding => finding.Code == "redaction-plan-text-copies");
        Assert.DoesNotContain(alone.Findings, static finding => finding.Code == "redaction-plan-text-copies");
    }

    [Theory]
    [InlineData(PdfRedactionAppearanceMode.QuantizedWidth)]
    [InlineData(PdfRedactionAppearanceMode.FullLine)]
    public void WiderPrivacyMarksAreVerified(PdfRedactionAppearanceMode appearance) {
        PdfDocument document = PdfDocument.Load(Build("", "", "", "BT /F1 12 Tf 72 700 Td (HIDDENCOPY) Tj ET"));
        PdfRedactionPlan plan = document.Redactions.Plan(new[] { new PdfRedactionArea(1, 70, 695, 95, 16, "name", appearance) });

        PdfRedactionApplyResult result = document.Redactions.Apply(plan);

        Assert.True(result.IsVerified, result.Evidence.Summary);
    }

    private static string AllContent(byte[] pdf) {
        var content = new StringBuilder(PdfEncoding.Latin1GetString(pdf));
        var objects = PdfSyntax.ParseObjects(pdf).Map;
        foreach (PdfStream stream in objects.Values.Select(static item => item.Value).OfType<PdfStream>())
            content.Append('\n').Append(PdfEncoding.Latin1GetString(OfficeIMO.Pdf.Filters.StreamDecoder.DecodeRequired(stream, objects, int.MaxValue)));
        return content.ToString();
    }

    private static string Stream(string dictionary, string content) => $"<< {dictionary} /Length {content.Length} >>\nstream\n{content}\nendstream";

    // Objects 1 to 5 are the catalog, page tree, page, font and page content; extra objects start at 6.
    private static byte[] Build(string catalog, string page, string resources, string content, params string[] extra) {
        var objects = new List<string> {
            $"<< /Type /Catalog /Pages 2 0 R {catalog} >>",
            "<< /Type /Pages /Count 1 /Kids [3 0 R] >>",
            $"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 5 0 R /Resources << /Font << /F1 4 0 R >> {resources} >> {page} >>",
            Font,
            Stream("", content)
        };
        objects.AddRange(extra);
        var pdf = new StringBuilder("%PDF-1.7\n");
        for (int index = 0; index < objects.Count; index++) pdf.Append(index + 1).Append(" 0 obj\n").Append(objects[index]).Append("\nendobj\n");
        pdf.Append("trailer\n<< /Root 1 0 R /Size ").Append(objects.Count + 1).Append(" >>\n%%EOF");
        return PdfEncoding.Latin1GetBytes(pdf.ToString());
    }
}
