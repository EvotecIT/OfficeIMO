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
            "% HIDDENCOPY\nBT /F1 12 Tf% HIDDENCOPY\n72 500 Td (Retained) Tj ET% HIDDENCOPY\n/Pattern cs /P0 scn BT /F1 12 Tf 72 700 Td (HIDDENCOPY) Tj ET",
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

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void FieldShownOutsideTheAreaStaysWithoutItsValue(bool usePlan) {
        byte[] source = Build("/AcroForm << /Fields [6 0 R] >>", "/Annots [7 0 R 8 0 R]", "", "BT /F1 12 Tf 72 500 Td (Retained) Tj ET",
            "<< /FT /Tx /T (Account) /V (HIDDENCOPY) /Kids [7 0 R 8 0 R] >>",
            "<< /Type /Annot /Subtype /Widget /Parent 6 0 R /Rect [70 660 200 680] /P 3 0 R >>",
            "<< /Type /Annot /Subtype /Widget /Parent 6 0 R /Rect [70 300 200 320] /P 3 0 R /AP << /N 9 0 R >> >>",
            Stream("/Type /XObject /Subtype /Form /BBox [0 0 130 20] /Resources << /Font << /F1 4 0 R >> /XObject << /Inner 10 0 R >> >>", "/Tx BMC BT /F1 12 Tf 2 5 Td (HIDDENCOPY) Tj ET EMC /Inner Do"),
            Stream("/Type /XObject /Subtype /Form /BBox [0 0 130 20] /Resources << /Font << /F1 4 0 R >> >>", "BT /F1 12 Tf 2 5 Td (HIDDENCOPY) Tj ET"));
        PdfDocument document = PdfDocument.Load(source);

        PdfRedactionArea[] areas = { new PdfRedactionArea(1, 60, 650, 250, 40) };
        if (usePlan) document.Redactions.Apply(document.Redactions.Plan(areas)).ThrowIfUnverified();
        else document.Redactions.Apply(areas);

        byte[] output = document.ToBytes();
        Assert.DoesNotContain("HIDDENCOPY", AllContent(output), StringComparison.Ordinal);
        PdfFormField field = Assert.Single(PdfReadDocument.Open(output).FormFields);
        Assert.Equal("Account", field.Name);
        Assert.Single(field.Widgets);
    }

    [Fact]
    public void UnnamedFieldSharedWithAnotherWidgetLosesItsValueThereToo() {
        byte[] source = Build("/AcroForm << /Fields [6 0 R] >>", "/Annots [7 0 R 8 0 R]", "", "BT /F1 12 Tf 72 500 Td (Retained) Tj ET",
            "<< /FT /Tx /V (HIDDENCOPY) /Kids [7 0 R 8 0 R] >>",
            "<< /Type /Annot /Subtype /Widget /Parent 6 0 R /Rect [70 660 200 680] /P 3 0 R >>",
            "<< /Type /Annot /Subtype /Widget /Parent 6 0 R /Rect [70 300 200 320] /P 3 0 R /AP << /N 9 0 R >> >>",
            Stream("/Type /XObject /Subtype /Form /BBox [0 0 130 20] /Resources << /Font << /F1 4 0 R >> >>", "/Tx BMC BT /F1 12 Tf 2 5 Td (HIDDENCOPY) Tj ET EMC"));
        PdfDocument document = PdfDocument.Load(source);

        document.Redactions.Apply(new[] { new PdfRedactionArea(1, 60, 650, 250, 40) });

        Assert.DoesNotContain("HIDDENCOPY", AllContent(document.ToBytes()), StringComparison.Ordinal);
    }

    [Fact]
    public void UnusedDrawnFontAndSoftMaskDoNotFailVerification() {
        byte[] source = Build("", "", "/ExtGState << /G0 << /SMask << /S /Luminosity /G 7 0 R >> >> >> /Font << /F1 4 0 R /T3 6 0 R >>", "BT /F1 12 Tf 72 700 Td (HIDDENCOPY) Tj ET BT /F1 12 Tf 72 500 Td (Retained) Tj ET",
            "<< /Type /Font /Subtype /Type3 /FontBBox [0 0 10 10] /FontMatrix [0.1 0 0 0.1 0 0] /FirstChar 65 /LastChar 65 /Widths [10] /Encoding << /Differences [65 /a] >> /CharProcs << /a 8 0 R >> /Resources << >> >>",
            Stream("/Type /XObject /Subtype /Form /BBox [0 0 50 50] /Group << /S /Transparency /CS /DeviceGray >>", "0 0 40 40 re f"),
            Stream("", "10 0 0 0 10 10 d1 0 0 10 10 re f"));
        source = PdfEncoding.Latin1GetBytes(PdfEncoding.Latin1GetString(source).Replace("/Resources << /Font << /F1 4 0 R >> /ExtGState", "/Resources << /ExtGState"));
        PdfDocument document = PdfDocument.Load(source);

        PdfRedactionApplyResult result = document.Redactions.Apply(document.Redactions.Plan(new[] { new PdfRedactionArea(1, 60, 690, 250, 30) }));

        Assert.True(result.IsVerified, result.Evidence.Summary);
    }

    [Fact]
    public void FormInSharedResourcesGoesOnlyFromTheCoveredPlacement() {
        const string form = "/Type /XObject /Subtype /Form /BBox [0 0 50 50]";
        byte[] source = Build("", "", "/XObject << /A 6 0 R /C 7 0 R >>", "q 1 0 0 1 100 600 cm /A Do Q q 1 0 0 1 100 200 cm /C Do Q",
            Stream(form + " /Resources 8 0 R", "/Inner Do"), Stream(form + " /Resources 8 0 R", "/Inner Do"),
            "<< /Font << /F1 4 0 R >> /XObject << /Inner 9 0 R >> >>", Stream(form, "BT /F1 12 Tf 5 5 Td (HIDDENCOPY) Tj ET 0 0 40 40 re f"));
        PdfDocument document = PdfDocument.Load(source);

        document.Redactions.Apply(new[] { new PdfRedactionArea(1, 90, 590, 100, 70) });

        PdfRedactionMatch[] kept = document.Redactions.Plan(new[] { new PdfRedactionArea(1, 90, 190, 100, 70) }).Matches.ToArray();
        Assert.Contains(kept, static match => match.Kind == PdfRedactionMatchKind.VectorPath);
        Assert.Contains(kept, static match => match.Kind == PdfRedactionMatchKind.TextBlock);
        Assert.DoesNotContain(document.Redactions.Plan(new[] { new PdfRedactionArea(1, 90, 590, 100, 70) }).Matches, static match => match.Kind == PdfRedactionMatchKind.TextBlock);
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
    public void RepeatedFormLeavesNoOriginalWhenEveryPlacementIsCovered() {
        // The inner form is reached through a form without resources of its own, so the copies take over the page's list.
        byte[] source = Build("", "", "/XObject << /Outer 6 0 R /Inner 7 0 R >>", "q 1 0 0 1 100 600 cm /Outer Do Q q 1 0 0 1 200 600 cm /Outer Do Q",
            Stream("/Type /XObject /Subtype /Form /BBox [0 0 50 50]", "/Inner Do"),
            Stream("/Type /XObject /Subtype /Form /BBox [0 0 50 50]", "1 2 38 39 re f"));
        PdfDocument document = PdfDocument.Load(source);

        document.Redactions.Apply(new[] { new PdfRedactionArea(1, 90, 590, 200, 70) });

        Assert.DoesNotContain("1 2 38 39 re", AllContent(document.ToBytes()), StringComparison.Ordinal);
    }

    [Fact]
    public void PatternSharedWithAnotherPageStaysWhilePainted() {
        const string secondPage = "/Pattern cs /P0 scn 10 10 100 100 re f";
        byte[] source = Build("", "", "/Pattern 6 0 R", "/Pattern cs /P0 scn BT /F1 12 Tf 72 700 Td (HIDDENCOPY) Tj ET",
            "<< /P0 7 0 R >>",
            Stream("/Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 9 9] /XStep 9 /YStep 9 /Resources << >>", "3 4 5 6 re f"),
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 9 0 R /Resources << /Pattern 6 0 R >> >>",
            Stream("", secondPage));
        source = PdfEncoding.Latin1GetBytes(PdfEncoding.Latin1GetString(source).Replace("/Count 1 /Kids [3 0 R]", "/Count 2 /Kids [3 0 R 8 0 R]"));
        PdfDocument document = PdfDocument.Load(source);

        document.Redactions.Apply(new[] { new PdfRedactionArea(1, 60, 690, 250, 30) });

        Assert.Contains("3 4 5 6 re f", AllContent(document.ToBytes()), StringComparison.Ordinal);
    }

    [Fact]
    public void FormKeepsTheFontAndLineWidthItInheritsFromThePage() {
        // The form shows a drawn font it doesn't select, and a hairline that a default line width would push into the area.
        byte[] source = Build("", "", "/XObject << /Fm 6 0 R >> /ExtGState << >>", "BT /F3 12 Tf ET 0.1 w /Fm Do BT /F1 12 Tf 72 700 Td (HIDDENCOPY) Tj ET",
            Stream("/Type /XObject /Subtype /Form /BBox [0 0 600 800]", "BT 72 300 Td (a) Tj ET 72 689.7 m 200 689.7 l S"),
            "<< /Type /Font /Subtype /Type3 /FontBBox [0 0 1000 1000] /FontMatrix [0.001 0 0 0.001 0 0] /FirstChar 97 /LastChar 97 /Widths [1000] /Encoding << /Differences [97 /a] >> /CharProcs << /a 8 0 R >> /Resources << >> >>",
            Stream("", "1000 0 d0 0 0 750 749 re f"));
        source = PdfEncoding.Latin1GetBytes(PdfEncoding.Latin1GetString(source).Replace("/Font << /F1 4 0 R >>", "/Font << /F1 4 0 R /F3 7 0 R >>"));
        PdfDocument document = PdfDocument.Load(source);

        document.Redactions.Apply(new[] { new PdfRedactionArea(1, 60, 690, 250, 30) });

        string content = AllContent(document.ToBytes());
        Assert.Contains("0 0 750 749 re", content, StringComparison.Ordinal);
        Assert.Contains("200 689.7 l", content, StringComparison.Ordinal);
    }

    [Fact]
    public void SearchForTextOnlyRemovesTheScannedInkBelowOcrText() {
        PdfDocument document = PdfDocument.Load(Build("", "", "/XObject << /Im 6 0 R >>", "q 100 0 0 20 72 695 cm /Im Do Q BT 3 Tr /F1 12 Tf 72 700 Td (HIDDENWORD) Tj ET",
            Stream("/Type /XObject /Subtype /Image /Width 1 /Height 1 /BitsPerComponent 8 /ColorSpace /DeviceGray", "S")));

        PdfRedactionPlan plan = document.Redactions.Search(new PdfRedactionSearchOptions { ContentScope = PdfRedactionContentScope.TextOnly }.AddLiteral("HIDDENWORD"));

        Assert.All(plan.Areas, static area => Assert.Equal(PdfRedactionContentScope.TextAndUnderlay, area.ContentScope));
        Assert.NotEmpty(plan.Areas);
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
    public void SearchRefusesToLeaveAnEscapedAttributeInsideAnAttachedDocument() {
        using var package = new MemoryStream();
        using (var archive = new ZipArchive(package, ZipArchiveMode.Create, leaveOpen: true))
        using (var writer = new StreamWriter(archive.CreateEntry("word/document.xml").Open())) writer.Write("<w:hyperlink w:tooltip=\"Client &amp; Partner\"/>");
        PdfDocument document = PdfDocument.Load(Build("/Names << /EmbeddedFiles << /Names [(a.docx) 6 0 R] >> >>", "", "", "BT /F1 12 Tf 72 700 Td (Retained) Tj ET",
            "<< /Type /Filespec /F (a.docx) /EF << /F 7 0 R >> >>", Stream("/Type /EmbeddedFile", PdfEncoding.Latin1GetString(package.ToArray()))));

        PdfRedactionPlan plan = document.Redactions.Search(new PdfRedactionSearchOptions().AddLiteral("Client & Partner"));

        Assert.Throws<InvalidOperationException>(() => document.Redactions.Apply(plan));
    }

    [Theory]
    [InlineData("\u00D0\u00CF\u0011\u00E0\u00A1\u00B1\u001A\u00E1 EncryptedPackage")]
    [InlineData("%PDF-1.7\n1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj\n3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 9 9] >>\nendobj\n4 0 obj\n<< /Broken (\ntrailer\n<< /Root 1 0 R /Size 5 >>\n%%EOF")]
    public void SearchRefusesAnAttachmentItCannotReadCompletely(string attached) {
        PdfDocument document = PdfDocument.Load(Build("/Names << /EmbeddedFiles << /Names [(a.bin) 6 0 R] >> >>", "", "", "BT /F1 12 Tf 72 700 Td (HIDDENCOPY) Tj ET",
            "<< /Type /Filespec /F (a.bin) /EF << /F 7 0 R >> >>", Stream("/Type /EmbeddedFile /Filter /ASCIIHexDecode", string.Concat(attached.Select(static c => ((int)c).ToString("X2"))) + ">")));

        PdfRedactionPlan plan = document.Redactions.Search(new PdfRedactionSearchOptions().AddLiteral("HIDDENCOPY"));

        Assert.Throws<InvalidOperationException>(() => document.Redactions.Apply(plan));
    }

    [Fact]
    public void SearchRefusesToLeaveTheTextInAnEarlierVersionOfAnAttachedPdf() {
        string hidden = string.Concat("BT /F1 12 Tf 72 700 Td (HIDDENCOPY) Tj ET".Select(static c => ((int)c).ToString("X2"))) + ">";
        string first = PdfEncoding.Latin1GetString(Build("", "", "", "BT ET"))
            .Replace(Stream("", "BT ET"), Stream("/Filter /ASCIIHexDecode", hidden));
        first = first.Substring(0, first.IndexOf("trailer", StringComparison.Ordinal));
        string table = "xref\n0 6\n0000000000 65535 f \n" + string.Concat(Enumerable.Range(1, 5).Select(number => first.IndexOf(number + " 0 obj", StringComparison.Ordinal).ToString("D10") + " 00000 n \n"));
        string attached = first + table + $"trailer\n<< /Root 1 0 R /Size 6 >>\nstartxref\n{first.Length}\n%%EOF\n";
        int updated = attached.Length;
        attached += "5 0 obj\n" + Stream("", "BT /F1 12 Tf 72 700 Td (Retained) Tj ET") + "\nendobj\n";
        int second = attached.Length;
        attached += $"xref\n5 1\n{updated:D10} 00000 n \ntrailer\n<< /Root 1 0 R /Size 6 /Prev {first.Length} >>\nstartxref\n{second}\n%%EOF\n";
        Assert.Contains("Retained", PdfDocument.Load(PdfEncoding.Latin1GetBytes(attached)).ExtractText(), StringComparison.Ordinal);

        Assert.Single(PdfSyntax.GetHistoricalRevisionEnds(PdfEncoding.Latin1GetBytes(attached), PdfReadDocument.Open(PdfEncoding.Latin1GetBytes(attached)), default));

        Assert.Throws<InvalidOperationException>(() => ApplySearchWithAttachment(attached));
    }

    [Theory]
    [InlineData("Every file starts with %PDF-1.7 and a line break.")]
    [InlineData("The header is %PDF-1.7 and each entry is 5 obj.")]
    public void TextThatOnlyMentionsThePdfHeaderIsNotRefused(string text) =>
        Assert.True(ApplySearchWithAttachment(text).IsVerified);

    [Fact]
    public void RemovedFieldWithItsOwnValueLeavesTheValueItsGroupGivesOthers() {
        PdfDocument document = PdfDocument.Load(Build("/AcroForm << /Fields [6 0 R] >>", "/Annots [7 0 R 8 0 R]", "", "BT ET",
            "<< /FT /Tx /T (Group) /V (Shared) /Kids [7 0 R 8 0 R] >>",
            "<< /Type /Annot /Subtype /Widget /T (Account) /V (HIDDENCOPY) /Parent 6 0 R /Rect [70 660 200 680] /P 3 0 R >>",
            "<< /Type /Annot /Subtype /Widget /T (Notes) /Parent 6 0 R /Rect [70 300 200 320] /P 3 0 R >>"));

        document.Redactions.Apply(new[] { new PdfRedactionArea(1, 60, 650, 250, 40) });

        byte[] output = document.ToBytes();
        Assert.DoesNotContain("HIDDENCOPY", AllContent(output), StringComparison.Ordinal);
        Assert.Equal("Shared", Assert.Single(PdfReadDocument.Open(output).FormFields).Value);
    }

    [Theory]
    [InlineData("/G", " EI q %pixels\nABCDEF", 20)]
    [InlineData("/CustomRGB", "AAAAAAA%pixels\nBBBBBB", 7)]
    public void PixelsThatLookLikeContentStay(string colorSpace, string pixels, int width) {
        PdfDocument document = PdfDocument.Load(Build("", "", "/ColorSpace << /CustomRGB /DeviceRGB >>", "BT /F1 12 Tf 72 700 Td (HIDDENCOPY) Tj ET q 40 0 0 40 72 400 cm BI /W " + width + " /H 1 /BPC 8 /CS " + colorSpace + " ID " + pixels + " EI Q % note\n"));

        document.Redactions.Apply(new[] { new PdfRedactionArea(1, 60, 690, 250, 30) });

        string content = AllContent(document.ToBytes());
        Assert.Contains(pixels, content, StringComparison.Ordinal);
        Assert.DoesNotContain("% note", content, StringComparison.Ordinal);
    }

    private static PdfRedactionApplyResult ApplySearchWithAttachment(string attached) {
        PdfDocument document = PdfDocument.Load(Build("/Names << /EmbeddedFiles << /Names [(a.bin) 6 0 R] >> >>", "", "", "BT /F1 12 Tf 72 700 Td (HIDDENCOPY) Tj ET",
            "<< /Type /Filespec /F (a.bin) /EF << /F 7 0 R >> >>", Stream("/Type /EmbeddedFile", attached)));
        return document.Redactions.Apply(document.Redactions.Search(new PdfRedactionSearchOptions().AddLiteral("HIDDENCOPY")));
    }

    [Fact]
    public void SoftMaskOfAnInlineImageStays() {
        byte[] source = Build("", "", "/ExtGState << /G0 << /SMask << /S /Luminosity /G 6 0 R >> >> >>",
            "BT /F1 12 Tf 72 700 Td (HIDDENCOPY) Tj ET q /G0 gs 40 0 0 40 72 400 cm BI /W 1 /H 1 /BPC 8 /CS /G ID A EI Q",
            Stream("/Type /XObject /Subtype /Form /BBox [0 0 50 50] /Group << /S /Transparency /CS /DeviceGray >>", "0 0 40 40 re f"));
        PdfDocument document = PdfDocument.Load(source);

        document.Redactions.Apply(new[] { new PdfRedactionArea(1, 60, 690, 250, 30) });

        Assert.Contains("/Luminosity", AllContent(document.ToBytes()), StringComparison.Ordinal);
    }

    [Fact]
    public void SearchRefusesToLeaveUtf16TextInsideAnAttachedArchive() {
        const string word = "\u79D8\u5BC6";
        using var package = new MemoryStream();
        using (var archive = new ZipArchive(package, ZipArchiveMode.Create, leaveOpen: true))
        using (var writer = new StreamWriter(archive.CreateEntry("note.txt").Open(), Encoding.Unicode)) writer.Write(word);
        PdfDocument document = PdfDocument.Load(Build("/Names << /EmbeddedFiles << /Names [(a.zip) 6 0 R] >> >>", "", "", "BT /F1 12 Tf 72 700 Td (Retained) Tj ET",
            "<< /Type /Filespec /F (a.zip) /EF << /F 7 0 R >> >>", Stream("/Type /EmbeddedFile", PdfEncoding.Latin1GetString(package.ToArray()))));

        PdfRedactionPlan plan = document.Redactions.Search(new PdfRedactionSearchOptions().AddLiteral(word));

        Assert.Throws<InvalidOperationException>(() => document.Redactions.Apply(plan));
    }

    [Fact]
    public void NestedPdfsInOrdinaryStreamsStopAtTheDepthLimit() {
        string nested = PdfEncoding.Latin1GetString(Build("", "", "", "BT /F1 12 Tf 72 700 Td (Retained) Tj ET"));
        for (int depth = 0; depth < 8; depth++) nested = PdfEncoding.Latin1GetString(Build("/Extra 6 0 R", "", "", "BT /F1 12 Tf 72 700 Td (Retained) Tj ET", Stream("", nested)));
        PdfDocument document = PdfDocument.Load(Build("/Names << /EmbeddedFiles << /Names [(a.pdf) 6 0 R] >> >>", "", "", "BT /F1 12 Tf 72 700 Td (HIDDENCOPY) Tj ET",
            "<< /Type /Filespec /F (a.pdf) /EF << /F 7 0 R >> >>", Stream("/Type /EmbeddedFile", nested)));

        PdfRedactionPlan plan = document.Redactions.Search(new PdfRedactionSearchOptions().AddLiteral("HIDDENCOPY"));

        Assert.Throws<InvalidOperationException>(() => document.Redactions.Apply(plan));
    }

    [Fact]
    public void SearchRefusesToLeaveTheTextInAnUnusedFormOfAnAttachedPdf() {
        string attached = "\r\n" + PdfEncoding.Latin1GetString(Build("", "", "/XObject << /Fm 6 0 R >>", "BT /F1 12 Tf 72 700 Td (Retained) Tj ET",
            Stream("/Type /XObject /Subtype /Form /BBox [0 0 50 50] /Filter /ASCIIHexDecode", string.Concat("BT (HIDDENCOPY) Tj ET".Select(static c => ((int)c).ToString("X2"))) + ">")));
        PdfDocument document = PdfDocument.Load(Build("/Names << /EmbeddedFiles << /Names [(a.pdf) 6 0 R] >> >>", "", "", "BT /F1 12 Tf 72 700 Td (HIDDENCOPY) Tj ET",
            "<< /Type /Filespec /F (a.pdf) /EF << /F 7 0 R >> >>", Stream("/Type /EmbeddedFile", attached)));

        PdfRedactionPlan plan = document.Redactions.Search(new PdfRedactionSearchOptions().AddLiteral("HIDDENCOPY"));

        Assert.Throws<InvalidOperationException>(() => document.Redactions.Apply(plan));
    }

    [Fact]
    public void AreaPlanWarnsAboutAnUnusedFormNamedLikeAUsedOne() {
        const string form = "/Type /XObject /Subtype /Form /BBox [0 0 50 50]";
        byte[] source = Build("", "", "/XObject << /Fm 6 0 R >>", "BT /F1 12 Tf 72 700 Td (Contoso merger) Tj ET /Fm Do",
            Stream(form, "0 0 5 5 re f"),
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 9 0 R /Resources << /XObject << /Fm 8 0 R >> >> >>",
            Stream(form + " /Resources << /Font << /F1 4 0 R >> >>", "BT /F1 12 Tf (Contoso merger) Tj ET"),
            Stream("", "0 0 5 5 re f"));
        source = PdfEncoding.Latin1GetBytes(PdfEncoding.Latin1GetString(source).Replace("/Count 1 /Kids [3 0 R]", "/Count 2 /Kids [3 0 R 7 0 R]"));

        PdfRedactionPlan plan = PdfDocument.Load(source).Redactions.Plan(new[] { new PdfRedactionArea(1, 60, 690, 250, 30) });

        Assert.Contains(plan.Findings, static finding => finding.Code == "redaction-plan-text-copies");
    }

    [Fact]
    public void AreaPlanWarnsWhenTheCoveredTextIsAlsoABookmark() {
        // Two runs with a gap between them and no space.
        const string page = "BT /F1 12 Tf 72 700 Td (Contoso) Tj 60 0 Td (merger) Tj ET";
        var areas = new[] { new PdfRedactionArea(1, 60, 690, 250, 30) };

        PdfRedactionPlan copied = PdfDocument.Load(Build("/Outlines 6 0 R", "", "", page, "<< /Type /Outlines /First 7 0 R /Last 7 0 R /Count 1 >>",
            "<< /Title (Contoso merger) /Parent 6 0 R /Dest [3 0 R /Fit] >>")).Redactions.Plan(areas);
        PdfRedactionPlan alone = PdfDocument.Load(Build("", "", "", page)).Redactions.Plan(areas);

        Assert.Contains(copied.Findings, static finding => finding.Code == "redaction-plan-text-copies");
        Assert.DoesNotContain(alone.Findings, static finding => finding.Code == "redaction-plan-text-copies");
    }

    [Fact]
    public void AreaPlanWarnsAboutOneWordOfALineThatIsAlsoInTheTitle() {
        // One run draws the whole line. The rectangle marks its last word and grazes the letter before it.
        PdfDocument document = PdfDocument.Load(Build("", "", "", "BT /F1 12 Tf 72 700 Td (Account belongs to Contoso) Tj ET"));
        document.UpdateProperties(new PdfDocumentProperties { Title = "Contoso report" });
        PdfRedactionArea word = Assert.Single(document.Redactions.Search(new PdfRedactionSearchOptions { TextSelection = PdfRedactionTextSelection.MatchedGlyphs }.AddLiteral("Contoso")).Areas);

        PdfRedactionPlan copied = document.Redactions.Plan(new[] { new PdfRedactionArea(1, word.X - 4, word.Y, word.Width + 8, word.Height) });
        PdfRedactionPlan shaped = document.Redactions.Plan(new[] { PdfRedactionRegion.Polygon(1, new[] {
            new PdfRedactionPoint(word.X, word.Y), new PdfRedactionPoint(word.X + word.Width, word.Y),
            new PdfRedactionPoint(word.X + word.Width, word.Y + word.Height), new PdfRedactionPoint(word.X, word.Y + word.Height) }) });
        PdfRedactionPlan alone = document.Redactions.Plan(new[] { new PdfRedactionArea(1, 70, word.Y, 40, word.Height) });

        Assert.Contains(copied.Findings, static finding => finding.Code == "redaction-plan-text-copies");
        Assert.Contains(shaped.Findings, static finding => finding.Code == "redaction-plan-text-copies");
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

    [Fact]
    public void ArtworkAroundAPrivacyMarkIsNotTakenForTheMark() {
        byte[] source = Build("", "", "", "0 600 612 192 re f");
        PdfRedactionPlan plan = PdfDocument.Load(source).Redactions.Plan(new[] { new PdfRedactionArea(1, 70, 695, 95, 16, "name", PdfRedactionAppearanceMode.FullLine) });

        byte[] unchanged = source.Concat(new byte[] { (byte)'\n' }).ToArray();
        Assert.False(PdfDocument.Load(unchanged).Redactions.VerifyAppliedPlan(plan, new PdfRedactionVerificationOptions()).IsVerified);
    }

    [Fact]
    public void TheReviewedSourceItselfIsNeverVerified() {
        byte[] source = Build("", "", "", "60 690 120 30 re f");
        PdfRedactionPlan plan = PdfDocument.Load(source).Redactions.Plan(new[] { new PdfRedactionArea(1, 70, 690, 100, 30, "name", PdfRedactionAppearanceMode.QuantizedWidth) });

        Assert.False(PdfDocument.Load(source).Redactions.VerifyAppliedPlan(plan, new PdfRedactionVerificationOptions()).IsVerified);
    }

    [Fact]
    public void UnusedFormsThatShareAndRepeatResourcesAreEachCheckedOnce() {
        // Every form lists the next one twice, so there are 2^60 ways to the last, which leads back to the first.
        const int count = 60, first = 6;
        string[] forms = Enumerable.Range(0, count).Select(index => {
            int next = first + (index + 1) % count;
            return Stream($"/Type /XObject /Subtype /Form /BBox [0 0 99 99] /Resources << /XObject << /A {next} 0 R /B {next} 0 R >> >>", "0 0 1 1 re f");
        }).ToArray();
        byte[] source = Build("", "", "/XObject << /Unused 6 0 R >>",
            "BT /F1 12 Tf 20 100 Td (SECRET) Tj ET BT /F1 12 Tf 20 50 Td (Kept) Tj ET", forms);

        PdfRedactionApplyResult result = PdfDocument.Load(source).Redactions.Apply(PdfDocument.Load(source).Redactions.Search(new PdfRedactionSearchOptions().AddLiteral("SECRET")));

        Assert.True(result.IsVerified);
        Assert.DoesNotContain("SECRET", AllContent(result.Pdf), StringComparison.Ordinal);
        Assert.Contains("Kept", PdfDocument.Load(result.Pdf).ExtractText(), StringComparison.Ordinal);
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
