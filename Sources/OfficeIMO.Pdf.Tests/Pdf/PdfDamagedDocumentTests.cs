using System.Text;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfDamagedDocumentTests {
    [Theory]
    [InlineData("1.0", null, "1.4", null)]
    [InlineData("1.1", null, "1.4", null)]
    [InlineData("1.2", null, "1.4", null)]
    [InlineData("1.3", null, "1.4", null)]
    [InlineData("1.3", "1.5", "1.4", "1.5")]
    [InlineData("1.0", "1.2", "1.4", "1.2")]
    [InlineData("1.3", null, "1.5", null, " /Tabs /S")]
    [InlineData("1.0", "1.2", "1.5", "1.5", " /Tabs /S")]
    public void AnOldPdfIsRepairedInTheVersionTheWriterNeeds(string version, string? catalogVersion, string expected, string? expectedCatalog, string page = "") {
        byte[] damaged = Build(2, version, catalogVersion, page, startXref: 99);

        PdfRepairArtifactResult result = PdfRepairArtifact.Create(PdfDocument.Load(damaged));

        Assert.True(result.IsVerified);
        Assert.Equal(expected, result.Preservation.Rewritten.HeaderVersion);
        Assert.Equal(expectedCatalog, result.Preservation.Rewritten.CatalogVersion);
        Assert.Equal(2, result.Preservation.Rewritten.PageCount);
    }

    [Fact]
    public void AnOldPdfCanBeOptimizedAndSanitizedButAnotherWritersVersionChangeIsStillReported() {
        byte[] old = Build(1, "1.3"), newer = Build(1, "1.4");

        Assert.True(PdfOptimizer.Optimize(old, new PdfOptimizationOptions { KeepOriginalWhenNotSmaller = false }).PreservationReport.IsPreserved);
        Assert.True(PdfSanitizer.Sanitize(old).PreservationReport.IsPreserved);
        Assert.Contains(PdfRewritePreservation.Assess(old, newer).Issues, issue => issue.Feature == "SourceStructure.HeaderVersion");
    }

    [Theory]
    [InlineData("attachment")]
    [InlineData("script")]
    [InlineData("sanitize")]
    [InlineData("crop")]
    [InlineData("annotation")]
    [InlineData("bates")]
    [InlineData("optimize")]
    public void AnOldPdfWithATabOrderCanBeEdited(string edit) {
        byte[] old = Build(1, "1.3", page: " /Tabs /S");

        PdfRewritePreservationReport? report = edit switch {
            "attachment" => PdfAttachmentEditor.Add(old, new PdfEmbeddedFile("note.txt", new byte[] { 1 })).PreservationReport,
            "script" => PdfJavaScriptEditor.AddOrReplace(old, "Startup", "app.alert('x');").PreservationReport,
            "sanitize" => PdfSanitizer.Sanitize(old).PreservationReport,
            "crop" => PdfPageEditor.DestructiveCropPages(old, 10, 10, 200, 150, null, null, 1).PreservationReport,
            "annotation" => PdfAnnotationEditor.AddAnnotation(old, new PdfAnnotationCreateOptions { Contents = "note" }).RewritePreservationReport,
            "bates" => Assert.Single(PdfBatesNumberer.Apply(new[] { new PdfBatesDocument(old) }).Documents).Preservation,
            _ => PdfOptimizer.Optimize(old, new PdfOptimizationOptions { KeepOriginalWhenNotSmaller = false }).PreservationReport
        };

        Assert.True(report!.IsPreserved, string.Join(" ", report.Issues.Select(issue => issue.Feature)));
    }

    [Theory]
    [InlineData("<< /Type /Pages /Parent 2 0 R /Count 2 >>", "missing")] // Its /Kids is gone.
    [InlineData("<< /Type /Pages /Parent 2 0 R /Count 2 /Kids 99 0 R >>", "missing")]
    [InlineData("<< /Type /Pages /Parent 2 0 R >>", "warning")] // Nothing says whether it had pages.
    [InlineData("<< /Type /Pages /Parent 2 0 R /Count 0 /Kids [] >>", "sound")]
    [InlineData(null, "warning")] // Every page is there, only the count is wrong.
    public void ComparisonsRefuseABranchThatLostItsPagesButNotAWrongCount(string? branch, string expected) {
        byte[] whole = Build(2), changed = Build(2, branch: branch, count: branch is null ? 5 : branch.Contains("/Count 2", StringComparison.Ordinal) ? 4 : 2);

        AssertComparison(whole, changed, expected);
    }

    // The two pages name their parent, so they are found even when no /Kids array leads to them.
    [Theory]
    [InlineData("/Count 2 /Kids [8 0 R]", "<< /Type /Pages /Parent 2 0 R /Count 2 >>", "warning")]
    [InlineData("/Count 3 /Kids [8 0 R]", "<< /Type /Pages /Parent 2 0 R /Count 3 >>", "missing")]
    [InlineData("/Count 3 /Kids [8 0 R]", "<< /Type /Pages /Parent 2 0 R /Kids [4 0 R 6 0 R 99 0 R] >>", "missing")] // The damage is one level down.
    [InlineData("/Count 2", "null", "warning")]
    [InlineData("/Count 3", "null", "missing")]
    [InlineData("/Count 8 0 R", "2", "warning")]
    [InlineData("/Count 8 0 R", "3", "missing")]
    [InlineData("", "null", "warning")]
    public void ComparisonsCountPagesFoundWithoutKidsBeforeCallingThemLost(string root, string last, string expected) {
        string parent = root.Contains("Kids", StringComparison.Ordinal) ? "/Parent 8 0 R" : "/Parent 2 0 R";
        byte[] changed = Build(2, branch: last, root: "<< /Type /Pages " + root + " >>", parent: parent);

        AssertComparison(Build(2), changed, expected);
    }

    [Fact]
    public void StrictLoadingRefusesAnEmptyBranchWithoutKidsAndRepairCompletesIt() {
        byte[] damaged = Build(2, branch: "<< /Type /Pages /Parent 2 0 R /Count 0 >>");
        var strict = new PdfLoadOptions { ParsingMode = PdfParsingMode.Strict };

        Assert.Throws<OfficeInvalidFileException>(() => PdfReadDocument.Open(damaged, strict));
        Assert.Equal(2, PdfReadDocument.Open(PdfRepairArtifact.Create(PdfDocument.Load(damaged)).ToBytes(), strict).Pages.Count);
    }

    private static void AssertComparison(byte[] whole, byte[] changed, string expected) {
        PdfDocument left = PdfDocument.Load(whole), right = PdfDocument.Load(changed);
        if (expected == "missing") {
            Assert.Contains("missing from it", Assert.Throws<OfficeInvalidFileException>(() => left.Proof.CompareVisual(right)).Message, StringComparison.Ordinal);
            Assert.Throws<OfficeInvalidFileException>(() => PdfTextRedline.Compare(left, right));
            return;
        }
        Assert.Equal(expected == "warning" ? 1 : 0, left.Proof.CompareVisual(right).InputWarnings.Count);
        Assert.False(PdfTextRedline.Compare(left, right).HasChanges);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void ComparisonsRefuseACutOffPdfThatLostPagesAndNameIt(bool first) {
        byte[] whole = Build(4);
        byte[] cut = whole.Take(whole.Length * 6 / 10).ToArray();
        PdfDocument left = PdfDocument.Load(first ? cut : whole), right = PdfDocument.Load(first ? whole : cut);

        var visual = Assert.Throws<OfficeInvalidFileException>(() => left.Proof.CompareVisual(right));
        var text = Assert.Throws<OfficeInvalidFileException>(() => PdfTextRedline.Compare(left, right));

        Assert.Contains(first ? "expected PDF is damaged" : "actual PDF is damaged", visual.Message, StringComparison.Ordinal);
        Assert.Contains(first ? "old PDF is damaged" : "new PDF is damaged", text.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void ComparisonsSayWhichPdfWasOpenedThroughRecovery() {
        byte[] whole = Build(2);
        // Only the cross-reference table at the end is cut off, so every page is still there.
        byte[] cut = whole.Take(Encoding.ASCII.GetString(whole).IndexOf("xref", StringComparison.Ordinal)).ToArray();

        PdfVisualComparisonReport visual = PdfDocument.Load(whole).Proof.CompareVisual(PdfDocument.Load(cut));
        PdfTextRedlineResult text = PdfTextRedline.Compare(PdfDocument.Load(cut), PdfDocument.Load(whole));

        Assert.True(visual.IsMatch);
        string warning = Assert.Single(visual.InputWarnings);
        Assert.StartsWith("The actual PDF is damaged", warning, StringComparison.Ordinal);
        Assert.Contains(warning, visual.ToHtmlGallery(), StringComparison.Ordinal);
        Assert.False(text.HasChanges);
        Assert.StartsWith("The old PDF is damaged", Assert.Single(text.InputWarnings), StringComparison.Ordinal);
        Assert.Contains("opened through recovery", text.ToHtml(), StringComparison.Ordinal);
        Assert.Empty(PdfDocument.Load(whole).Proof.CompareVisual(PdfDocument.Load(whole)).InputWarnings);
    }

    private static byte[] Build(int pages, string version = "1.7", string? catalogVersion = null, string page = "", int? startXref = null, string? branch = null, int? count = null, string? root = null, string parent = "/Parent 2 0 R") {
        var objects = new List<string> {
            "<< /Type /Catalog /Pages 2 0 R" + (catalogVersion is null ? "" : " /Version /" + catalogVersion) + " >>",
            root ?? "<< /Type /Pages /Kids [" + string.Join(" ", Enumerable.Range(0, pages).Select(index => 4 + index * 2 + " 0 R")) +
                (branch is null ? "" : " " + (4 + pages * 2) + " 0 R") + "] /Count " + (count ?? pages) + " >>",
            "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>"
        };
        for (int index = 0; index < pages; index++) {
            string content = "BT /F1 18 Tf 20 100 Td (Page number " + (index + 1) + " with words) Tj ET";
            objects.Add("<< /Type /Page " + parent + " /MediaBox [0 0 300 200] /Contents " + (5 + index * 2) + " 0 R /Resources << /Font << /F1 3 0 R >> >>" + page + " >>");
            objects.Add("<< /Length " + content.Length + " >>\nstream\n" + content + "\nendstream");
        }
        if (branch is not null) objects.Add(branch);
        string text = "%PDF-" + version + "\n", table = "xref\n0 " + (objects.Count + 1) + "\n0000000000 65535 f \n";
        for (int index = 0; index < objects.Count; index++) {
            table += text.Length.ToString("D10") + " 00000 n \n";
            text += (index + 1) + " 0 obj\n" + objects[index] + "\nendobj\n";
        }
        return Encoding.ASCII.GetBytes(text + table + "trailer\n<< /Size " + (objects.Count + 1) + " /Root 1 0 R >>\nstartxref\n" + (startXref ?? text.Length) + "\n%%EOF\n");
    }
}
