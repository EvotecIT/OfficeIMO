using System.Text.Json;
using OfficeIMO.Web.Converter.Engine;
using Xunit;

namespace OfficeIMO.Web.Converter.Tests;

/// <summary>Runs the engine's tool handlers in-process, the same way engine-worker.js calls them in the browser.</summary>
public sealed class EngineToolTests {
    [Fact]
    public void MpxExportReopensExpandedCustomFieldsWithoutRaisingUploadLimits() {
        var input = new System.Text.StringBuilder("MPX,Fixture,4.0,ANSI\r\n61,90,98,1,4,5,6,7,8,9,10,11,12,13\r\n");
        for (int id = 1; id <= 7000; id++)
            input.Append(FormattableString.Invariant($"70,{id},{id},Task,A,B,C,D,E,F,G,H,I,J\r\n"));
        var session = new ToolSession();
        session.Stage(0, System.Text.Encoding.ASCII.GetBytes(input.ToString()), "custom.mpx");
        var result = ProjectTool.Run(session, Options(("output", "xml"), ("currency", "EUR")));
        Assert.True(result.Ok, result.Verdict.Title);
        byte[] bytes = session.Artifact(0);
        Assert.True(bytes.Length <= Project.ProjectLoadOptions.UntrustedDefaults.MaxInputBytes);
        using var xml = Project.ProjectDocument.Load(new MemoryStream(bytes));
        Assert.Equal(7000, xml.Inspect().TaskCount);
        Assert.Equal("ABCDEFGHIJ", string.Concat(xml.Tasks.GetByUid(7000).CustomFields.Select(field => field.Value)));
        session.Stage(0, bytes, "custom.xml");
        Assert.Throws<OfficeLimitExceededException>(() => ProjectTool.Run(session, Options()));
    }

    [Fact]
    public void MpxExportRequiresAnExplicitCurrencyAndWritesItToXml() {
        var session = new ToolSession();
        session.Stage(0, System.Text.Encoding.ASCII.GetBytes("MPX,Fixture,4.0,ANSI\r\n61,90,98,1,40\r\n70,1,1,Task,1d\r\n"), "task.mpx");
        Assert.False(ProjectTool.Run(session, Options(("output", "xml"))).Ok);
        var result = ProjectTool.Run(session, Options(("output", "xml"), ("currency", "eur")));
        Assert.True(result.Ok, result.Verdict.Title);
        using var xml = OfficeIMO.Project.ProjectDocument.Load(new MemoryStream(session.Artifact(0)));
        Assert.Equal("EUR", xml.Settings.CurrencyCode);
        Assert.Equal("Task", Assert.Single(xml.AllTasks).Name);
    }

    [Fact]
    public void ScheduleExportsReopenAndRejectAnIncompatibleTargetWithoutReusingAnArtifact() {
        var session = new ToolSession();
        byte[] source = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "wwwroot", "samples", "delivery.mpp"));
        session.Stage(0, source, "delivery.mpp");
        var gantt = ProjectTool.Run(session, Options(("output", "gantt")));
        Assert.True(gantt.Ok, gantt.Verdict.Title);
        var svg = System.Xml.Linq.XDocument.Parse(System.Text.Encoding.UTF8.GetString(session.Artifact(0)));
        Assert.Equal("svg", svg.Root!.Name.LocalName);
        Assert.Contains("Build", svg.Root.Value);
        var xml = ProjectTool.Run(session, Options(("output", "xml")));
        Assert.True(xml.Ok, xml.Verdict.Title);
        using var schedule = Project.ProjectDocument.Load(new MemoryStream(session.Artifact(0)));
        Assert.Equal(Project.ProjectFileFormat.Xml, schedule.Inspect().DefaultSaveFormat);
        Assert.Equal("Build", schedule.Tasks.GetByUid(3).Name);
        Assert.False(ProjectTool.Run(session, Options(("output", "mpp"))).Ok);
        Assert.Throws<ArgumentOutOfRangeException>(() => session.Artifact(0));

        using var plan = Project.ProjectDocument.Create();
        plan.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
        plan.Calendar = plan.Calendars.AddStandardWorkingWeek();
        var task = plan.Tasks.Add("Install");
        task.Duration = Project.ProjectDuration.WorkingDays(2);
        plan.Recalculate(new Project.ProjectScheduleOptions { CalculateAssignments = true });
        session.Stage(0, System.Text.Encoding.UTF8.GetBytes(plan.ToXml()), "source.xml");
        var created = ProjectTool.Run(session, Options(("output", "mpp")));
        Assert.True(created.Ok, created.Verdict.Title);
        using var native = Project.ProjectDocument.Load(new MemoryStream(session.Artifact(0)));
        Assert.Equal(Project.ProjectFileFormat.Mpp14, native.Inspect().DefaultSaveFormat);
        Assert.Equal(task.Finish, native.Tasks.GetByUid(task.Uid).Finish);
        plan.Settings.ExternallyEdited = true;
        session.Stage(0, System.Text.Encoding.UTF8.GetBytes(plan.ToXml()), "source.xml");
        Assert.False(ProjectTool.Run(session, Options(("output", "mpp"))).Ok);
        Assert.Throws<ArgumentOutOfRangeException>(() => session.Artifact(0));
    }

    [Fact]
    public void ScheduleInspectionAndRenameKeepTheSourceAndDiscardStaleDownloads() {
        var session = new ToolSession();
        byte[] source = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "wwwroot", "samples", "delivery.mpp"));
        using var original = Project.ProjectDocument.Load(new MemoryStream(source));
        var task = original.AllTasks.First(t => t.Uid > 0 && t.IsNull != true);
        string uid = task.Uid.ToString(System.Globalization.CultureInfo.InvariantCulture);
        session.Stage(0, source.ToArray(), "Delivery.mpp");
        var report = ProjectTool.Run(session, Options());
        Assert.True(report.Ok);
        Assert.Contains(uid + "\t" + task.Name, System.Text.Encoding.UTF8.GetString(session.Artifact(0)));
        var edit = ProjectTool.Run(session, Options(("uid", uid), ("name", "Łódź")));
        Assert.True(edit.Ok, edit.Verdict.Title);
        using var copy = Project.ProjectDocument.Load(new MemoryStream(session.Artifact(0)));
        Assert.Equal("Łódź", copy.Tasks.GetByUid(task.Uid).Name);
        Assert.Equal(task.Start, copy.Tasks.GetByUid(task.Uid).Start);
        Assert.Contains(uid + "\tŁódź", System.Text.Encoding.UTF8.GetString(session.Artifact(1)));
        Assert.Equal(source, session.Input().Bytes);
        Assert.False(ProjectTool.Run(session, Options(("uid", uid))).Ok);
        Assert.Throws<ArgumentOutOfRangeException>(() => session.Artifact(0));
        Assert.False(ProjectTool.Run(session, Options(("uid", "9000000"), ("name", "Missing"))).Ok);
        Assert.Throws<ArgumentOutOfRangeException>(() => session.Artifact(0));
    }

    [Theory]
    [InlineData("BT /F1 18 Tf 20 80 Td (Hello) Tj ET")]
    [InlineData("q UnknownPaint Q")]
    public void IncompletePdfComparisonDoesNotClaimIdenticalFilesDiffer(string content) {
        byte[] pdf = System.Text.Encoding.ASCII.GetBytes(string.Join("\n", new[] {
            "%PDF-1.4", "1 0 obj", "<< /Type /Catalog /Pages 2 0 R >>", "endobj",
            "2 0 obj", "<< /Type /Pages /Count 1 /Kids [3 0 R] >>", "endobj",
            "3 0 obj", "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 180] /Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>", "endobj",
            "4 0 obj", "<< /Length " + content.Length + " >>", "stream", content, "endstream", "endobj",
            "5 0 obj", "<< /Type /Font /Subtype /Type1 /BaseFont /CustomSans /Encoding /WinAnsiEncoding >>", "endobj",
            "trailer", "<< /Root 1 0 R /Size 6 >>", "%%EOF", ""
        }));
        var session = new ToolSession();
        session.Stage(0, pdf, "expected.pdf");
        session.Stage(1, pdf, "actual.pdf");

        ToolResultDocument result = PdfTool.Run(session, "compare", "run", Options());

        Assert.True(result.Ok);
        Assert.Equal("The comparison is incomplete", result.Verdict.Title);
        Assert.Contains(result.Facts, fact => fact.Label == "Incomplete pages" && fact.Value == "1");
        Assert.Contains("1 incomplete page", System.Text.Encoding.UTF8.GetString(session.Artifact(0)), StringComparison.Ordinal);
    }

    private static byte[] Sample(string name) => File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "samples", name));

    private static ToolOptions Options(params (string Key, string Value)[] values) =>
        new(values.ToDictionary(static pair => pair.Key, static pair => pair.Value, StringComparer.Ordinal));

    [Theory]
    [InlineData(0xd800)]
    [InlineData(0xdc00)]
    public void WorkerTextTransportPreservesUnpairedCodeUnitsForReviewAndRemoval(int unit) {
        string text = "a" + (char)unit + "b\u200bc";
        byte[] bytes = text.SelectMany(character => new[] { (byte)character, (byte)(character >> 8) }).ToArray();
        string json = JsonSerializer.Serialize(new Dictionary<string, string> { ["_utf16:text"] = Convert.ToBase64String(bytes) });
        var session = new ToolSession();
        var reviewed = TextTool.Run(session, "inspect", ToolOptions.Parse(json));
        Assert.True(reviewed.Ok);
        Assert.Equal(text, reviewed.Preview!.Text);
        Assert.Contains(reviewed.Items, item => item.Title.StartsWith("Broken character", StringComparison.Ordinal));
        Assert.Equal(2, reviewed.Items.Length);
        using var serialized = JsonDocument.Parse(JsonSerializer.Serialize(reviewed, EngineJsonContext.Default.ToolResultDocument));
        Assert.Equal(Convert.ToBase64String(bytes), serialized.RootElement.GetProperty("preview").GetProperty("textUtf16").GetString());
        string partialJson = JsonSerializer.Serialize(new Dictionary<string, string> {
            ["_utf16:text"] = Convert.ToBase64String(bytes), ["remove"] = "f1"
        });
        Assert.Throws<System.Text.EncoderFallbackException>(() => TextTool.Run(session, "remove", ToolOptions.Parse(partialJson)));
        string removeJson = JsonSerializer.Serialize(new Dictionary<string, string> {
            ["_utf16:text"] = Convert.ToBase64String(bytes), ["remove"] = "f0,f1"
        });
        var removed = TextTool.Run(session, "remove", ToolOptions.Parse(removeJson));
        Assert.True(removed.Ok);
        Assert.Equal("abc", System.Text.Encoding.UTF8.GetString(session.Artifact(0)));
        Assert.Equal(text, removed.Preview!.Text);
    }

    [Theory]
    [InlineData(300_000)]
    [InlineData(1_048_573)]
    public void TextFileReviewScansTheEntireAdvertisedByteAllowance(int prefixCharacters) {
        var session = new ToolSession();
        byte[] input = System.Text.Encoding.UTF8.GetBytes(new string('a', prefixCharacters) + "\u200b");
        session.Stage(0, input, "large-text.txt");

        ToolResultDocument result = TextTool.Run(session, "inspect", Options(("source", "file")));

        Assert.True(result.Ok);
        Assert.Single(result.Items);
        Assert.Equal(prefixCharacters + 1, result.Preview!.Text!.Length);
        Assert.EndsWith("\u200b", result.Preview.Text, StringComparison.Ordinal);
        Assert.Contains(result.Facts, fact => fact.Label == "Characters" && fact.Value ==
            (prefixCharacters + 1).ToString("N0", System.Globalization.CultureInfo.InvariantCulture));
    }

    [Fact]
    public void TextFileReviewAndCleanCopyPreserveNameEncodingAndPreamble() {
        var session = new ToolSession();
        byte[] input = System.Text.Encoding.Unicode.GetPreamble().Concat(System.Text.Encoding.Unicode.GetBytes("Visible\u200b text")).ToArray();
        session.Stage(0, input, "UTF16-original.txt");
        var review = TextTool.Run(session, "inspect", Options(("source", "file")));
        Assert.Contains(review.Facts, fact => fact.Label == "Encoding" && fact.Value == "UTF-16");
        Assert.Contains(review.Facts, fact => fact.Label == "File" && fact.Value == "UTF16-original.txt");
        var removed = TextTool.Run(session, "remove", Options(("source", "file"), ("remove", review.Items[0].Id)));
        var artifact = Assert.Single(removed.Artifacts, item => item.Role == "primary");
        Assert.Equal("UTF16-original-cleaned.txt", artifact.FileName);
        Assert.Equal("text/plain;charset=utf-16", artifact.ContentType);
        byte[] actual = session.Artifact(artifact.Index);
        Assert.Equal(System.Text.Encoding.Unicode.GetPreamble(), actual.Take(2));
        Assert.Equal("Visible text", System.Text.Encoding.Unicode.GetString(actual, 2, actual.Length - 2));
    }

    [Fact]
    public void WordToPdf_ReturnsAPreviewableFileAndAPlainVerdict() {
        var session = new ToolSession();
        session.Stage(0, Sample("business-summary.docx"), "summary.docx");
        ToolResultDocument result = ConvertTool.Run(session, "docx-pdf", "convert", Options(("profile", "faithful")));

        Assert.True(result.Ok);
        Assert.StartsWith("PDF ready", result.Verdict.Title, StringComparison.Ordinal);
        Assert.Equal("good", result.Verdict.Tone);
        Assert.DoesNotContain("Faithful", result.Verdict.Detail, StringComparison.Ordinal);
        ToolArtifact primary = Assert.Single(result.Artifacts, static artifact => artifact.Role == "primary");
        Assert.Equal("application/pdf", primary.ContentType);
        Assert.Contains(result.Artifacts, static artifact => artifact.Role == "report");
        Assert.Equal("pdf", result.Preview!.Kind);
        Assert.Contains(result.Facts, static fact => fact.Label == "PDF type" && fact.Value == "Standard");
        Assert.Equal((byte)'%', session.Artifact(primary.Index)[0]);
    }

    [Fact]
    public void MarkdownToHtml_ReturnsASandboxableHtmlPreviewWithSource() {
        var session = new ToolSession();
        ToolResultDocument result = ConvertTool.Run(session, "markdown-html", "convert", Options(("text", "# Title\n\n- one\n- two")));
        Assert.True(result.Ok);
        Assert.Equal("html", result.Preview!.Kind);
        Assert.Contains("<h1", result.Preview.Html!, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void ConversionWithoutInputExplainsWhatIsMissing() {
        var session = new ToolSession();
        Assert.Throws<InvalidOperationException>(() => ConvertTool.Run(session, "docx-pdf", "convert", Options()));
        Assert.Throws<NotSupportedException>(() => ConvertTool.Run(session, "no-such-route", "convert", Options()));
    }

    [Fact]
    public void CleanBeforeSharing_ImageUnsignedCredentialDoesNotEstablishCertificateIdentity() {
        var session = new ToolSession();
        session.Stage(0, Sample("unsigned-credential-12-actions.png"), "unsigned.png");
        ToolResultDocument result = ShareTool.Run(session, "inspect", Options());
        Assert.Contains(result.Facts, fact => fact.Label == "Certificate subject" && fact.Value.Contains("unverified", StringComparison.OrdinalIgnoreCase));
        Assert.Contains("unverified", result.Verdict.Detail, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("signed by", result.Verdict.Detail, StringComparison.OrdinalIgnoreCase);
        Assert.Contains(result.Items, item => item.Id == ProvenanceText.Manifests && item.Detail.Contains("not verified", StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public void CleanBeforeSharing_ImageInspectNamesTheRecordAndRemoveReportsWhatChanged() {
        var session = new ToolSession();
        session.Stage(0, Sample("provenance-demo.png"), "demo.png");

        ToolResultDocument inspect = ShareTool.Run(session, "inspect", Options());
        Assert.True(inspect.Ok);
        Assert.Equal("warn", inspect.Verdict.Tone);
        ToolItem label = Assert.Single(inspect.Items, static item => item.Group == ProvenanceText.Group && item.Selectable);
        Assert.Equal(ProvenanceText.Declarations, label.Id);
        Assert.False(label.Selected);
        Assert.Contains("generative AI", label.Detail, StringComparison.Ordinal);
        Assert.DoesNotContain("iTXt", label.Detail, StringComparison.Ordinal);

        ToolResultDocument removed = ShareTool.Run(session, "remove", Options(("remove", ProvenanceText.Declarations)));
        Assert.True(removed.Ok);
        Assert.Equal("good", removed.Verdict.Tone);
        Assert.StartsWith("Clean copy ready", removed.Verdict.Title, StringComparison.Ordinal);
        Assert.Contains(removed.Items, static item => item.Id == ProvenanceText.Declarations && item.State == ToolState.Removed);
        Assert.Contains(removed.Items, static item => item.Id == "content" && item.State == ToolState.Kept);
        Assert.Equal("image", removed.Preview!.Kind);
    }

    [Fact]
    public void CleanBeforeSharing_ImageKeepingARecordIsReportedAsTheVisitorsChoice() {
        var session = new ToolSession();
        session.Stage(0, Sample("provenance-demo.png"), "demo.png");
        Assert.Throws<InvalidOperationException>(() => ShareTool.Run(session, "remove", Options()));
        ToolResultDocument result = ShareTool.Run(session, "remove", Options(("remove", ProvenanceText.Manifests)));
        Assert.Contains(result.Items, static item => item.Id == ProvenanceText.Declarations + "-kept" && item.State == ToolState.Kept);
        Assert.Equal("Nothing was removed", result.Verdict.Title);
    }

    [Fact]
    public void CleanBeforeSharing_OfficeDefaultsRemovePersonalDataAndKeepOriginRecordsAndVisibleContent() {
        var session = new ToolSession();
        session.Stage(0, Sample("share-ready-sample.docx"), "proposal.docx");

        ToolResultDocument inspect = ShareTool.Run(session, "inspect", Options());
        Assert.True(inspect.Ok);
        Assert.Contains(inspect.Items, static item => item.Id == "comments" && item.Selectable && item.Selected);
        Assert.Contains(inspect.Items, static item => item.Id == "image-metadata" && item.Selected);
        // Changing what readers see, or what the file discloses about its origin, is never preselected.
        Assert.Contains(inspect.Items, static item => item.Id == "tracked-changes" && item.Selectable && !item.Selected);
        Assert.Contains(inspect.Items, static item => item.Id == "hidden-content" && !item.Selected);
        Assert.Contains(inspect.Items, static item => item.Id == ProvenanceText.Declarations && !item.Selected && item.Group == ProvenanceText.Group);
        Assert.Contains(inspect.Items, static item => item.Group == ShareTool.AccessibilityGroup);

        string preselected = string.Join(",", inspect.Items.Where(static item => item.Selected).Select(static item => item.Id));
        ToolResultDocument removed = ShareTool.Run(session, "remove", Options(("remove", preselected)));
        Assert.True(removed.Ok, removed.Verdict.Detail);
        Assert.True(removed.Verdict.Tone == "good", removed.Verdict.Title + ": " + removed.Verdict.Detail);
        Assert.Contains(removed.Items, static item => item.Id == "comments" && item.State == ToolState.Removed);
        Assert.Contains(removed.Items, static item => item.Id == ProvenanceText.Declarations + "-kept" && item.State == ToolState.Kept);

        byte[] cleaned = session.Artifact(removed.Artifacts.Single(static artifact => artifact.Role == "primary").Index);
        using var reopened = OfficeIMO.Word.WordDocument.Load(new MemoryStream(cleaned));
        OfficeIMO.OfficeHiddenDataReport after = reopened.InspectHiddenData();
        Assert.Empty(after.GetFindings(OfficeIMO.OfficeHiddenDataKinds.Comments));
        Assert.Empty(after.GetFindings(OfficeIMO.OfficeHiddenDataKinds.DocumentProperties));
        Assert.NotEmpty(after.GetFindings(OfficeIMO.OfficeHiddenDataKinds.Provenance));
        Assert.NotEmpty(after.GetFindings(OfficeIMO.OfficeHiddenDataKinds.TrackedChanges));
    }

    [Fact]
    public void CleanBeforeSharing_PdfGoesThroughTheSameHiddenDataReport() {
        var session = new ToolSession();
        session.Stage(0, Sample("page-tools-sample.pdf"), "report.pdf");

        ToolResultDocument inspect = ShareTool.Run(session, "inspect", Options());
        Assert.True(inspect.Ok);
        ToolItem properties = Assert.Single(inspect.Items, static item => item.Id == "properties");
        Assert.True(properties.Selected);
        Assert.DoesNotContain(inspect.Items, static item => item.Group == ShareTool.AccessibilityGroup);

        ToolResultDocument removed = ShareTool.Run(session, "remove", Options(("remove", "properties")));
        Assert.True(removed.Verdict.Tone == "good", removed.Verdict.Title + ": " + removed.Verdict.Detail);
        Assert.Contains(removed.Items, static item => item.Id == "properties" && item.State == ToolState.Removed);
        Assert.StartsWith("Kept because the title", Assert.Single(removed.Items, static item => item.Id == "properties-kept").Detail, StringComparison.Ordinal);
        Assert.Equal("pdf", removed.Preview!.Kind);
        byte[] cleaned = session.Artifact(removed.Artifacts.Single(static artifact => artifact.Role == "primary").Index);
        using OfficeIMO.Pdf.PdfDocument reopened = OfficeIMO.Pdf.PdfDocument.Load(cleaned);
        // The kept title is reported by the removal, not left behind as something still to remove.
        Assert.Empty(reopened.InspectHiddenData().GetFindings(OfficeIMO.OfficeHiddenDataKinds.DocumentProperties));
    }

    [Fact]
    public void HiddenCharacters_FindsDirectionOverridesWithOffsetsAndRemovesOnlySelected() {
        var session = new ToolSession();
        string text = "Invoice‮123‬ and a‍b";
        ToolResultDocument inspect = TextTool.Run(session, "inspect", Options(("text", text)));
        Assert.True(inspect.Ok);
        Assert.Equal("warn", inspect.Verdict.Tone);
        Assert.All(inspect.Items, static item => Assert.False(item.Selected));
        ToolItem first = inspect.Items[0];
        Assert.Equal(7, first.Start);
        Assert.Equal("Can change meaning", first.Group);

        Assert.Throws<InvalidOperationException>(() => TextTool.Run(session, "remove", Options(("remove", first.Id), ("text", "Edited text"))));
        ToolResultDocument removed = TextTool.Run(session, "remove", Options(("remove", first.Id), ("text", text)));
        Assert.True(removed.Ok);
        Assert.Equal(ToolState.Removed, removed.Items[0].State);
        Assert.Equal(ToolState.Kept, removed.Items[^1].State);
        // The preview keeps the original text so markers stay aligned; the download is the cleaned copy.
        Assert.Equal(text, removed.Preview!.Text);
        string cleaned = System.Text.Encoding.UTF8.GetString(session.Artifact(removed.Artifacts.Single(static artifact => artifact.Role == "primary").Index));
        Assert.DoesNotContain('‮', cleaned);
        Assert.Contains('‍', cleaned);
    }

    [Fact]
    public void InspectPdf_ReturnsAFactSheet() {
        var session = new ToolSession();
        session.Stage(0, Sample("showcase-dashboard.pdf"), "showcase.pdf");
        ToolResultDocument result = PdfTool.Run(session, "inspect", "run", Options());
        Assert.True(result.Ok);
        Assert.Contains(result.Facts, static fact => fact.Label == "Pages");
        Assert.Contains(result.Facts, static fact => fact.Label == "Password" && fact.Value == "No");
        Assert.Contains("PDF", result.Verdict.Title, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("Critical blockers", "Critical blockers")]
    [InlineData("  Critical blockers  ", "  Critical blockers  ")]
    [InlineData("\tCritical blockers\n", "Critical blockers")]
    public void RedactFindsMatchesBeforeRemovingAnything(string findText, string executeText) {
        var session = new ToolSession();
        session.Stage(0, Sample("showcase-dashboard.pdf"), "showcase.pdf");
        ToolResultDocument found = PdfTool.Run(session, "redact", "find", Options(("text", findText)));
        Assert.True(found.Ok);
        Assert.Empty(found.Artifacts);
        Assert.NotEmpty(found.Items);
        Assert.All(found.Items, static item => Assert.NotNull(item.Page));

        ToolResultDocument none = PdfTool.Run(session, "redact", "find", Options(("text", "zzz-not-in-this-file")));
        Assert.StartsWith("No matches", none.Verdict.Title, StringComparison.Ordinal);

        Assert.Throws<InvalidOperationException>(() => PdfTool.Run(session, "redact", "run", Options(("text", "Critical blockers"), ("confirm", "true"))));
        PdfTool.Run(session, "redact", "find", Options(("text", findText)));
        Assert.Throws<InvalidOperationException>(() => PdfTool.Run(session, "redact", "run", Options(("text", "different phrase"), ("confirm", "true"))));
        session.Stage(0, Sample("showcase-dashboard.pdf"), "replacement.pdf");
        Assert.Throws<InvalidOperationException>(() => PdfTool.Run(session, "redact", "run", Options(("text", executeText), ("confirm", "true"))));
        PdfTool.Run(session, "redact", "find", Options(("text", findText)));

        ToolResultDocument applied = PdfTool.Run(session, "redact", "run", Options(("text", executeText), ("confirm", "true")));
        Assert.True(applied.Ok);
        Assert.Equal("Text removed and checked", applied.Verdict.Title);
    }

    [Fact]
    public void ClearingInputsReleasesThePreviousResultsAndReviews() {
        var session = new ToolSession();
        TextTool.Run(session, "inspect", Options(("text", "a\u202Eb")));
        Assert.NotNull(session.LastReview);
        Assert.NotEmpty(session.Artifact(0));
        session.ClearInputs();
        Assert.Empty(session.Inputs);
        Assert.Null(session.LastReview);
        Assert.Null(session.LastConversion);
        Assert.Throws<ArgumentOutOfRangeException>(() => session.Artifact(0));
    }

    [Fact]
    public void ProbeReportsPagesAndProtection() {
        var session = new ToolSession();
        session.Stage(0, Sample("showcase-dashboard.pdf"), "showcase.pdf");
        PdfProbeDocument probe = PdfTool.Probe(session, 0);
        Assert.True(probe.Ok);
        Assert.True(probe.PageCount > 0);
        Assert.False(probe.NeedsPassword);
    }

    [Fact]
    public void PageThumbnailsRenderFromStagedInput() {
        var session = new ToolSession();
        session.Stage(0, Sample("showcase-dashboard.pdf"), "showcase.pdf");
        var image = session.Preview("input", 0).Render(1, 220);
        Assert.True(image.Succeeded);
        Assert.NotNull(image.Bytes);
        Assert.True(image.Bytes!.Length > 0);
    }

    [Fact]
    public void ResultDocumentsSerializeWithoutNullNoise() {
        string json = JsonSerializer.Serialize(
            new ToolResultDocument(true, new ToolVerdict("good", "Done", "Detail"), [], [new ToolItem("a", "Title", "Detail", ToolState.Info)], [], null, 5),
            EngineJsonContext.Default.ToolResultDocument);
        Assert.Contains("\"verdict\":{\"tone\":\"good\"", json, StringComparison.Ordinal);
        Assert.DoesNotContain("\"page\":null", json, StringComparison.Ordinal);
        Assert.DoesNotContain("\"preview\"", json, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("RightToLeftOverride", "Right to left override")]
    [InlineData("PDFVersion", "PDF version")]
    public void IdentifiersBecomeReadableWords(string identifier, string expected) =>
        Assert.Equal(expected, ToolFormat.Words(identifier));

    [Fact]
    public void PageListsReadNaturally() {
        Assert.Equal("page 3", ToolFormat.Pages([3]));
        Assert.Equal("pages 2 and 5", ToolFormat.Pages([5, 2, 5]));
        Assert.Equal("pages 1, 2 and 3", ToolFormat.Pages([3, 1, 2]));
    }

    [Theory]
    [InlineData("1e2")]
    [InlineData("1.5")]
    [InlineData("")]
    public void ExplicitMalformedNumericOptionsNeverSilentlyUseDefaults(string value) {
        Assert.Throws<ArgumentException>(() => Options(("perFile", value)).Number("perFile", 1));
        Assert.Equal(1, Options().Number("perFile", 1));
        Assert.Equal(100, Options(("perFile", "100")).Number("perFile", 1));
    }
}
