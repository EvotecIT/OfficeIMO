using System.IO.Compression;
using System.Text.Json;
using OfficeIMO.Email;
using OfficeIMO.Excel;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.Project;
using OfficeIMO.Tool.Agent;
using OfficeIMO.Visio;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tool.Tests;

// The CLI resolves these routes from the shared catalog; each family proves a real artifact through `officeimo convert`.
public sealed class HostConversionRouteTests {
    private const string Marker = "Host route marker";

    [Theory]
    [InlineData("mpp8", ProjectFileFormat.Mpp8)]
    [InlineData("mpp9", ProjectFileFormat.Mpp9)]
    [InlineData("mpp12", ProjectFileFormat.Mpp12)]
    [InlineData("mpp14", ProjectFileFormat.Mpp14)]
    public async Task ProjectGenerationIsHonoredByCliAndAgent(string generation, ProjectFileFormat expected) {
        string directory = CreateDirectory();
        try {
            string source = Path.Combine(directory, "source.xml");
            string cli = Path.Combine(directory, "cli.mpp");
            string agent = Path.Combine(directory, "agent.mpp");
            using var plan = ProjectDocument.Create();
            plan.Calendar = plan.Calendars.AddStandardWorkingWeek();
            plan.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
            var task = plan.Tasks.Add(Marker);
            task.Duration = ProjectDuration.WorkingDays(2);
            plan.Recalculate(new ProjectScheduleOptions { CalculateAssignments = true });
            // Keep the schedule within the intersection of the four writer profiles.
            task.TotalSlackMinutes = null;
            plan.Settings.ExternallyEdited = null;
            plan.Save(source);
            await ConvertAsync(source, cli, "--project-format", generation);
            var service = new OfficeImoAgentService();
            var result = await service.ConvertAsync(source, agent, "mpp", projectFormat: generation);
            Assert.True(result.Workflow?.Succeeded, result.Workflow?.Summary);
            // The result keeps its published findings, with the stage in its own field.
            JsonElement finding = AgentJson.SerializeToElement(result).GetProperty("workflow").GetProperty("diagnostics")[0];
            Assert.Equal("convert", finding.GetProperty("stage").GetString());
            Assert.False(finding.GetProperty("details").TryGetProperty("stage", out _));
            Assert.Contains(finding.GetProperty("severity").GetString(), Enum.GetNames<OfficeDiagnosticSeverity>());
            foreach (string output in new[] { cli, agent }) {
                using var restored = ProjectDocument.Load(output);
                Assert.Equal(expected, restored.Inspect().DefaultSaveFormat);
                var actual = restored.Tasks.GetByUid(task.Uid);
                Assert.Equal((Marker, task.Start, task.Finish), (actual.Name, actual.Start, actual.Finish));
            }
            byte[] original = File.ReadAllBytes(agent);
            await Assert.ThrowsAsync<AgentUsageException>(() => service.ConvertAsync(source, agent, "mpp", overwrite: true, projectFormat: "9"));
            plan.Settings.ExternallyEdited = true;
            plan.Save(source);
            int refused = await OfficeImoToolApp.RunAsync(["convert", source, agent, "--force", "--project-format", generation, "--require-no-loss"],
                Stream.Null, Stream.Null, TextWriter.Null);
            Assert.NotEqual((int)OfficeImoToolExitCode.Success, refused);
            Assert.Equal(original, File.ReadAllBytes(agent));
            var accepted = await service.ConvertAsync(source, agent, "mpp", overwrite: true, projectFormat: generation);
            Assert.True(accepted.Workflow?.Succeeded, accepted.Workflow?.Summary);
            Assert.Contains(accepted.Workflow!.Diagnostics, finding => finding.LossKind != OfficeConversionLossKind.None);
        } finally { Directory.Delete(directory, true); }
    }

    [Fact]
    public async Task ProjectRoutesShareNativeCreationInspectionExportAndStoredScheduleReports() {
        string directory = CreateDirectory();
        try {
            string source = Path.Combine(directory, "source.xml");
            string native = Path.Combine(directory, "plan.mpp");
            string xml = Path.Combine(directory, "export.xml");
            string report = Path.Combine(directory, "report.xlsx");
            using var plan = ProjectDocument.Create();
            plan.Calendar = plan.Calendars.AddStandardWorkingWeek();
            plan.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
            var task = plan.Tasks.Add(Marker);
            task.Duration = ProjectDuration.WorkingDays(2);
            var resource = plan.Resources.AddWork("Reviewer");
            plan.Assignments.Add(task, resource, ProjectUnits.Percent(100));
            plan.Recalculate(new ProjectScheduleOptions { CalculateAssignments = true });
            plan.Save(source);
            await ConvertAsync(source, native);
            var service = new OfficeImoAgentService();
            var inspection = await service.InspectAsync(native);
            Assert.Equal("Project", inspection.Kind);
            Assert.Contains(inspection.Metadata, m => m.Name == "Format" && m.Value == "Mpp14");
            Assert.Contains(inspection.Metadata, m => m.Name == "EditProfile" && m.Value == "PreserveSource");
            var notices = await ConvertAsync(native, xml);
            Assert.Contains("PROJECT_NATIVE_PRESENTATION_LOSS", notices, StringComparison.Ordinal);
            using var restored = ProjectDocument.Load(xml);
            Assert.Equal(Marker, restored.Tasks.GetByUid(task.Uid).Name);
            AgentConvertResult result = await service.ConvertAsync(native, report, "xlsx");
            Assert.True(result.Workflow?.Succeeded, result.Workflow?.Summary);
            using var workbook = ExcelDocument.Load(report);
            Assert.Contains(workbook.Sheets, s => s.Name == "Transfer notes");
            string pdf = Path.ChangeExtension(report, ".pdf");
            string html = Path.ChangeExtension(report, ".html");
            string word = Path.ChangeExtension(report, ".docx");
            string slides = Path.ChangeExtension(report, ".pptx");
            var warning = await ConvertAsync(native, pdf);
            Assert.Contains("PROJECT_STORED_REPORT", warning);
            AssertPdfText(pdf, Marker);
            await ConvertAsync(native, html);
            Assert.Contains(Marker, File.ReadAllText(html));
            Assert.Contains("<svg", File.ReadAllText(html));
            foreach (var target in new[] { word, slides }) {
                var exported = await service.ConvertAsync(native, target, Path.GetExtension(target).Substring(1));
                Assert.True(exported.Workflow?.Succeeded, exported.Workflow?.Summary);
            }
            using var document = WordDocument.Load(word);
            Assert.Contains(document.Tables.SelectMany(t => t.Rows).SelectMany(r => r.Cells).SelectMany(c => c.Paragraphs),
                paragraph => paragraph.Text.Contains(Marker));
            using var deck = PowerPointDocument.Load(slides);
            Assert.Contains(deck.Slides, slide => slide.Shapes.Any(shape => shape is PowerPointTable));
        } finally { Directory.Delete(directory, true); }
    }

    [Theory]
    [InlineData(".docx", ".odt")]
    [InlineData(".xlsx", ".ods")]
    [InlineData(".pptx", ".odp")]
    public async Task OpenDocumentRoutesConvertToPdfAndBackToOffice(string office, string openDocument) {
        string directory = CreateDirectory();
        try {
            string source = Path.Combine(directory, "source" + office);
            string odf = Path.Combine(directory, "source" + openDocument);
            string pdf = Path.Combine(directory, "source.pdf");
            string back = Path.Combine(directory, "back" + office);
            string markdown = Path.Combine(directory, "back.md");
            CreateOffice(source);

            await ConvertAsync(source, odf);
            await ConvertAsync(odf, pdf);
            await ConvertAsync(odf, back);
            await ConvertAsync(back, markdown);

            AssertPdfText(pdf, Marker);
            Assert.Contains(Marker, await File.ReadAllTextAsync(markdown), StringComparison.Ordinal);
        } finally { Directory.Delete(directory, true); }
    }

    [Theory]
    [InlineData(".md", "# Host route marker\n\nMarkdown body.")]
    [InlineData(".html", "<html><body><h1>Host route marker</h1><p>HTML body.</p></body></html>")]
    [InlineData(".rtf", @"{\rtf1\ansi Host route marker\par RTF body.\par}")]
    public async Task MarkupRoutesWriteEditableWordDocuments(string extension, string content) {
        string directory = CreateDirectory();
        try {
            string source = Path.Combine(directory, "source" + extension);
            string docx = Path.Combine(directory, "result.docx");
            await File.WriteAllTextAsync(source, content);

            await ConvertAsync(source, docx);

            using WordDocument document = WordDocument.Load(docx);
            Assert.Contains(document.Paragraphs, paragraph => paragraph.Text.Contains(Marker, StringComparison.Ordinal));
        } finally { Directory.Delete(directory, true); }
    }

    [Fact]
    public async Task EmailRouteRendersTheStyledMessageAndTextOnlyKeepsTheReaderProjection() {
        string directory = CreateDirectory();
        try {
            string source = Path.Combine(directory, "message.eml");
            string styled = Path.Combine(directory, "styled.pdf");
            string archival = Path.Combine(directory, "archival.pdf");
            await File.WriteAllTextAsync(source,
                "From: sender@example.test\r\nTo: recipient@example.test\r\nSubject: Host route marker\r\n" +
                "MIME-Version: 1.0\r\nContent-Type: multipart/mixed; boundary=\"part\"\r\n\r\n" +
                "--part\r\nContent-Type: text/plain; charset=utf-8\r\n\r\nMessage body.\r\n" +
                "--part\r\nContent-Type: text/plain; name=\"notes.txt\"\r\nContent-Disposition: attachment; filename=\"notes.txt\"\r\n\r\n" +
                "attached\r\n--part--\r\n");

            await ConvertAsync(source, styled);
            await ConvertAsync(source, archival, "--text-only");

            string rendered = AssertPdfText(styled, Marker);
            Assert.Contains("Attachments (1)", rendered, StringComparison.Ordinal);
            Assert.Contains("notes.txt", rendered, StringComparison.Ordinal);
            Assert.DoesNotContain("Attachments (1)", AssertPdfText(archival, "Message body."), StringComparison.Ordinal);
        } finally { Directory.Delete(directory, true); }
    }

    [Theory]
    [InlineData("message.msg", EmailFileFormat.OutlookMsg, "message.eml", EmailFileFormat.Eml)]
    [InlineData("winmail.dat", EmailFileFormat.Tnef, "message.msg", EmailFileFormat.OutlookMsg)]
    public async Task EmailArtifactRouteWritesTheRequestedFormatWithBodyAndAttachment(
        string inputName, EmailFileFormat sourceFormat, string outputName, EmailFileFormat targetFormat) {
        string directory = CreateDirectory();
        try {
            string source = Path.Combine(directory, inputName);
            string output = Path.Combine(directory, outputName);
            var message = EmailDocument.Create().Format(sourceFormat).Subject(Marker);
            message.Body.Text = "Message body.";
            message.AddRecipient(new EmailRecipient(EmailRecipientKind.Bcc, new EmailAddress("copy@example.test")));
            byte[] attachment = [1, 2, 3];
            message.AddAttachment(new EmailAttachment { FileName = "notes.bin", Content = attachment });
            message.AddHeader("DKIM-Signature", "v=1; a=rsa-sha256; d=example.test; s=a; h=from; bh=AAAA; b=BBBB");
            message.AddMapiProperty(new MapiProperty(0x1090, MapiPropertyType.Integer32, 1)); // A completed follow-up has no place in EML.
            File.WriteAllBytes(source, message.ToBytes(new EmailSaveOptions { Format = sourceFormat }));

            string diagnostics = await ConvertAsync(source, output);

            EmailDocument converted = EmailDocument.Load(output);
            Assert.Equal(targetFormat, converted.Format);
            Assert.Equal(Marker, converted.Subject);
            Assert.Equal("Message body.", converted.Body.Text?.TrimEnd('\r', '\n'));
            Assert.Equal("copy@example.test", Assert.Single(converted.Recipients,
                recipient => recipient.Kind == EmailRecipientKind.Bcc).Address.Address);
            EmailAttachment outputAttachment = Assert.Single(converted.Attachments);
            Assert.Equal("notes.bin", outputAttachment.FileName);
            Assert.Equal(attachment, outputAttachment.Content);
            if (sourceFormat == EmailFileFormat.OutlookMsg) {
                Assert.Contains("Warning " + EmailDiagnosticCodes.SourceMetadataNotRepresentedInEml,
                    diagnostics, StringComparison.Ordinal);
                Assert.Contains("Warning EMAIL_TRANSPORT_SIGNATURE_INVALIDATED", diagnostics, StringComparison.Ordinal);
                Assert.DoesNotContain(converted.Headers, header => header.Name == "DKIM-Signature");
                byte[] originalOutput = File.ReadAllBytes(output);
                using var error = new StringWriter();
                int exit = await OfficeImoToolApp.RunAsync(
                    ["convert", source, output, "--require-no-loss", "--force"], Stream.Null, Stream.Null, error);
                Assert.Equal((int)OfficeImoToolExitCode.OperationFailed, exit);
                Assert.Contains("Error " + EmailDiagnosticCodes.SourceMetadataNotRepresentedInEml,
                    error.ToString(), StringComparison.Ordinal);
                Assert.Contains("Error EMAIL_TRANSPORT_SIGNATURE_INVALIDATED", error.ToString(), StringComparison.Ordinal);
                Assert.Equal(originalOutput, File.ReadAllBytes(output));
            }
        } finally { Directory.Delete(directory, true); }
    }

    [Fact]
    public async Task EmailArtifactRouteBlocksAnOutlookNoteThatHasNoEmlRepresentation() {
        string directory = CreateDirectory();
        try {
            string source = Path.Combine(directory, "note.msg");
            string output = Path.Combine(directory, "note.eml");
            var note = EmailDocument.Create()
                .Format(EmailFileFormat.OutlookMsg)
                .OutlookItemKind(OutlookItemKind.Note)
                .Subject(Marker)
                .Note(new OutlookNote());
            note.Body.Text = "A sticky note.";
            File.WriteAllBytes(source, note.ToBytes(new EmailSaveOptions { Format = EmailFileFormat.OutlookMsg }));
            using var error = new StringWriter();

            int exit = await OfficeImoToolApp.RunAsync(["convert", source, output], Stream.Null, Stream.Null, error);

            Assert.Equal((int)OfficeImoToolExitCode.OperationFailed, exit);
            Assert.Contains("EMAIL_OUTLOOK_ITEM_EML_REPRESENTATION_MISSING", error.ToString(), StringComparison.Ordinal);
            Assert.False(File.Exists(output));
        } finally { Directory.Delete(directory, true); }
    }

    [Fact]
    public async Task EmailArtifactRouteRejectsUnexpectedSourceFormatBeforePublication() {
        string directory = CreateDirectory();
        try {
            string source = Path.Combine(directory, "message.msg");
            string output = Path.Combine(directory, "message.eml");
            File.WriteAllText(source, "Subject: Message\r\n\r\nActually EML.\r\n");
            using var error = new StringWriter();

            int exit = await OfficeImoToolApp.RunAsync(["convert", source, output], Stream.Null, Stream.Null, error);

            Assert.Equal((int)OfficeImoToolExitCode.UnsupportedInput, exit);
            Assert.Contains(OfficeDiagnosticCodes.ConversionInputUnsupported, error.ToString(), StringComparison.Ordinal);
            Assert.False(File.Exists(output));
        } finally { Directory.Delete(directory, true); }
    }

    [Fact]
    public async Task EmailArtifactRouteBlocksLossAndPreservesTheExistingDestination() {
        string directory = CreateDirectory();
        try {
            string source = Path.Combine(directory, "winmail.dat");
            string output = Path.Combine(directory, "message.msg");
            var message = EmailDocument.Create().Format(EmailFileFormat.Tnef).Subject(Marker);
            message.Body.Text = "Message body.";
            message.AddTnefAttribute(new TnefAttribute(TnefAttributeLevel.Message, 0x0006F001, [7, 8]));
            File.WriteAllBytes(source, message.ToBytes(new EmailSaveOptions { Format = EmailFileFormat.Tnef }));
            byte[] existingDestination = [1, 2, 3];
            File.WriteAllBytes(output, existingDestination);
            using var error = new StringWriter();

            int exit = await OfficeImoToolApp.RunAsync(["convert", source, output, "--force"], Stream.Null, Stream.Null, error);

            Assert.Equal((int)OfficeImoToolExitCode.OperationFailed, exit);
            Assert.Contains("EMAIL_TNEF_ATTRIBUTES_NOT_REPRESENTED_IN_MSG", error.ToString(), StringComparison.Ordinal);
            Assert.Equal(existingDestination, File.ReadAllBytes(output));
        } finally { Directory.Delete(directory, true); }
    }

    [Theory]
    [InlineData(0x00038005u, "attDateSent", false)]
    [InlineData(0x00038006u, "attDateRecd", true)]
    public async Task EmailArtifactRouteRejectsAnUndecodableTnefDate(
        uint tag, string attributeName, bool incomplete) {
        string directory = CreateDirectory();
        try {
            string source = Path.Combine(directory, "winmail.dat");
            string output = Path.Combine(directory, "message.msg");
            var message = EmailDocument.Create().Format(EmailFileFormat.Tnef).Subject(Marker);
            File.WriteAllBytes(source, message.ToBytes(new EmailSaveOptions { Format = EmailFileFormat.Tnef }));
            // Write a complete attribute envelope carrying February 31 or an incomplete date record.
            byte[] date = [0xEA, 0x07, 2, 0, (byte)(incomplete ? 28 : 31), 0, 12, 0, 0, 0, 0, 0, 1, 0];
            byte[] payload = incomplete ? date[..12] : date;
            using (var wire = new BinaryWriter(File.Open(source, FileMode.Append))) {
                wire.Write((byte)TnefAttributeLevel.Message);
                wire.Write(tag);
                wire.Write(payload.Length);
                wire.Write(payload);
                wire.Write((ushort)payload.Sum(value => (int)value));
            }
            byte[] existingDestination = [1, 2, 3];
            File.WriteAllBytes(output, existingDestination);
            using var error = new StringWriter();

            int exit = await OfficeImoToolApp.RunAsync(["convert", source, output, "--force"], Stream.Null, Stream.Null, error);

            Assert.Equal((int)OfficeImoToolExitCode.OperationFailed, exit);
            Assert.Contains($"EMAIL_TNEF_DATE_INVALID [OfficeIMO.Email] [tnef/{attributeName}]",
                error.ToString(), StringComparison.Ordinal);
            Assert.Equal(existingDestination, File.ReadAllBytes(output));
        } finally { Directory.Delete(directory, true); }
    }

    [Fact]
    public async Task EmailArtifactRouteReopensTheMcpWorkflowOutputBeforePublishing() {
        string directory = CreateDirectory();
        try {
            string source = Path.Combine(directory, "winmail.dat");
            string output = Path.Combine(directory, "message.msg");
            var message = EmailDocument.Create().Format(EmailFileFormat.Tnef).Subject(Marker);
            message.Body.Text = "Message body.";
            File.WriteAllBytes(source, message.ToBytes(new EmailSaveOptions { Format = EmailFileFormat.Tnef }));
            var service = new OfficeImoAgentService();

            AgentConvertResult result = await service.ConvertAsync(source, output, "msg");

            Assert.True(result.Workflow?.Succeeded, result.Workflow?.Summary);
            Assert.Contains(result.Workflow!.Diagnostics,
                diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ConversionOutputReopened);
            Assert.Equal(64, result.Sha256.Length);
            Assert.Equal(Marker, EmailDocument.Load(output).Subject);
        } finally { Directory.Delete(directory, true); }
    }

    [Fact]
    public async Task EpubRouteWritesChaptersInSpineOrder() {
        string directory = CreateDirectory();
        try {
            string source = Path.Combine(directory, "book.epub");
            string pdf = Path.Combine(directory, "book.pdf");
            CreateEpub(source);

            await ConvertAsync(source, pdf);

            string text = AssertPdfText(pdf, "First chapter");
            Assert.True(text.IndexOf("First chapter", StringComparison.Ordinal) < text.IndexOf("Second chapter", StringComparison.Ordinal));
        } finally { Directory.Delete(directory, true); }
    }

    [Fact]
    public async Task VisioRouteWritesTheDiagramPdf() {
        string directory = CreateDirectory();
        try {
            string source = Path.Combine(directory, "diagram.vsdx");
            string pdf = Path.Combine(directory, "diagram.pdf");
            VisioDocument diagram = VisioDocument.Create();
            VisioPage page = diagram.AddPage("Topology", OfficeLength.Inches(8), OfficeLength.Inches(5));
            page.AddRectangle(OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(2), OfficeLength.Inches(1), Marker, "gateway");
            await File.WriteAllBytesAsync(source, diagram.ToBytes());

            await ConvertAsync(source, pdf);

            AssertPdfText(pdf, Marker);
        } finally { Directory.Delete(directory, true); }
    }

    [Fact]
    public async Task DataRoutesWriteConvertedDataWithTheSelectedRowsAndColumns() {
        string directory = CreateDirectory();
        try {
            string yaml = Path.Combine(directory, "response.yaml");
            string json = Path.Combine(directory, "response.json");
            string csv = Path.Combine(directory, "rows.csv");
            await File.WriteAllTextAsync(yaml, "data:\n  items:\n    - id: 1\n      name: first\n    - id: 2\n      name: second\n");

            await ConvertAsync(yaml, json);
            await ConvertAsync(json, csv, "--select", "data.items", "--columns", "name,id");

            using (System.Text.Json.JsonDocument data = System.Text.Json.JsonDocument.Parse(await File.ReadAllTextAsync(json)))
                Assert.Equal(2, data.RootElement.GetProperty("data").GetProperty("items")[1].GetProperty("id").GetInt32());
            Assert.Equal(["name,id", "first,1", "second,2"], (await File.ReadAllTextAsync(csv)).Split("\r\n", StringSplitOptions.RemoveEmptyEntries));
        } finally { Directory.Delete(directory, true); }
    }

    [Fact]
    public async Task DataRoutesReportLossAndRequireNoLossRefusesToPublish() {
        string directory = CreateDirectory();
        try {
            string source = Path.Combine(directory, "settings.json");
            string target = Path.Combine(directory, "settings.toml");
            await File.WriteAllTextAsync(source, "{\"name\":\"a\",\"note\":null}");
            await using var output = new MemoryStream();
            using var error = new StringWriter();

            int exit = await OfficeImoToolApp.RunAsync(["convert", source, target, "--require-no-loss"], Stream.Null, output, error);

            Assert.Equal((int)OfficeImoToolExitCode.OperationFailed, exit);
            Assert.Contains("null-dropped", error.ToString(), StringComparison.Ordinal);
            Assert.False(File.Exists(target));
        } finally { Directory.Delete(directory, true); }
    }

    [Theory]
    [InlineData("--sheet", "Missing", "Sheet 'Missing' was not found. The workbook has: Data, Summary.")]
    [InlineData("--range", "ZZ", "Range 'ZZ' is not an A1 range")]
    public async Task WorkbookDataRoutesRejectASheetOrRangeTheWorkbookCannotSupply(string option, string value, string expected) {
        string directory = CreateDirectory();
        try {
            string source = Path.Combine(directory, "book.xlsx");
            string target = Path.Combine(directory, "rows.json");
            using (ExcelDocument workbook = ExcelDocument.Create(source)) {
                workbook.AddSheet("Data").Cell(1, 1).Value("name");
                workbook.AddSheet("Summary").Cell(1, 1).Value("total");
                workbook.Save();
            }
            await using var output = new MemoryStream();
            using var error = new StringWriter();

            int exit = await OfficeImoToolApp.RunAsync(["convert", source, target, option, value], Stream.Null, output, error);

            Assert.Equal((int)OfficeImoToolExitCode.Usage, exit);
            Assert.Contains(expected, error.ToString(), StringComparison.Ordinal);
            Assert.DoesNotContain("Exception", error.ToString(), StringComparison.Ordinal);
            Assert.Empty(output.ToArray());
            Assert.False(File.Exists(target));
        } finally { Directory.Delete(directory, true); }
    }

    [Theory]
    [InlineData("source.docx", "result.ods", null)]
    [InlineData("notes.txt", "notes.docx", null)]
    [InlineData("source.docx", "result.pdf", "--text-only")]
    public async Task ConvertRejectsPairsWithoutOneExecutableRoute(string input, string destination, string? option) {
        await using var output = new MemoryStream();
        using var error = new StringWriter();
        string[] args = option is null ? ["convert", input, destination] : ["convert", input, destination, option];

        int exit = await OfficeImoToolApp.RunAsync(args, Stream.Null, output, error);

        Assert.Equal((int)OfficeImoToolExitCode.Usage, exit);
        Assert.Empty(output.ToArray());
    }

    [Fact]
    public async Task McpConvertRunsCatalogRoutesWithinTheAllowedRoots() {
        string directory = CreateDirectory();
        try {
            string source = Path.Combine(directory, "source.docx");
            string destination = Path.Combine(directory, "result.odt");
            CreateOffice(source);
            var service = new OfficeImoAgentService();

            AgentConvertResult result = await service.ConvertAsync(source, destination, "odt");

            Assert.True(result.Workflow?.Succeeded, result.Workflow?.Summary);
            Assert.Equal("odt", result.Format);
            Assert.Equal(64, result.Sha256.Length);
            Assert.True(File.Exists(destination));
            AgentUsageException rejected = await Assert.ThrowsAsync<AgentUsageException>(
                () => service.ConvertAsync(source, Path.Combine(directory, "result.ods"), "ods"));
            Assert.Contains("No conversion route", rejected.Message, StringComparison.Ordinal);
        } finally { Directory.Delete(directory, true); }
    }

    [Fact]
    public async Task DelimitedRoutesConvertToAWorkbookAndBack() {
        string directory = CreateDirectory();
        try {
            string csv = Path.Combine(directory, "source.csv"), tsv = Path.Combine(directory, "source.tsv");
            string fromCsv = Path.Combine(directory, "from-csv.xlsx"), fromTsv = Path.Combine(directory, "from-tsv.xlsx");
            string back = Path.Combine(directory, "back.csv");
            await File.WriteAllTextAsync(csv, "Name,Qty\nAlpha,1\nBeta,2\n");
            await File.WriteAllTextAsync(tsv, "Name\tQty\nAlpha\t1\nBeta\t2\n");

            await ConvertAsync(csv, fromCsv);
            await ConvertAsync(tsv, fromTsv);
            await ConvertAsync(fromCsv, back);

            using (ExcelWorkbookDataReader rows = ExcelDocument.OpenReader(fromTsv, new ExcelReaderOptions())) {
                Assert.Equal("Qty", rows.GetName(1));
                Assert.True(rows.Read() && rows.Read());
                Assert.Equal("Beta", rows.GetValue(0)?.ToString());
            }
            Assert.Equal(["Name,Qty", "Alpha,1", "Beta,2"], (await File.ReadAllLinesAsync(back)).Where(line => line.Length > 0));
        } finally { Directory.Delete(directory, true); }
    }

    private static async Task<string> ConvertAsync(string input, string output, params string[] options) {
        await using var standardOutput = new MemoryStream();
        using var error = new StringWriter();
        int exit = await OfficeImoToolApp.RunAsync(["convert", input, output, .. options], Stream.Null, standardOutput, error);
        Assert.True(exit == (int)OfficeImoToolExitCode.Success, error.ToString());
        return error.ToString();
    }

    private static string AssertPdfText(string path, string expected) {
        using PdfDocument document = PdfDocument.Load(path);
        // Layout may wrap a short label, so compare whitespace-normalized text.
        string text = string.Join(" ", document.ExtractText().Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries));
        Assert.Contains(expected, text, StringComparison.Ordinal);
        return text;
    }

    private static void CreateOffice(string path) {
        switch (Path.GetExtension(path)) {
            case ".docx":
                using (WordDocument document = WordDocument.Create(path)) {
                    document.AddParagraph(Marker);
                    document.Save();
                }
                break;
            case ".xlsx":
                using (ExcelDocument workbook = ExcelDocument.Create(path)) {
                    workbook.AddSheet("Summary").Cell(1, 1).Value(Marker);
                    workbook.Save();
                }
                break;
            case ".pptx":
                using (PowerPointDocument presentation = PowerPointDocument.Create(path)) {
                    presentation.AddSlide().AddTextBox(Marker);
                    presentation.Save();
                }
                break;
            default:
                throw new ArgumentOutOfRangeException(nameof(path));
        }
    }

    private static void CreateEpub(string path) {
        using ZipArchive archive = ZipFile.Open(path, ZipArchiveMode.Create);
        Write(archive, "mimetype", "application/epub+zip", CompressionLevel.NoCompression);
        Write(archive, "META-INF/container.xml",
            "<container version=\"1.0\" xmlns=\"urn:oasis:names:tc:opendocument:xmlns:container\"><rootfiles>" +
            "<rootfile full-path=\"OEBPS/content.opf\" media-type=\"application/oebps-package+xml\"/></rootfiles></container>");
        Write(archive, "OEBPS/content.opf",
            "<package version=\"3.0\" xmlns=\"http://www.idpf.org/2007/opf\"><metadata xmlns:dc=\"http://purl.org/dc/elements/1.1/\"><dc:title>Host book</dc:title></metadata><manifest>" +
            "<item id=\"one\" href=\"one.xhtml\" media-type=\"application/xhtml+xml\"/><item id=\"two\" href=\"two.xhtml\" media-type=\"application/xhtml+xml\"/>" +
            "</manifest><spine><itemref idref=\"one\"/><itemref idref=\"two\"/></spine></package>");
        Write(archive, "OEBPS/one.xhtml", "<html xmlns=\"http://www.w3.org/1999/xhtml\"><body><h1>First chapter</h1></body></html>");
        Write(archive, "OEBPS/two.xhtml", "<html xmlns=\"http://www.w3.org/1999/xhtml\"><body><h1>Second chapter</h1></body></html>");
    }

    private static void Write(ZipArchive archive, string name, string content, CompressionLevel level = CompressionLevel.Optimal) {
        using var writer = new StreamWriter(archive.CreateEntry(name, level).Open(), new UTF8Encoding(false));
        writer.Write(content);
    }

    private static string CreateDirectory() =>
        Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "OfficeIMO.Tool.Tests", Guid.NewGuid().ToString("N"))).FullName;
}
