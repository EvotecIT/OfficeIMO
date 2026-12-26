using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using ModelContextProtocol.Client;
using ModelContextProtocol.Protocol;
using OfficeIMO.Pdf;
using OfficeIMO.Security;
using OfficeIMO.Tool.Agent;
using OfficeIMO.Tool.Commands.Pdf;
using Xunit;

namespace OfficeIMO.Tool.Tests;

public sealed class PdfEditCommandTests : IDisposable {
    private readonly string _root = Directory.CreateTempSubdirectory("officeimo-pdf-edit-").FullName;
    private readonly List<string> _variables = [];

    public void Dispose() {
        foreach (string name in _variables) Environment.SetEnvironmentVariable(name, null);
        Directory.Delete(_root, recursive: true);
    }

    [Fact]
    public async Task PageNumbersAreWrittenOnTheChosenPagesOnly() {
        string source = Source(3), output = Path("numbered.pdf");
        await Succeeds("page-numbers", source, "--output", output, "--text", "- {n}/{total} -", "--start", "5", "--pages", "all,!1", "--position", "top-right");

        PdfReadPage[] pages = Pages(output);
        Assert.Equal("Page 1", pages[0].ExtractText().Trim());
        Assert.Contains("- 6/7 -", pages[1].ExtractText());
        Assert.Contains("- 7/7 -", pages[2].ExtractText());
    }

    [Theory]
    [InlineData("page-numbers")]
    [InlineData("watermark")]
    public async Task WordsThatCannotFitAreRefusedWithTheReason(string command) {
        string words = new string('W', 150) + (command == "watermark" ? string.Empty : " {n}"), output = Path("refused.pdf");
        var result = await Run(command, Source(1), "--output", output, "--text", words);

        Assert.NotEqual(0, result.Exit);
        Assert.Contains("too long", result.Error);
        Assert.False(File.Exists(output));
    }

    [Fact]
    public async Task APageLimitIsRefusedWhereItWouldNotApply() {
        string output = Path("limited.pdf");
        var result = await Run("page-numbers", Source(2), "--output", output, "--max-pages", "1");

        Assert.Equal((int)OfficeImoToolExitCode.Usage, result.Exit);
        Assert.False(File.Exists(output));
    }

    [Fact]
    public async Task AWatermarkIsWrittenAcrossTheChosenPages() {
        string source = Source(2), output = Path("marked.pdf");
        await Succeeds("watermark", source, "--output", output, "--text", "DRAFT", "--direction", "level", "--color", "red", "--pages", "last");

        PdfReadPage[] pages = Pages(output);
        Assert.DoesNotContain("DRAFT", pages[0].ExtractText());
        Assert.Contains("DRAFT", pages[1].ExtractText());
    }

    [Fact]
    public async Task CropMarginsNarrowTheChosenPages() {
        string source = Source(2), output = Path("cropped.pdf");
        await Succeeds("crop", source, "--output", output, "--margin", "10", "--margin-left", "20", "--pages", "1");

        PdfDocumentInfo before = PdfDocument.Load(source).Inspect(), after = PdfDocument.Load(output).Inspect();
        Assert.Equal(before.Pages[0].Width - 30, after.Pages[0].Width, 2);
        Assert.Equal(before.Pages[0].Height - 20, after.Pages[0].Height, 2);
        Assert.Equal(before.Pages[1].Width, after.Pages[1].Width, 2);
    }

    [Fact]
    public async Task ProtectionReadsBothPasswordsFromVariablesAndKeepsTheRestrictions() {
        string source = Source(1), output = Path("protected.pdf");
        string open = Variable("reader-secret"), permissions = Variable("owner-secret");
        var result = await Succeeds("protect", source, "--output", output, "--open-password-env", open,
            "--permissions-password-env", permissions, "--deny", "printing,copying");

        Assert.DoesNotContain("-secret", result.Output + result.Error);
        Assert.ThrowsAny<Exception>(() => PdfDocument.Load(output).Inspect());
        PdfDocumentSecurityInfo security = PdfDocument.Load(output, new PdfLoadOptions { Password = "reader-secret" }).InspectForViewing().Security;
        var allowed = security.AllowedStandardPermissions!.Value;
        Assert.True(allowed.HasFlag(PdfStandardPermissions.ModifyContents));
        Assert.False(allowed.HasFlag(PdfStandardPermissions.Print));
        Assert.False(allowed.HasFlag(PdfStandardPermissions.CopyContents));
        // Screen readers keep reading a PDF that denies copying.
        Assert.True(allowed.HasFlag(PdfStandardPermissions.Accessibility));

        // A restriction that everybody who opens the PDF could lift isn't one.
        var unguarded = await Run("protect", source, "--output", Path("unguarded.pdf"), "--open-password-env", open, "--deny", "printing");
        Assert.Equal((int)OfficeImoToolExitCode.Usage, unguarded.Exit);
    }

    [Fact]
    public async Task RefusalsNameTheRealProblem() {
        string source = Source(1), damaged = Path("damaged.pdf"), locked = Path("locked.pdf"), open = Variable("reader-secret");
        // The named destination points at a page that does not exist, which repair can find but not mend.
        string[] objects = [
            "<< /Type /Catalog /Pages 2 0 R /Names << /Dests << /Names [(lost) [9 0 R /Fit]] >> >> >>",
            "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] >>"
        ];
        string text = "%PDF-1.7\n", table = "xref\n0 4\n0000000000 65535 f \n";
        for (int i = 0; i < objects.Length; i++) {
            table += $"{text.Length:D10} 00000 n \n";
            text += $"{i + 1} 0 obj\n{objects[i]}\nendobj\n";
        }
        File.WriteAllText(damaged, $"{text}{table}trailer\n<< /Size 4 /Root 1 0 R >>\nstartxref\n{text.Length}\n%%EOF\n", System.Text.Encoding.Latin1);
        await Succeeds("protect", source, "--output", locked, "--open-password-env", open);

        var repair = await Run("repair", damaged, "--output", Path("repaired.pdf"));
        var protect = await Run("protect", locked, "--output", Path("again.pdf"), "--open-password-env", open);

        Assert.Contains("can't be repaired safely", repair.Error);
        Assert.Contains("Supply its password", protect.Error); // None was given, so none is wrong.
        Assert.False(File.Exists(Path("repaired.pdf")) || File.Exists(Path("again.pdf")));
    }

    [Theory]
    [InlineData("page-numbers", 0, null)]
    [InlineData("watermark", 0, null)]
    [InlineData("crop", 0, null)]
    [InlineData("protect", 4, "needs its owner password")]
    [InlineData("repair", 5, "no damage to repair")]
    public async Task ACopyThatDeniesCopyingStillTakesTheChangesItAllows(string command, int exit, string? refusal) {
        string locked = Path("locked.pdf"), output = Path("edited.pdf"), open = Variable("reader-secret"), owner = Variable("owner-secret");
        await Succeeds("protect", Source(2), "--output", locked, "--open-password-env", open, "--permissions-password-env", owner, "--deny", "copying");
        string[] settings = command switch {
            "watermark" => ["--text", "DRAFT"], "crop" => ["--margin", "10"], "protect" => ["--open-password-env", owner], "page-numbers" => ["--text", "{n}/{total}"], _ => []
        };

        var result = await Run([command, locked, "--output", output, "--password-env", open, .. settings]);

        Assert.True(result.Exit == exit, result.Output + result.Error);
        Assert.Equal(refusal is null, File.Exists(output));
        if (refusal is not null) {
            Assert.Contains(refusal, result.Error);
            return;
        }
        PdfDocumentSecurityInfo security = PdfDocument.Load(output, new PdfLoadOptions { Password = "reader-secret" }).InspectForViewing().Security;
        Assert.False(security.AllowedStandardPermissions!.Value.HasFlag(PdfStandardPermissions.CopyContents));
        // The owner may read the content, which shows that the change was made.
        PdfDocument before = PdfDocument.Load(locked, new PdfLoadOptions { Password = "owner-secret" });
        PdfDocument after = PdfDocument.Load(output, new PdfLoadOptions { Password = "owner-secret" });
        if (command == "crop") Assert.Equal(before.GetPageLayouts()[0].VisualWidth - 20D, after.GetPageLayouts()[0].VisualWidth, 3);
        else {
            string added = command == "watermark" ? "DRAFT" : "2/2";
            Assert.DoesNotContain(added, before.ExtractText());
            Assert.Contains(added, after.ExtractText());
        }
    }

    [Fact]
    public async Task EditsThatWouldBreakASignatureAreRefused() {
        string signed = Path("signed.pdf"), password = Variable("open-secret");
        string certificate = Certificate("certificate-secret"), certificatePassword = Variable("certificate-secret");
        await Succeeds("sign", Source(1), "--output", signed, "--certificate", certificate, "--certificate-password-env", certificatePassword);

        foreach (string[] edit in new[] {
            new[] { "page-numbers" }, ["watermark", "--text", "DRAFT"], ["crop", "--margin", "5"], ["protect", "--open-password-env", password], ["repair"]
        }) {
            string output = Path("edited.pdf");
            var refused = await Run([edit[0], signed, "--output", output, .. edit[1..]]);
            Assert.True(refused.Exit != 0 && !File.Exists(output), edit[0] + " changed a signed PDF.");
        }
    }

    [Fact]
    public async Task SigningASignedCopyKeepsBothSignaturesValid() {
        string signed = Path("signed.pdf"), twice = Path("twice.pdf"), certificate = Certificate("certificate-secret");
        string password = Variable("certificate-secret"), wrong = Variable("another-secret");
        var result = await Succeeds("sign", Source(1), "--output", signed, "--certificate", certificate,
            "--certificate-password-env", password, "--reason", "Approved");
        Assert.DoesNotContain("certificate-secret", result.Output + result.Error);
        await Succeeds("sign", signed, "--output", twice, "--certificate", certificate, "--certificate-password-env", password);

        var report = PdfDocument.Load(twice).Security.ValidateSignatures(new PdfCmsSignatureCryptographyProvider(OfficeSecurityProvider.Default));
        Assert.Equal(2, report.SignatureCount);
        Assert.True(report.MathematicalSignaturesVerified && report.DigestVerified);

        var refused = await Run("sign", signed, "--output", Path("refused.pdf"), "--certificate", certificate, "--certificate-password-env", wrong);
        Assert.True(refused.Exit != 0 && !File.Exists(Path("refused.pdf")));
        Assert.Contains("certificate", refused.Error);
        Assert.DoesNotContain("another-secret", refused.Error);
    }

    [Fact]
    public async Task ADamagedPdfIsPlannedAndRepaired() {
        string source = Path("damaged.pdf"), output = Path("repaired.pdf");
        await File.WriteAllBytesAsync(source, DamagedPdf());
        var plan = await Succeeds("repair", source, "--plan");
        Assert.Contains("executable", plan.Output);
        Assert.Single(Directory.GetFiles(_root));

        await Succeeds("repair", source, "--output", output);
        var healthy = await Succeeds("repair", output, "--plan");
        Assert.Contains("not needed", healthy.Output);
        Assert.Equal(1, PdfDocument.Load(output).Inspect().PageCount);
    }

    [Fact]
    public async Task EveryEditWorksOverMcp() {
        string source = Source(2), damaged = Path("damaged.pdf"), certificate = Certificate("admitted-secret");
        await File.WriteAllBytesAsync(damaged, DamagedPdf());
        const string Admitted = "PDF_EDIT_ADMITTED";
        using var timeout = new CancellationTokenSource(TimeSpan.FromMinutes(2));
        await using McpTestServer server = await McpTestServer.StartAsync(new StdioClientTransportOptions {
            Name = "officeimo-pdf-edit-test", Command = "dotnet", WorkingDirectory = _root,
            Arguments = [typeof(OfficeImoToolApp).Assembly.Location, "mcp", "serve", "--stdio", "--pdf-password-env", Admitted],
            EnvironmentVariables = new Dictionary<string, string?> {
                [AgentPathPolicy.AllowedRootsEnvironmentVariable] = _root, [Admitted] = "admitted-secret", ["PDF_EDIT_OTHER"] = "admitted-secret"
            }
        }, timeout.Token);
        async Task<CallToolResult> Call(string tool, string input, string? output, params (string Name, object Value)[] arguments) {
            var values = new Dictionary<string, object?> { ["path"] = input };
            if (output is not null) values["outputPath"] = Path(output);
            foreach ((string name, object value) in arguments) values[name] = value;
            CallToolResult result = await server.Client.CallToolAsync(tool, values, cancellationToken: timeout.Token);
            Assert.DoesNotContain("admitted-secret", result.StructuredContent?.GetRawText() + string.Join(' ', result.Content.OfType<TextContentBlock>().Select(item => item.Text)));
            return result;
        }

        Assert.False((await Call("officeimo_add_pdf_page_numbers", source, "numbered.pdf", ("text", "No. {n}"))).IsError);
        Assert.Contains("No. 2", Pages(Path("numbered.pdf"))[1].ExtractText());
        Assert.False((await Call("officeimo_add_pdf_watermark", source, "marked.pdf", ("text", "DRAFT"), ("direction", "level"))).IsError);
        Assert.Contains("DRAFT", Pages(Path("marked.pdf"))[0].ExtractText());
        Assert.False((await Call("officeimo_crop_pdf", source, "cropped.pdf", ("margin", 10))).IsError);
        Assert.Equal(80, PdfDocument.Load(Path("cropped.pdf")).Inspect().Pages[0].Height, 2);
        Assert.False((await Call("officeimo_repair_pdf", damaged, "repaired.pdf")).IsError);
        Assert.Contains("not needed", (await Call("officeimo_plan_pdf_repair", Path("repaired.pdf"), null)).StructuredContent!.Value.GetRawText());
        Assert.False((await Call("officeimo_protect_pdf", source, "protected.pdf", ("openPasswordEnvironmentVariable", Admitted))).IsError);
        Assert.Equal(2, PdfDocument.Load(Path("protected.pdf"), new PdfLoadOptions { Password = "admitted-secret" }).Inspect().PageCount);

        // A variable the host didn't admit is refused, although it exists.
        Assert.True((await Call("officeimo_protect_pdf", source, "refused.pdf", ("openPasswordEnvironmentVariable", "PDF_EDIT_OTHER"))).IsError);
        Assert.False((await Call("officeimo_sign_pdf", source, "signed.pdf", ("certificatePath", certificate), ("certificatePasswordEnvironmentVariable", Admitted))).IsError);
        Assert.Equal(1, PdfDocument.Load(Path("signed.pdf")).Security.ValidateSignatures().SignatureCount);
        Assert.True((await Call("officeimo_sign_pdf", source, "refused.pdf", ("certificatePath", certificate), ("certificatePasswordEnvironmentVariable", "PDF_EDIT_OTHER"))).IsError);
        Assert.False(File.Exists(Path("refused.pdf")));
    }

    /// <summary>A PDF whose cross-reference table can't be found at the offset the file names.</summary>
    internal static byte[] DamagedPdf() {
        byte[] bytes = PdfDocument.Create(d => d.Content(c => c.Paragraph(p => p.AddText("Recovered page")))).ToBytes();
        string text = Encoding.Latin1.GetString(bytes);
        int marker = text.LastIndexOf("startxref", StringComparison.Ordinal);
        return Encoding.Latin1.GetBytes(text[..marker] + "startxref\n1\n%%EOF\n");
    }

    /// <summary>Writes a certificate made for this test. No certificate store is involved.</summary>
    internal static void WriteCertificate(string path, string password) {
        using RSA rsa = RSA.Create(2048);
        var request = new CertificateRequest("CN=OfficeIMO PDF Command Test", rsa, HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1);
        request.CertificateExtensions.Add(new X509KeyUsageExtension(X509KeyUsageFlags.DigitalSignature, true));
        using X509Certificate2 certificate = request.CreateSelfSigned(DateTimeOffset.UtcNow.AddDays(-1), DateTimeOffset.UtcNow.AddDays(1));
        File.WriteAllBytes(path, certificate.Export(X509ContentType.Pfx, password));
    }

    private string Certificate(string password) { string path = Path("signer.pfx"); WriteCertificate(path, password); return path; }
    private string Path(string name) => System.IO.Path.Combine(_root, name);
    private string Source(int pages) { string path = Path("source.pdf"); PdfAutomationCommandTests.CreatePdf(path, pages); return path; }
    private static PdfReadPage[] Pages(string path) => PdfReadDocument.Open(File.ReadAllBytes(path)).Pages.ToArray();

    private string Variable(string value) {
        string name = "OFFICEIMO_PDF_EDIT_" + Guid.NewGuid().ToString("N");
        _variables.Add(name);
        Environment.SetEnvironmentVariable(name, value);
        return name;
    }

    private static async Task<(int Exit, string Output, string Error)> Succeeds(params string[] args) {
        var result = await Run(args);
        Assert.True(result.Exit == 0, result.Error);
        return result;
    }

    private static async Task<(int Exit, string Output, string Error)> Run(params string[] args) {
        using var output = new StringWriter();
        using var error = new StringWriter();
        int exit = await PdfCommand.RunAsync(args, output, error);
        return (exit, output.ToString(), error.ToString());
    }
}
