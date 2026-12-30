using System.Management.Automation;
using System.Management.Automation.Runspaces;
using OfficeIMO;
using OfficeIMO.Pdf;
using OfficeIMO.Ocr.Process;
using PSWriteOffice.Cmdlets.Reader;
using PSWriteOffice.Models.Pdf;
using PSWriteOffice.Models.Reader;

namespace PSWriteOffice.Tests;

[Collection(PowerShellRunspaceCollection.Name)]
public sealed class ReaderPdfPolicyWorkflowTests {
    [Fact]
    public void ReadFactorySnapshotsBasePolicyAndSelectsRequestedPages() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-pdf-read-factory-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try {
            string path = Path.Combine(root, "source.pdf");
            using (var document = PdfDocument.Create(pdf => {
                pdf.Page(page => page.Content(content => content.Paragraph("First omitted page")));
                pdf.Page(page => page.Content(content => content.Paragraph("Second selected page")));
            })) document.Save(path);
            var policy = new PdfLoadOptions {
                ParsingMode = PdfParsingMode.Strict, Password = "captured-test-policy",
                PermissionPolicy = PdfPermissionPolicy.IgnoreRestrictions,
                MaxInputBytes = new FileInfo(path).Length + 1
            };
            var layout = new PdfTextLayoutOptions { ForceSingleColumn = true };
            using var runspace = OpenRunspace();
            runspace.SessionStateProxy.SetVariable("policy", policy);
            runspace.SessionStateProxy.SetVariable("layout", layout);
            using var shell = PowerShell.Create(); shell.Runspace = runspace;
            shell.AddScript("New-OfficePdfLoadOptions -LoadOptions $policy -Profile Fast -Page 2 -LayoutOptions $layout -IgnorePermissionRestrictions:$false");
            var options = Assert.IsType<PdfLoadOptions>(Assert.Single(shell.Invoke()).BaseObject);
            Assert.False(shell.HadErrors, string.Join(Environment.NewLine, shell.Streams.Error));
            Assert.NotSame(policy, options);
            Assert.NotSame(policy.Limits, options.Limits);
            Assert.NotSame(layout, options.LayoutOptions);
            Assert.Equal(PdfReadProfile.Fast, options.Profile);
            Assert.Equal(PdfParsingMode.Strict, options.ParsingMode);
            Assert.Equal(policy.MaxInputBytes, options.MaxInputBytes);
            Assert.Equal(PdfPermissionPolicy.Enforce, options.PermissionPolicy);
            Assert.Equal(PdfReadProfile.Structured, policy.Profile);
            Assert.Equal(PdfPermissionPolicy.IgnoreRestrictions, policy.PermissionPolicy);
            Assert.Null(policy.PageSelector);
            layout.ForceSingleColumn = false;
            Assert.True(options.LayoutOptions.ForceSingleColumn);
            shell.Commands.Clear(); shell.Streams.Error.Clear();
            shell.AddCommand("Read-OfficeDocument").AddParameter("LiteralPath", path).AddParameter("Options", new object[] { options })
                .AddParameter("As", "Text").AddParameter("ErrorAction", "Stop");
            string text = string.Join("\n", shell.Invoke().Select(item => item.ToString()));
            Assert.False(shell.HadErrors, string.Join(Environment.NewLine, shell.Streams.Error));
            Assert.Contains("Second selected page", text);
            Assert.DoesNotContain("First omitted page", text);
        } finally { Directory.Delete(root, true); }
    }

    [Fact]
    public void OcrReadFactoryAppliesNativeRasterBudgetBeforeStartingAProvider() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-pdf-ocr-policy-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try {
            string path = Path.Combine(root, "source.pdf");
            using (var document = PdfDocument.Create(pdf => pdf.Page(page => page.Content(content => content.Paragraph("OCR policy source")))))
                document.Save(path);
            var provider = new OfficeOcrOptions {
                Provider = new ProcessOcrEngine(new ProcessOcrEngineOptions { FileName = Path.Combine(root, "not-a-provider") })
            };
            using var runspace = OpenRunspace();
            runspace.SessionStateProxy.SetVariable("provider", provider);
            runspace.SessionStateProxy.SetVariable("path", path);
            using var shell = PowerShell.Create(); shell.Runspace = runspace;
            shell.AddScript("$ocr = New-OfficeOcrOptions -Engine $provider.Provider -RecognitionOptions @{ MaxPixelsPerPage = 1; Dpi = 72 }; try { Read-OfficeDocument -LiteralPath $path -As Ocr -OcrOptions $ocr -ErrorAction Stop } catch { $_.Exception.Message }");
            string message = Assert.IsType<string>(Assert.Single(shell.Invoke()).BaseObject);
            Assert.Contains("pixel", message, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("not-a-provider", message, StringComparison.OrdinalIgnoreCase);
            Assert.Equal(new[] { path }, Directory.GetFiles(root));
        } finally { Directory.Delete(root, true); }
    }

    [Fact]
    public void TypedPdfPolicyEnforcesInputAdmissionBeforeReadingText() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-reader-pdf-policy-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try {
            string path = Path.Combine(root, "source.pdf");
            using (var document = PdfDocument.Create()) {
                document.Compose(builder => builder.Content(content => content.Paragraph("Reader policy source text")));
                document.Save(path);
            }
            var state = InitialSessionState.CreateDefault();
            state.ImportPSModule(new[] { typeof(ReadOfficeDocumentCommand).Assembly.Location });
            using var runspace = RunspaceFactory.CreateRunspace(state); runspace.Open();
            using var shell = PowerShell.Create(); shell.Runspace = runspace;
            shell.AddCommand("Read-OfficeDocument").AddParameter("LiteralPath", path).AddParameter("As", "Text")
                .AddParameter("Options", new object[] { new PdfLoadOptions {
                    MaxInputBytes = new FileInfo(path).Length + 1
                } }).AddParameter("ErrorAction", "Stop");
            var accepted = shell.Invoke();
            Assert.False(shell.HadErrors, string.Join(Environment.NewLine, shell.Streams.Error));
            Assert.Contains("Reader policy source text", string.Join("\n", accepted.Select(item => item.ToString())));
            shell.Commands.Clear(); shell.Streams.Error.Clear();
            shell.AddCommand("Read-OfficeDocument").AddParameter("LiteralPath", path).AddParameter("As", "Text")
                .AddParameter("Options", new object[] { new PdfLoadOptions {
                    MaxInputBytes = 1
                } }).AddParameter("ErrorAction", "Stop");
            Exception? failure = Record.Exception(() => shell.Invoke());
            var errors = shell.Streams.Error.Select(error => error.Exception).ToList();
            // The file fails alone, so Stop keeps its exception in the error record.
            if (failure != null) errors.Add(failure is ActionPreferenceStopException stopped ? stopped.ErrorRecord.Exception : failure);
            Assert.Contains(errors.SelectMany(ExceptionChain), error => error is OfficeLimitExceededException { Owner: OfficeLimitOwners.Pdf } limit &&
                limit.LimitName == nameof(PdfLoadOptions.MaxInputBytes) && limit.Limit == 1);
        } finally { Directory.Delete(root, true); }
    }

    private static IEnumerable<Exception> ExceptionChain(Exception error) {
        yield return error;
        if (error is AggregateException aggregate) {
            foreach (var inner in aggregate.InnerExceptions)
                foreach (var nested in ExceptionChain(inner)) yield return nested;
        } else if (error.InnerException != null) {
            foreach (var nested in ExceptionChain(error.InnerException)) yield return nested;
        }
    }

    private static Runspace OpenRunspace() {
        var state = InitialSessionState.CreateDefault();
        state.ImportPSModule(new[] { typeof(ReadOfficeDocumentCommand).Assembly.Location });
        var runspace = RunspaceFactory.CreateRunspace(state); runspace.Open(); return runspace;
    }
}
