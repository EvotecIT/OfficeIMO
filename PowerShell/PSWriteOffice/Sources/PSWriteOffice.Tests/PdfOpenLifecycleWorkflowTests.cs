using System.Management.Automation;
using System.Management.Automation.Runspaces;
using OfficeIMO;
using OfficeIMO.Pdf;
using PSWriteOffice.Cmdlets.Pdf;

namespace PSWriteOffice.Tests;

[Collection(PowerShellRunspaceCollection.Name)]
public sealed class PdfOpenLifecycleWorkflowTests : IDisposable {
    private readonly string _root = Path.Combine(Path.GetTempPath(), "officeimo-pdf-open-" + Guid.NewGuid().ToString("N"));
    public PdfOpenLifecycleWorkflowTests() => Directory.CreateDirectory(_root);
    public void Dispose() => Directory.Delete(_root, true);

    [Fact]
    public void LoadedBlockSavesSuccessiveEditsInPlace() {
        string source = CreateSource("review[final].pdf");
        using var runspace = Open();
        using var shell = PowerShell.Create();
        shell.Runspace = runspace;
        shell.AddScript("param($file) $file | Open-OfficePdf -PassThru -Content { Remove-OfficePdfPage -Page 2; Set-OfficePdfDocumentProperty -Title 'Reviewed'; Remove-OfficePdfPage -Page last }")
            .AddArgument(new FileInfo(source));
        var results = shell.Invoke();
        Assert.False(shell.HadErrors, Errors(shell));
        Assert.Equal(source, Assert.IsType<FileInfo>(Assert.Single(results).BaseObject).FullName);
        using var saved = PdfDocument.Load(source);
        Assert.Single(saved.Pages);
        Assert.Contains("First page", saved.Read().Text);
        Assert.DoesNotContain("Second page", saved.Read().Text);
        Assert.Equal("Reviewed", saved.Inspect().Properties.Title);
        Assert.Single(Directory.GetFiles(_root));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RejectedOrFailedBlockPreservesTheFile(bool whatIf) {
        string source = CreateSource("input.pdf");
        byte[] original = File.ReadAllBytes(source);
        using var runspace = Open();
        using var shell = PowerShell.Create();
        shell.Runspace = runspace;
        runspace.SessionStateProxy.SetVariable("entered", false);
        shell.AddCommand("Open-OfficePdf").AddParameter("LiteralPath", source)
            .AddParameter("Content", ScriptBlock.Create("$global:entered = $true; Remove-OfficePdfPage -Page 2; throw 'edit-failed'"));
        if (whatIf) shell.AddParameter("WhatIf");
        Exception? error = Record.Exception(() => shell.Invoke());
        Assert.Equal(!whatIf, (bool)runspace.SessionStateProxy.GetVariable("entered"));
        Assert.Equal(!whatIf, error != null || shell.HadErrors);
        Assert.Equal(original, File.ReadAllBytes(source));
        Assert.Single(Directory.GetFiles(_root));
    }

    [Fact]
    public void WildcardOpenReturnsLiveDocumentsAndCloseDoesNotWrite() {
        string first = CreateSource("first.pdf"), second = CreateSource("second.pdf");
        byte[] original = File.ReadAllBytes(first);
        using var runspace = Open();
        using var shell = PowerShell.Create();
        shell.Runspace = runspace;
        shell.AddCommand("Open-OfficePdf").AddParameter("Path", Path.Combine(_root, "*.pdf"));
        var documents = shell.Invoke().Select(value => Assert.IsType<PdfDocument>(value.BaseObject)).ToArray();
        Assert.False(shell.HadErrors, Errors(shell));
        Assert.Equal(2, documents.Length);
        foreach (PdfDocument document in documents) {
            Assert.Contains(document.FilePath, new[] { first, second });
            shell.Commands.Clear();
            shell.AddCommand("Close-OfficePdf").AddParameter("Document", document);
            Assert.Empty(shell.Invoke());
            Assert.False(shell.HadErrors, Errors(shell));
        }
        Assert.Equal(original, File.ReadAllBytes(first));
    }

    [Fact]
    public void EveryPipelineInputRunsTheBlockAndIsSavedInPlace() {
        string first = CreateSource("first.pdf"), second = CreateSource("second.pdf");
        using var runspace = Open();
        using var shell = PowerShell.Create();
        shell.Runspace = runspace;
        shell.AddScript("param($files) $files | Open-OfficePdf -Content { Set-OfficePdfDocumentProperty -Title 'Batch reviewed' }")
            .AddArgument(new[] { new FileInfo(first), new FileInfo(second) });
        shell.Invoke();
        Assert.False(shell.HadErrors, Errors(shell));
        foreach (string path in new[] { first, second }) {
            using var saved = PdfDocument.Load(path);
            Assert.Equal("Batch reviewed", saved.Inspect().Properties.Title);
        }
        Assert.Equal(2, Directory.GetFiles(_root).Length);
    }

    [Fact]
    public void SecurePasswordOverrideRetainsTheNativePageSelection() {
        string path = CreateSource("restricted.pdf", "open-secret");
        var options = new PdfLoadOptions { Password = "do-not-use", PageSelector = OfficePageSelector.From(2) };
        using var password = new System.Security.SecureString();
        foreach (char character in "open-secret") password.AppendChar(character);
        password.MakeReadOnly();
        using var runspace = Open();
        using var shell = PowerShell.Create();
        shell.Runspace = runspace;
        shell.AddCommand("Open-OfficePdf").AddParameter("LiteralPath", path).AddParameter("LoadOptions", options)
            .AddParameter("Password", password);
        var result = shell.Invoke();
        Assert.False(shell.HadErrors, Errors(shell));
        using var document = Assert.IsType<PdfDocument>(Assert.Single(result).BaseObject);
        var read = document.Read();
        Assert.Single(read.Pages);
        Assert.Contains("Second page", read.Text);
        Assert.DoesNotContain("First page", read.Text);
        Assert.DoesNotContain("Last page", read.Text);
        Assert.Equal("do-not-use", options.Password);
    }

    private string CreateSource(string name, string? password = null) {
        string path = Path.Combine(_root, name);
        using var document = PdfDocument.Create();
        document.Compose(compose => compose.Content(content => content.Paragraph(p => p.AddText("First page")).PageBreak()
            .Paragraph(p => p.AddText("Second page")).PageBreak().Paragraph(p => p.AddText("Last page"))));
        document.Save(path, new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report, Encryption = password == null ? null : new PdfStandardEncryptionOptions(password) });
        return path;
    }
    private static Runspace Open() {
        var state = InitialSessionState.CreateDefault();
        state.ImportPSModule(new[] { typeof(NewOfficePdfCommand).Assembly.Location });
        var runspace = RunspaceFactory.CreateRunspace(state);
        runspace.Open();
        return runspace;
    }
    private static string Errors(PowerShell shell) => string.Join(Environment.NewLine, shell.Streams.Error.Select(error => error.ToString()));
}
