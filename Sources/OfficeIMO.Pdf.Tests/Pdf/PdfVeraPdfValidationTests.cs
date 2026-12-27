using System.Diagnostics;
using System.Globalization;
using System.Runtime.InteropServices;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

/// <summary>Runs a small stand-in that prints a recorded veraPDF 1.30.4 report, so the contract holds without veraPDF installed.</summary>
public sealed class PdfVeraPdfValidationTests : IDisposable {
    private const string FailedRules = """
          <rule specification="ISO 19005-3:2012" clause="6.2.10" testNumber="1" status="failed" failedChecks="4">
            <description>Text needs a
              usable font</description>
          </rule>
          <rule specification="ISO 19005-3:2012" clause="6.1.3" testNumber="1" status="failed" failedChecks="1">
            <description>The trailer shall contain the ID keyword</description>
          </rule>
""";

    private readonly string _folder = Path.Combine(Path.GetTempPath(), "officeimo vera test " + Guid.NewGuid().ToString("N"));
    private readonly PdfComplianceArtifact _artifact = PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Archive"))
        .CreateComplianceArtifact(PdfComplianceProfile.PdfA3B);

    public PdfVeraPdfValidationTests() => Directory.CreateDirectory(_folder);

    public void Dispose() => Directory.Delete(_folder, recursive: true);

    [Fact]
    public async Task ConformingPdfGivesProofForTheExactBytes() {
        PdfExternalValidationResult result = await _artifact.ValidateWithVeraPdfAsync(StandIn(Report(compliant: true), exitCode: 0));

        Assert.True(result.Status == PdfExternalValidationStatus.Passed, result.Diagnostic);
        Assert.Equal((PdfExternalValidatorKind.VeraPdf, "1.30.4", "PDF/A-3b", 0), (result.ValidatorKind, result.ValidatorVersion, result.Profile, result.ExitCode));
        Assert.True(Assert.Single(_artifact.AssessProof(new[] { result }).ExternalValidatorProofs).IsSatisfied);
        Assert.Equal(_artifact.ToBytes(), File.ReadAllBytes(Path.Combine(_folder, "seen.pdf")));
        Assert.False(Directory.Exists(File.ReadAllText(Path.Combine(_folder, "workfolder.txt")).Trim()));
    }

    [Fact]
    public async Task NonconformingPdfListsEachFailedRuleInOrder() {
        PdfExternalValidationResult result = await _artifact.ValidateWithVeraPdfAsync(StandIn(Report(compliant: false), exitCode: 1));

        Assert.Equal(PdfExternalValidationStatus.Failed, result.Status);
        Assert.Equal(new[] {
            "veraPDF 1.30.4 found that the PDF does not conform to PDF/A-3b. Failed rules: 2.",
            "6.1.3-1 (ISO 19005-3:2012, 1 failed check): The trailer shall contain the ID keyword",
            "6.2.10-1 (ISO 19005-3:2012, 4 failed checks): Text needs a usable font"
        }, result.Diagnostic.Split('\n'));
    }

    [Theory]
    [InlineData("nonzero exit", 1, "", "")]
    [InlineData("unknown exit", 5, "", "")]
    [InlineData("other profile", 0, "PDF/A-3b validation", "PDF/A-2b validation")]
    [InlineData("other file", 0, "<item size=\"", "<item size=\"9")]
    [InlineData("two files", 0, "</jobs>", "<job/></jobs>")]
    [InlineData("stopped early", 0, "jobEndStatus=\"normal\"", "jobEndStatus=\"timeout\"")]
    [InlineData("encrypted", 0, "encrypted=\"0\"", "encrypted=\"1\"")]
    [InlineData("contradicts itself", 0, "failedRules=\"0\"", "failedRules=\"2\"")]
    [InlineData("failure without its rules", 1, "isCompliant=\"true\"", "isCompliant=\"false\"")]
    [InlineData("no outcome", 0, "isCompliant=\"true\"", "")]
    [InlineData("no version", 0, "id=\"core\"", "id=\"apps\"")]
    [InlineData("cut off", 0, "</report>", "")]
    public async Task ReportThatDoesNotProveTheCheckIsAnError(string reason, int exitCode, string replace, string with) {
        string report = Report(compliant: true);
        if (replace.Length != 0) {
            Assert.Contains(replace, report, StringComparison.Ordinal);
            report = report.Replace(replace, with);
        }

        PdfExternalValidationResult result = await _artifact.ValidateWithVeraPdfAsync(StandIn(report, exitCode));

        Assert.True(result.Status == PdfExternalValidationStatus.Error, reason + ": " + result.Status);
        Assert.Equal(exitCode, result.ExitCode);
        Assert.False(Assert.Single(_artifact.AssessProof(new[] { result }).ExternalValidatorProofs).IsSatisfied);
    }

    [Fact]
    public async Task MissingProgramOrEmptyOutputIsAnErrorWithTheReason() {
        string missing = Path.Combine(_folder, "missing", "verapdf");
        PdfExternalValidationResult notFound = await _artifact.ValidateWithVeraPdfAsync(missing);
        PdfExternalValidationResult silent = await _artifact.ValidateWithVeraPdfAsync(StandIn(string.Empty, exitCode: 1, "echo Java was not found 1>&2"));

        Assert.Equal((PdfExternalValidationStatus.Error, "veraPDF was not found at " + missing + "."), (notFound.Status, notFound.Diagnostic));
        Assert.Equal(PdfExternalValidationStatus.Error, silent.Status);
        Assert.Contains("Java was not found", silent.Diagnostic, StringComparison.Ordinal);
        await Assert.ThrowsAsync<NotSupportedException>(() => PdfDocument.Create().CreateComplianceArtifact(PdfComplianceProfile.PdfX4).ValidateWithVeraPdfAsync(missing));
    }

    [Fact]
    public async Task TimeoutStopsTheCheckAndCancellationThrows() {
        string slow = StandIn(Report(compliant: true), exitCode: 0, IsWindows ? "ping -n 60 127.0.0.1 >nul" : "sleep 60");
        var clock = Stopwatch.StartNew();

        PdfExternalValidationResult result = await _artifact.ValidateWithVeraPdfAsync(slow, TimeSpan.FromSeconds(1));
        using var cancellation = new CancellationTokenSource(TimeSpan.FromSeconds(1));
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => _artifact.ValidateWithVeraPdfAsync(slow, cancellationToken: cancellation.Token));

        Assert.Equal(PdfExternalValidationStatus.Error, result.Status);
        Assert.Contains("did not finish within 00:00:01", result.Diagnostic, StringComparison.Ordinal);
        Assert.True(clock.Elapsed < TimeSpan.FromSeconds(50));
        Assert.False(Directory.Exists(File.ReadAllText(Path.Combine(_folder, "workfolder.txt")).Trim()));
    }

    /// <summary>Needs veraPDF, like the gates in <see cref="PdfComplianceGateTests"/> that cover conforming files.</summary>
    [Fact]
    public void InstalledVeraPdfRejectsAPdfWithoutTheProfile() {
        PdfExternalValidationResult? result = PdfVeraPdf.Validate(_artifact.ToBytes(), PdfComplianceProfile.PdfA3B);
        if (result == null) return;

        Assert.True(result.Status == PdfExternalValidationStatus.Failed, result.Diagnostic);
        Assert.Contains("\n6.6.2.1-1 (ISO 19005-3:2012, 1 failed check): ", result.Diagnostic, StringComparison.Ordinal);
    }

    private static bool IsWindows => RuntimeInformation.IsOSPlatform(OSPlatform.Windows);

    private string Report(bool compliant) => $"""
<?xml version="1.0" encoding="utf-8"?>
<report>
  <buildInformation>
    <releaseDetails id="core" version="1.30.4" buildDate="2026-11-09T13:07:00+01:00"></releaseDetails>
    <releaseDetails id="gui" version="1.30.0" buildDate="2026-11-09T15:19:00+01:00"></releaseDetails>
  </buildInformation>
  <jobs>
    <job>
      <item size="{_artifact.ToBytes().Length.ToString(CultureInfo.InvariantCulture)}"><name>artifact.pdf</name></item>
      <validationReport jobEndStatus="normal" profileName="PDF/A-3b validation profile" isCompliant="{(compliant ? "true" : "false")}">
        <details passedRules="144" failedRules="{(compliant ? 0 : 2)}" passedChecks="340" failedChecks="{(compliant ? 0 : 5)}">
{(compliant ? string.Empty : FailedRules)}
        </details>
      </validationReport>
    </job>
  </jobs>
  <batchSummary totalJobs="1" failedToParse="0" encrypted="0" outOfMemory="0" veraExceptions="0"></batchSummary>
</report>
""";

    private string StandIn(string report, int exitCode, string command = "") {
        File.WriteAllText(Path.Combine(_folder, "report.xml"), report);
        string code = exitCode.ToString(CultureInfo.InvariantCulture);
        string path = Path.Combine(_folder, IsWindows ? "verapdf.bat" : "verapdf");
        File.WriteAllText(path, IsWindows
            ? "@echo off\r\ncd > \"%~dp0workfolder.txt\"\r\ncopy /y artifact.pdf \"%~dp0seen.pdf\" >nul\r\n" + command + "\r\ntype \"%~dp0report.xml\"\r\nexit /b " + code + "\r\n"
            : "#!/bin/sh\nhere=$(dirname \"$0\")\npwd > \"$here/workfolder.txt\"\ncp artifact.pdf \"$here/seen.pdf\"\n" + command + "\ncat \"$here/report.xml\"\nexit " + code + "\n");
#if NET
        if (!OperatingSystem.IsWindows()) File.SetUnixFileMode(path, UnixFileMode.UserRead | UnixFileMode.UserWrite | UnixFileMode.UserExecute);
#endif
        return path;
    }
}
