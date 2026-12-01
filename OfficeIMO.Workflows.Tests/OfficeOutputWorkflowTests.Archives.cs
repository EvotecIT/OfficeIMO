using OfficeIMO.Pdf;

namespace OfficeIMO.Workflows.Tests;

public sealed partial class OfficeOutputWorkflowTests {
    [Theory]
    [InlineData(true, false, true)]
    [InlineData(false, false, false)]
    [InlineData(true, true, false)]
    public async Task LegacyRarIsSkippedOnlyWhenDiscoveredAndTheIgnoreOptionIsEnabled(bool ignore, bool explicitlySelected, bool succeeds) {
        using var scope = new TestDirectory();
        string folder = Directory.CreateDirectory(Path.Combine(scope.Path, "input")).FullName;
        string report = CreatePdf(folder, "report.pdf", "Folder report");
        string backup = Path.Combine(folder, "backup.rar");
        File.Copy(Path.Combine(AppContext.BaseDirectory, "Fixtures", "ArchiveBundles", "legacy.rar"), backup);
        string output = Path.Combine(scope.Path, "assembled.pdf");

        PdfAssemblyResult result = await new OfficeWorkflowRunner().AssemblePdfAsync(new PdfAssemblyRequest {
            Sources = explicitlySelected ? [report, backup] : [folder],
            OutputPath = output,
            Options = new PdfAssemblyOptions { IgnoreDiscoveredUnsupportedFiles = ignore }
        });

        if (succeeds) {
            Assert.True(result.Succeeded, result.Summary);
            Assert.Equal("Folder report", Assert.Single(PdfReadDocument.Open(File.ReadAllBytes(output)).Pages).ExtractText().Trim());
        } else {
            Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
            Assert.Contains("RAR 4 not supported", result.Summary, StringComparison.OrdinalIgnoreCase);
            Assert.False(File.Exists(output));
        }
    }

    [Theory]
    [InlineData("header", "header checksum")]
    [InlineData("path", "unsafe or oversized relative path")]
    [InlineData("signature", "not a supported ZIP")]
    public async Task IgnoringUnsupportedFilesDoesNotHideCorruptOrUnsafeDiscoveredArchives(string problem, string expected) {
        using var scope = new TestDirectory();
        string folder = Directory.CreateDirectory(Path.Combine(scope.Path, "input")).FullName;
        CreatePdf(folder, "report.pdf", "Folder report");
        string archive = Path.Combine(folder, "backup.rar");
        byte[] packed = StoredRar5Fixture.Create((problem == "path" ? "../notes.bin" : "notes.bin", [1, 2, 3]));
        if (problem == "header") packed[8] ^= 1; // Main header CRC after the eight-byte signature.
        if (problem == "signature") packed[0] ^= 1; // Unknown bytes still fail format admission.
        File.WriteAllBytes(archive, packed);
        string output = Path.Combine(scope.Path, "assembled.pdf");

        PdfAssemblyResult result = await new OfficeWorkflowRunner().AssemblePdfAsync(new PdfAssemblyRequest {
            Sources = [folder], OutputPath = output,
            Options = new PdfAssemblyOptions { IgnoreDiscoveredUnsupportedFiles = true }
        });

        Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
        Assert.Contains(expected, result.Summary, StringComparison.OrdinalIgnoreCase);
        Assert.False(File.Exists(output));
    }

    [Theory]
    [InlineData(null)]
    [InlineData("configured uncompressed-size limit")]
    [InlineData("MaxExpandedBytes")]
    public async Task Rar5AssemblyDefersEntrySizeForUnselectedStoredFilesAndKeepsAggregateLimit(string? expectedError) {
        using var scope = new TestDirectory();
        byte[] report = File.ReadAllBytes(CreatePdf(scope.Path, "report.pdf", "Selected report"));
        var ignored = new byte[2 * 1024 * 1024];
        string archive = Path.Combine(scope.Path, "bundle.rar");
        File.WriteAllBytes(archive, StoredRar5Fixture.Create(("ignored.bin", ignored), ("report.pdf", report)));
        string output = Path.Combine(scope.Path, "assembled.pdf");

        PdfAssemblyResult result = await new OfficeWorkflowRunner().AssemblePdfAsync(new PdfAssemblyRequest {
            Sources = [archive], OutputPath = output,
            Options = new PdfAssemblyOptions {
                IgnoreDiscoveredUnsupportedFiles = true,
                MaximumArchiveEntryBytes = expectedError == "configured uncompressed-size limit" ? report.Length - 1 : 1024 * 1024,
                MaximumArchiveBytes = ignored.Length + report.Length - (expectedError == "MaxExpandedBytes" ? 1 : 0)
            }
        });

        if (expectedError != null) {
            Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
            Assert.Contains(expectedError, result.Summary, StringComparison.OrdinalIgnoreCase);
            Assert.False(File.Exists(output));
            return;
        }
        Assert.True(result.Succeeded, result.Summary);
        Assert.Equal("Selected report",
            Assert.Single(PdfReadDocument.Open(File.ReadAllBytes(output)).Pages).ExtractText().Trim());
        Assert.Equal("2", Assert.Single(result.Diagnostics, item => item.Code == "ArchiveExpanded").Details["entryCount"]);
    }
}
