using System.Buffers.Binary;
using OfficeIMO.Pdf;

namespace OfficeIMO.Workflows.Tests;

public sealed partial class OfficeOutputWorkflowTests {
    [Theory]
    [InlineData(true, false, 599, null)]
    [InlineData(true, false, 598, null)]
    [InlineData(false, false, 599, "RAR_LEGACY_COMPRESSION")]
    [InlineData(true, true, 599, "RAR_LEGACY_COMPRESSION")]
    [InlineData(false, false, 598, "uncompressed-size limit")]
    [InlineData(true, true, 598, "uncompressed-size limit")]
    public async Task UnsupportedLegacyRarIsSkippedOnlyWhenDiscoveredAndTheIgnoreOptionIsEnabled(bool ignore, bool explicitlySelected,
        int maximumEntryBytes, string? expectedError) {
        using var scope = new TestDirectory();
        string folder = Directory.CreateDirectory(Path.Combine(scope.Path, "input")).FullName;
        string report = CreatePdf(folder, "report.pdf", "Folder report");
        string backup = Path.Combine(folder, "backup.rar");
        // The producer's version 29 LZ stream is readable. Mark it as unsupported version 20
        // and repair the header CRC so the workflow reaches the codec policy.
        byte[] archive = File.ReadAllBytes(LegacyFixture("compressed"));
        int file = 7 + BinaryPrimitives.ReadUInt16LittleEndian(archive.AsSpan(12));
        Span<byte> header = archive.AsSpan(file, BinaryPrimitives.ReadUInt16LittleEndian(archive.AsSpan(file + 5)));
        Assert.Equal(0x74, header[2]);
        Assert.Equal(29, header[24]);
        header[24] = 20;
        BinaryPrimitives.WriteUInt16LittleEndian(header, (ushort)StoredRar5Fixture.Crc(header[2..]));
        File.WriteAllBytes(backup, archive);
        string output = Path.Combine(scope.Path, "assembled.pdf");

        PdfAssemblyResult result = await new OfficeWorkflowRunner().AssemblePdfAsync(new PdfAssemblyRequest {
            Sources = explicitlySelected ? [report, backup] : [folder],
            OutputPath = output,
            Options = new PdfAssemblyOptions { IgnoreDiscoveredUnsupportedFiles = ignore, MaxArchiveEntryBytes = maximumEntryBytes }
        });

        if (expectedError == null) {
            Assert.True(result.Succeeded, result.Summary);
            Assert.Equal("Folder report", Assert.Single(PdfReadDocument.Open(File.ReadAllBytes(output)).Pages).ExtractText().Trim());
        } else {
            Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
            Assert.Contains(expectedError, result.Summary, StringComparison.Ordinal);
            Assert.False(File.Exists(output));
        }
    }

    [Theory]
    [InlineData("stored", true, 599, "1")]
    [InlineData("stored", false, 599, "1")]
    [InlineData("compressed", true, 599, "1")]
    [InlineData("compressed", false, 599, "1")]
    [InlineData("mixed", false, 599, "2")]
    [InlineData("mixed", false, 598, null)]
    public async Task StoredAndCompressedLegacyRarDocumentsFollowTheSelectedEntryLimit(string fixture, bool explicitlySelected,
        int maximumEntryBytes, string? entryCount) {
        using var scope = new TestDirectory();
        string folder = Directory.CreateDirectory(Path.Combine(scope.Path, "input")).FullName;
        string backup = Path.Combine(folder, "backup.rar");
        File.Copy(LegacyFixture(fixture), backup);
        string output = Path.Combine(scope.Path, "assembled.pdf");

        PdfAssemblyResult result = await new OfficeWorkflowRunner().AssemblePdfAsync(new PdfAssemblyRequest {
            Sources = [explicitlySelected ? backup : folder],
            OutputPath = output,
            Options = new PdfAssemblyOptions { IgnoreDiscoveredUnsupportedFiles = true, MaxArchiveEntryBytes = maximumEntryBytes }
        });

        if (entryCount == null) {
            Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
            Assert.Contains("configured uncompressed-size limit", result.Summary, StringComparison.Ordinal);
            Assert.False(File.Exists(output));
            return;
        }
        Assert.True(result.Succeeded, result.Summary);
        var pages = PdfReadDocument.Open(File.ReadAllBytes(output)).Pages;
        Assert.Equal(fixture == "mixed" ? 2 : 1, pages.Count);
        Assert.All(pages, page => Assert.Equal("A verified RAR5 document", page.ExtractText().Trim()));
        OfficeDiagnostic diagnostic = Assert.Single(result.Diagnostics, item => item.Code == "ArchiveExpanded");
        Assert.Equal("RarLegacy", diagnostic.Details["format"]);
        Assert.Equal(entryCount, diagnostic.Details["entryCount"]);
    }

    [Theory]
    [InlineData(false, "checksum")]
    [InlineData(true, "unsafe or oversized relative path")]
    public async Task IgnoringUnsupportedFilesDoesNotHideLegacyPayloadCorruptionOrUnsafeNames(bool unsafePath, string expected) {
        using var scope = new TestDirectory();
        string folder = Directory.CreateDirectory(Path.Combine(scope.Path, "input")).FullName;
        CreatePdf(folder, "report.pdf", "Folder report");
        byte[] archive = File.ReadAllBytes(LegacyFixture(unsafePath ? "compressed" : "stored"));
        int file = 7 + BinaryPrimitives.ReadUInt16LittleEndian(archive.AsSpan(12));
        int headerSize = BinaryPrimitives.ReadUInt16LittleEndian(archive.AsSpan(file + 5));
        Assert.Equal(0x74, archive[file + 2]);
        if (unsafePath) {
            Span<byte> header = archive.AsSpan(file, headerSize);
            int name = header.IndexOf("report.pdf"u8);
            Assert.True(name >= 0);
            "../bad.pdf"u8.CopyTo(header[name..]);
            BinaryPrimitives.WriteUInt16LittleEndian(header, (ushort)StoredRar5Fixture.Crc(header[2..]));
        } else {
            archive[file + headerSize] ^= 1; // First stored data byte. Keep all header CRCs intact.
        }
        File.WriteAllBytes(Path.Combine(folder, "backup.rar"), archive);
        string output = Path.Combine(scope.Path, "assembled.pdf");

        PdfAssemblyResult result = await new OfficeWorkflowRunner().AssemblePdfAsync(new PdfAssemblyRequest {
            Sources = [folder], OutputPath = output,
            Options = new PdfAssemblyOptions { IgnoreDiscoveredUnsupportedFiles = true, MaxArchiveEntryBytes = unsafePath ? 598 : 599 }
        });

        Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
        Assert.Contains(expected, result.Summary, StringComparison.OrdinalIgnoreCase);
        Assert.False(File.Exists(output));
    }

    [Theory]
    [InlineData("refuse-unknown-program.rar", true, false, null)]
    [InlineData("refuse-unknown-program.rar", true, true, "unknown filter")]
    [InlineData("refuse-unknown-program.rar", false, false, "unknown filter")]
    [InlineData("control-packed-trimmed.rar", true, false, "truncated")]
    public async Task DiscoverySkipsOnlyDeferredUnsupportedLegacyRarProfiles(string fixture, bool ignore,
        bool explicitlySelected, string? expectedError) {
        using var scope = new TestDirectory();
        string folder = Directory.CreateDirectory(Path.Combine(scope.Path, "input")).FullName;
        string report = CreatePdf(folder, "report.pdf", "Folder report");
        string archivePath = Path.Combine(folder, "backup.rar");
        byte[] archive = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "ArchiveBundles", fixture));
        File.WriteAllBytes(archivePath, RenameLegacyArchiveFile(archive, "PAYLOAD.PDF"u8));

        string output = Path.Combine(scope.Path, "assembled.pdf");
        PdfAssemblyResult result = await new OfficeWorkflowRunner().AssemblePdfAsync(new PdfAssemblyRequest {
            Sources = explicitlySelected ? [report, archivePath] : [folder], OutputPath = output,
            Options = new PdfAssemblyOptions { IgnoreDiscoveredUnsupportedFiles = ignore }
        });

        if (expectedError == null) {
            Assert.True(result.Succeeded, result.Summary);
            Assert.Equal("Folder report", Assert.Single(PdfReadDocument.Open(File.ReadAllBytes(output)).Pages).ExtractText().Trim());
        } else {
            Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
            Assert.Contains(expectedError, result.Summary, StringComparison.OrdinalIgnoreCase);
            Assert.False(File.Exists(output));
        }
    }

    [Fact]
    public async Task DiscoveryKeepsVerifiedLegacyRarDocumentNeighborsOfADeferredUnsupportedMember() {
        using var scope = new TestDirectory();
        string folder = Directory.CreateDirectory(Path.Combine(scope.Path, "input")).FullName;
        string output = Path.Combine(scope.Path, "assembled.pdf");
        string fixtureRoot = Path.Combine(AppContext.BaseDirectory, "Fixtures", "ArchiveBundles");
        byte[] before = RenameLegacyArchiveFile(File.ReadAllBytes(LegacyFixture("stored")), "a-good.pdf"u8);
        byte[] after = RenameLegacyArchiveFile(File.ReadAllBytes(LegacyFixture("stored")), "z-good.pdf"u8);
        byte[] unsupported = RenameLegacyArchiveFile(File.ReadAllBytes(Path.Combine(fixtureRoot, "refuse-unknown-program.rar")), "PAYLOAD.PDF"u8);
        const int mainHeaderEnd = 20, endHeaderBytes = 7;
        File.WriteAllBytes(Path.Combine(folder, "backup.rar"), [
            .. unsupported[..mainHeaderEnd], .. before[mainHeaderEnd..^endHeaderBytes],
            .. unsupported[mainHeaderEnd..^endHeaderBytes], .. after[mainHeaderEnd..^endHeaderBytes],
            .. unsupported[^endHeaderBytes..]
        ]);

        PdfAssemblyResult result = await new OfficeWorkflowRunner().AssemblePdfAsync(new PdfAssemblyRequest {
            Sources = [folder], OutputPath = output,
            Options = new PdfAssemblyOptions { IgnoreDiscoveredUnsupportedFiles = true }
        });

        Assert.True(result.Succeeded, result.Summary);
        var pages = PdfReadDocument.Open(File.ReadAllBytes(output)).Pages;
        Assert.Equal(2, pages.Count);
        Assert.All(pages, page => Assert.Equal("A verified RAR5 document", page.ExtractText().Trim()));
        var expanded = Assert.Single(result.Diagnostics, item => item.Code == "ArchiveExpanded");
        Assert.Equal("3", expanded.Details["entryCount"]);
    }

    private static byte[] RenameLegacyArchiveFile(byte[] archive, ReadOnlySpan<byte> newName) {
        const int nameStart = 32;
        int file = 7 + BinaryPrimitives.ReadUInt16LittleEndian(archive.AsSpan(12));
        int headerSize = BinaryPrimitives.ReadUInt16LittleEndian(archive.AsSpan(file + 5));
        int oldLength = BinaryPrimitives.ReadUInt16LittleEndian(archive.AsSpan(file + 26));
        byte[] header = [.. archive.AsSpan(file, nameStart), .. newName, .. archive.AsSpan(file + nameStart + oldLength, headerSize - nameStart - oldLength)];
        BinaryPrimitives.WriteUInt16LittleEndian(header.AsSpan(5), (ushort)header.Length);
        BinaryPrimitives.WriteUInt16LittleEndian(header.AsSpan(26), (ushort)newName.Length);
        BinaryPrimitives.WriteUInt16LittleEndian(header, (ushort)StoredRar5Fixture.Crc(header.AsSpan(2)));
        return [.. archive[..file], .. header, .. archive[(file + headerSize)..]];
    }

    private static string LegacyFixture(string mode) =>
        Path.Combine(AppContext.BaseDirectory, "Fixtures", "ArchiveBundles", "legacy-" + mode + ".pdf.rar");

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
                MaxArchiveEntryBytes = expectedError == "configured uncompressed-size limit" ? report.Length - 1 : 1024 * 1024,
                MaxArchiveBytes = ignored.Length + report.Length - (expectedError == "MaxExpandedBytes" ? 1 : 0)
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
