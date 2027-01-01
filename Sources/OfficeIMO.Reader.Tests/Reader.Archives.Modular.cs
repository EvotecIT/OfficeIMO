using OfficeIMO.Reader;
using OfficeIMO.Reader.Markdown;
using OfficeIMO.Reader.Archives;
using OfficeIMO.Archives;
using System.IO.Compression;
using System.Text;
using Xunit;

namespace OfficeIMO.Tests;

[Collection(ReaderCurrentDirectoryCollection.Name)]
public sealed class ReaderArchivesModularTests {
    [Fact]
    public void ZipTraversal_EmitsWarningsAndRespectsLimits() {
        var zipPath = Path.Combine(Path.GetTempPath(), "officeimo-zip-" + Guid.NewGuid().ToString("N") + ".zip");
        try {
            using (var fs = new FileStream(zipPath, FileMode.Create, FileAccess.ReadWrite, FileShare.None))
            using (var archive = new ZipArchive(fs, ZipArchiveMode.Create, leaveOpen: false)) {
                WriteTextEntry(archive, "safe/one.txt", "one");
                WriteTextEntry(archive, "safe/two.txt", "two");
                WriteTextEntry(archive, "../evil.txt", "bad");
                WriteTextEntry(archive, "/absolute.txt", "bad");
                WriteTextEntry(archive, "deep/a/b/c/d.txt", "deep");
            }

            using ArchiveReader inspection = ArchiveReader.Open(zipPath);
            ArchiveTraversalResult result = inspection.Traverse(new ArchiveTraversalOptions {
                MaxSelectedEntryCount = 2,
                MaxPathDepth = 3,
                MaxExpandedBytes = 128,
                MaxEntryBytes = 32,
                DeterministicOrder = true
            });

            Assert.True(result.Entries.Count <= 2);
            Assert.All(result.Entries, e => Assert.True(e.Path.Split('/').Length <= 3));
            Assert.All(result.Entries, e => Assert.DoesNotContain("..", e.Path, StringComparison.Ordinal));
            Assert.Contains(result.Diagnostics, w => w.Message.Contains("path traversal", StringComparison.OrdinalIgnoreCase));
            Assert.Contains(result.Diagnostics, w => w.Message.Contains("MaxPathDepth", StringComparison.Ordinal)
                || w.Message.Contains("MaxSelectedEntryCount", StringComparison.Ordinal));
        } finally {
            if (File.Exists(zipPath)) File.Delete(zipPath);
        }
    }

    [Fact]
    public void ZipInventoryLimitIsSeparateFromTheAcceptedEntryCount() {
        string zipPath = Path.Combine(Path.GetTempPath(), "officeimo-zip-physical-" + Guid.NewGuid().ToString("N") + ".zip");
        try {
            using (var file = new FileStream(zipPath, FileMode.Create, FileAccess.ReadWrite, FileShare.None))
            using (var archive = new ZipArchive(file, ZipArchiveMode.Create, leaveOpen: false)) {
                WriteTextEntry(archive, "../first.txt", "rejected");
                WriteTextEntry(archive, "../second.txt", "rejected");
                WriteTextEntry(archive, "safe.md", "# Accepted");
            }

            using (ArchiveReader inspection = ArchiveReader.Open(zipPath, new ArchiveReaderOptions { MaxEntryCount = 3 })) {
                ArchiveTraversalResult accepted = inspection.Traverse(new ArchiveTraversalOptions {
                    MaxSelectedEntryCount = 1, DeterministicOrder = false
                });
                Assert.Equal("safe.md", Assert.Single(accepted.Entries).Path);
                Assert.Equal(3, accepted.VisitedEntryCount);
            }

            var limit = Assert.Throws<OfficeLimitExceededException>(
                () => ArchiveReader.Open(zipPath, new ArchiveReaderOptions { MaxEntryCount = 2 }));
            Assert.Contains("MaxEntryCount", limit.LimitName, StringComparison.Ordinal);
        } finally {
            if (File.Exists(zipPath)) File.Delete(zipPath);
        }
    }

    [Fact]
    public void ZipInspectionBoundsNonSeekableSourceBeforeMetadataMaterialization() {
        byte[] source = BuildSimpleZipBytes();
        using (var accepted = new NonSeekableReadStream(source))
        using (ArchiveReader inspection = ArchiveReader.Open(accepted)) {
            Assert.Single(inspection.Traverse().Entries);
        }

        using var oversized = new NonSeekableReadStream(source);
        var limit = Assert.Throws<OfficeLimitExceededException>(() =>
            ArchiveReader.Open(oversized, new ArchiveReaderOptions { MaxInputBytes = source.Length - 1 }));
        Assert.Contains("MaxInputBytes", limit.LimitName, StringComparison.Ordinal);
    }

    [Fact]
    public void ZipInspectionParsesTheBoundedSnapshotWhenSeekableSourceChanges() {
        byte[] small = BuildSimpleZipBytes();
        byte[] replacement;
        using (var buffer = new MemoryStream()) {
            using (var archive = new ZipArchive(buffer, ZipArchiveMode.Create, leaveOpen: true)) {
                for (int index = 0; index < 4; index++) {
                    WriteTextEntry(archive, "entry-" + index + ".md", "replacement");
                }
            }
            replacement = buffer.ToArray();
        }

        using var source = new SwitchAfterFullReadStream(small, replacement);
        using ArchiveReader inspection = ArchiveReader.Open(source, new ArchiveReaderOptions { MaxEntryCount = 1 });
        ArchiveTraversalResult result = inspection.Traverse();

        Assert.True(source.Switched);
        Assert.Equal("docs/readme.md", Assert.Single(result.Entries).Path);
    }

    [Fact]
    public void ZipTraversalBoundsWarningsWithoutDroppingLaterSafeEntries() {
        using var source = new MemoryStream();
        using (var archive = new ZipArchive(source, ZipArchiveMode.Create, leaveOpen: true)) {
            for (int index = 0; index < 4; index++) {
                WriteTextEntry(archive, "../unsafe-" + index + ".txt", "rejected");
            }
            WriteTextEntry(archive, "safe.md", "# Accepted");
        }
        source.Position = 0;

        using ArchiveReader inspection = ArchiveReader.Open(source);
        ArchiveTraversalResult result = inspection.Traverse(new ArchiveTraversalOptions {
            MaxDiagnostics = 2, DeterministicOrder = false
        });

        Assert.Equal("safe.md", Assert.Single(result.Entries).Path);
        Assert.Equal(2, result.Diagnostics.Count);
        Assert.Contains("MaxDiagnostics", result.Diagnostics[1].Message, StringComparison.Ordinal);
    }

    [Fact]
    public void ZipReaderPreflightsOuterAndNestedPhysicalEntryCounts() {
        byte[] nested;
        using (var nestedStream = new MemoryStream()) {
            using (var archive = new ZipArchive(nestedStream, ZipArchiveMode.Create, leaveOpen: true)) {
                WriteTextEntry(archive, "first.md", "First");
                WriteTextEntry(archive, "second.md", "Second");
                WriteTextEntry(archive, "third.md", "Third");
            }
            nested = nestedStream.ToArray();
        }

        byte[] outer;
        using (var outerStream = new MemoryStream()) {
            using (var archive = new ZipArchive(outerStream, ZipArchiveMode.Create, leaveOpen: true)) {
                WriteBytesEntry(archive, "nested.zip", nested);
                WriteTextEntry(archive, "safe.md", "Safe");
            }
            outer = outerStream.ToArray();
        }

        var options = new ReaderArchiveOptions { MaxEntryCount = 2 };
        using (var source = new MemoryStream(outer, writable: false)) {
            ReaderChunk[] chunks = CreateMarkdownZipReader(readerArchiveOptions: options).Enumerate(source, "outer.zip").ToArray();
            Assert.Contains(chunks, chunk => chunk.Kind == ReaderInputKind.Zip &&
                (chunk.Warnings?.Any(warning => warning.Contains("archive parse error", StringComparison.Ordinal)) ?? false));
            Assert.Contains(chunks, chunk => chunk.Kind == ReaderInputKind.Markdown && chunk.Text?.Contains("Safe", StringComparison.Ordinal) == true);
        }

        options.MaxEntryCount = 1;
        using var rejected = new MemoryStream(outer, writable: false);
        Assert.Throws<OfficeLimitExceededException>(() =>
            ArchiveReaderAdapter.Read(rejected, "outer.zip", readerOptions: null, zipOptions: null, readerArchiveOptions: options).ToArray());
    }

    [Fact]
    public void ZipTraversal_RespectsCompressionRatioLimit() {
        var zipPath = Path.Combine(Path.GetTempPath(), "officeimo-zip-" + Guid.NewGuid().ToString("N") + ".zip");
        try {
            using (var fs = new FileStream(zipPath, FileMode.Create, FileAccess.ReadWrite, FileShare.None))
            using (var archive = new ZipArchive(fs, ZipArchiveMode.Create, leaveOpen: false)) {
                WriteTextEntry(archive, "bomb.txt", new string('A', 25_000));
            }

            using ArchiveReader inspection = ArchiveReader.Open(zipPath);
            ArchiveTraversalResult result = inspection.Traverse(new ArchiveTraversalOptions { MaxCompressionRatio = 2 });

            Assert.Empty(result.Entries);
            Assert.Contains(result.Diagnostics, w => w.Message.Contains("MaxCompressionRatio", StringComparison.Ordinal));
        } finally {
            if (File.Exists(zipPath)) File.Delete(zipPath);
        }
    }

    [Fact]
    public void ZipTraversal_LeavesOutCurrentFolderSegmentsAndRejectsParentSegments() {
        var zipPath = Path.Combine(Path.GetTempPath(), "officeimo-zip-" + Guid.NewGuid().ToString("N") + ".zip");
        try {
            using (var fs = new FileStream(zipPath, FileMode.Create, FileAccess.ReadWrite, FileShare.None))
            using (var archive = new ZipArchive(fs, ZipArchiveMode.Create, leaveOpen: false)) {
                WriteTextEntry(archive, "./safe.txt", "safe");
                WriteTextEntry(archive, "safe//double.txt", "safe");
                WriteTextEntry(archive, "safe/.../literal.txt", "safe");
                WriteTextEntry(archive, "safe/./dot.txt", "safe");
                WriteTextEntry(archive, "safe/../parent.txt", "bad");
            }

            using ArchiveReader inspection = ArchiveReader.Open(zipPath);
            ArchiveTraversalResult result = inspection.Traverse();

            Assert.Equal(
                new[] { "safe.txt", "safe/.../literal.txt", "safe/dot.txt", "safe//double.txt" },
                result.Entries.Select(entry => entry.Path));
            Assert.Contains("path traversal", Assert.Single(result.Diagnostics).Message, StringComparison.OrdinalIgnoreCase);
        } finally {
            if (File.Exists(zipPath)) File.Delete(zipPath);
        }
    }

    [Fact]
    public void DocumentReaderZip_ReadsNestedZipAndEmitsWarnings() {
        var zipPath = Path.Combine(Path.GetTempPath(), "officeimo-reader-zip-" + Guid.NewGuid().ToString("N") + ".zip");
        try {
            var nestedZipBytes = BuildNestedZipBytes();

            using (var fs = new FileStream(zipPath, FileMode.Create, FileAccess.ReadWrite, FileShare.None))
            using (var archive = new ZipArchive(fs, ZipArchiveMode.Create, leaveOpen: false)) {
                WriteTextEntry(archive, "docs/readme.md", "# Top\n\nHello from top");
                WriteBytesEntry(archive, "nested/archive.zip", nestedZipBytes);
                WriteTextEntry(archive, "big.txt", new string('x', 2048));
            }

            OfficeDocumentReader reader = CreateMarkdownZipReader(
                new ArchiveTraversalOptions { DeterministicOrder = true },
                new ReaderArchiveOptions { ReadNestedArchives = true, MaxNestedDepth = 2 });
            var chunks = reader.Enumerate(zipPath,
                new ReaderOptions { MaxInputBytes = 512, MaxChars = 8_000 }).ToList();

            Assert.NotEmpty(chunks);
            Assert.Contains(chunks, c =>
                c.Kind == ReaderInputKind.Markdown &&
                (c.Location.Path?.Contains("docs/readme.md", StringComparison.OrdinalIgnoreCase) ?? false));

            Assert.Contains(chunks, c =>
                c.Kind == ReaderInputKind.Markdown &&
                (c.Location.Path?.Contains("nested/archive.zip::nested.md", StringComparison.OrdinalIgnoreCase) ?? false));

            Assert.Contains(chunks, c =>
                c.Kind == ReaderInputKind.Zip &&
                (c.Warnings?.Any(w => w.Contains("MaxInputBytes", StringComparison.OrdinalIgnoreCase)) ?? false));
        } finally {
            if (File.Exists(zipPath)) File.Delete(zipPath);
        }
    }

    [Fact]
    public void DocumentReaderZip_ReadsFromNonSeekableStream() {
        var zipBytes = BuildSimpleZipBytes();
        using var stream = new NonSeekableReadStream(zipBytes);

        OfficeDocumentReader reader = CreateMarkdownZipReader(
            new ArchiveTraversalOptions { DeterministicOrder = true });
        var chunks = reader.Enumerate(stream, "nonseekable.zip",
            new ReaderOptions { MaxChars = 8_000 }).ToList();

        Assert.NotEmpty(chunks);
        Assert.Contains(chunks, c =>
            c.Kind == ReaderInputKind.Markdown &&
                (c.Location.Path?.Contains("nonseekable.zip::docs/readme.md", StringComparison.OrdinalIgnoreCase) ?? false) &&
                (c.Text?.Contains("From non-seekable stream.", StringComparison.Ordinal) ?? false));
    }

    [Fact]
    public void DocumentReaderZip_ReadsFromNonSeekableStream_EnforcesMaxInputBytes() {
        var zipBytes = BuildSimpleZipBytes();
        using var stream = new NonSeekableReadStream(zipBytes);

        var ex = Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => ArchiveReaderAdapter.Read(
            stream,
            sourceName: "nonseekable.zip",
            readerOptions: new ReaderOptions { MaxInputBytes = 16, MaxChars = 8_000 },
            zipOptions: new ArchiveTraversalOptions { DeterministicOrder = true }).ToList());

        Assert.Contains("Input exceeds MaxInputBytes", ex.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void ArchiveMembersWithoutExtensionsAreRecognizedByContent() {
        using var source = new MemoryStream();
        using (var archive = new ZipArchive(source, ZipArchiveMode.Create, leaveOpen: true)) {
            WriteTextEntry(archive, "notes", "# Archived handover\n\nCheck the isolation relay.");
            WriteTextEntry(archive, "readme.md", "# Known member");
            WriteTextEntry(archive, "report", "{\"count\":3}");
        }

        OfficeDocumentReader reader = CreateMarkdownZipReader();
        source.Position = 0;
        ReaderChunk[] enumerated = reader.Enumerate(source, "handover.zip").ToArray();
        Assert.Equal(new[] { "handover.zip::notes", "handover.zip::readme.md" }, enumerated.Where(chunk => chunk.Warnings == null).Select(chunk => chunk.Location.Path));
        // A read of chunks has no diagnostics, so its last chunk names what was left out.
        Assert.Contains("handover.zip::report", Assert.Single(enumerated[enumerated.Length - 1].Warnings!));

        source.Position = 0;
        OfficeDocumentReadResult byName = reader.ReadDocument(source, "handover.zip");
        Assert.Contains("Check the isolation relay.", byName.Markdown ?? string.Empty, StringComparison.Ordinal);
        Assert.Contains("Known member", byName.Markdown ?? string.Empty, StringComparison.Ordinal);
        Assert.DoesNotContain("unsupported", byName.Markdown ?? string.Empty, StringComparison.OrdinalIgnoreCase);
        Assert.Single(byName.Diagnostics, diagnostic => diagnostic.Code == "unsupported-content" &&
            diagnostic.Location?.Path == "handover.zip::report");

        source.Position = 0;
        OfficeDocumentReadResult byContent = reader.ReadDocument(source, "handover.zip",
            new ReaderOptions { DetectionMode = ReaderDetectionMode.PreferContent });
        OfficeDocumentNestedResult nested = Assert.Single(byContent.NestedDocuments, item => item.Path == "handover.zip::notes");
        Assert.Equal(ReaderInputKind.Markdown, nested.Document.Kind);
        Assert.Contains("Check the isolation relay.", nested.Document.Markdown ?? string.Empty, StringComparison.Ordinal);
        Assert.Contains("Known member", byContent.Markdown ?? string.Empty, StringComparison.Ordinal);
        Assert.DoesNotContain(byContent.Diagnostics, diagnostic => diagnostic.Code == "unsupported-content" &&
            diagnostic.Location?.Path == "handover.zip::notes");
        Assert.Single(byContent.Diagnostics, diagnostic => diagnostic.Code == "unsupported-content" &&
            diagnostic.Location?.Path == "handover.zip::report");
        Assert.DoesNotContain(byContent.Chunks, chunk => chunk.Location.Path == "handover.zip::report");
    }

    [Fact]
    public void SkippedArchiveMemberDiagnosticsPreserveNestedPathsAndWarningLimit() {
        using var inner = new MemoryStream();
        using (var archive = new ZipArchive(inner, ZipArchiveMode.Create, leaveOpen: true)) {
            WriteTextEntry(archive, "a.bin", "unselected metadata A");
            WriteTextEntry(archive, "b.bin", "unselected metadata B");
            WriteTextEntry(archive, "c.bin", "unselected metadata C");
            WriteTextEntry(archive, "note.md", "# Nested document");
        }

        using var outer = new MemoryStream();
        using (var archive = new ZipArchive(outer, ZipArchiveMode.Create, leaveOpen: true)) {
            WriteBytesEntry(archive, "inner.zip", inner.ToArray());
        }
        outer.Position = 0;
        OfficeDocumentReader reader = CreateMarkdownZipReader(new ArchiveTraversalOptions { MaxDiagnostics = 2 });

        OfficeDocumentReadResult document = reader.ReadDocument(outer, "outer.zip");

        Assert.Equal("outer.zip::inner.zip::note.md", Assert.Single(document.Chunks).Location.Path);
        OfficeDocumentDiagnostic skipped = Assert.Single(document.Diagnostics, item => item.Code == "unsupported-content");
        Assert.Equal("outer.zip::inner.zip::a.bin", skipped.Location?.Path);
        OfficeDocumentDiagnostic overflow = Assert.Single(document.Diagnostics, item => item.Code == "archive-content-omitted");
        Assert.Contains("MaxDiagnostics (2)", overflow.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void DocumentReaderZip_UsesVirtualPathForSourceIdentity() {
        var zipBytes = BuildSimpleZipBytes();

        using var first = new MemoryStream(zipBytes, writable: false);
        using var second = new MemoryStream(zipBytes, writable: false);
        OfficeDocumentReader reader = CreateMarkdownZipReader(
            new ArchiveTraversalOptions { DeterministicOrder = true });

        var firstChunk = reader.Enumerate(first, "first.zip",
            new ReaderOptions { MaxChars = 8_000, ComputeHashes = true })
            .Single(c => c.Kind == ReaderInputKind.Markdown);

        var secondChunk = reader.Enumerate(second, "second.zip",
            new ReaderOptions { MaxChars = 8_000, ComputeHashes = true })
            .Single(c => c.Kind == ReaderInputKind.Markdown);

        Assert.Contains("first.zip::docs/readme.md", firstChunk.Location.Path ?? string.Empty, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("second.zip::docs/readme.md", secondChunk.Location.Path ?? string.Empty, StringComparison.OrdinalIgnoreCase);
        Assert.False(string.IsNullOrWhiteSpace(firstChunk.SourceHash));
        Assert.False(string.IsNullOrWhiteSpace(secondChunk.SourceHash));
        Assert.True(firstChunk.TokenEstimate.HasValue && firstChunk.TokenEstimate.Value >= 1);
        Assert.True(secondChunk.TokenEstimate.HasValue && secondChunk.TokenEstimate.Value >= 1);
        Assert.NotEqual(firstChunk.SourceId, secondChunk.SourceId);
        Assert.NotEqual(firstChunk.ChunkHash, secondChunk.ChunkHash);
        Assert.Equal(firstChunk.SourceHash, secondChunk.SourceHash);
    }

    [Fact]
    public void ZipReader_PassesTheZipPasswordToEncryptedMembers() {
        byte[] zipBytes = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "ZipEncryption", "aes256-7zip.zip"));

        ReaderChunk[] locked = ArchiveReaderAdapter.Read(new MemoryStream(zipBytes, writable: false), "locked.zip").ToArray();
        ReaderChunk[] opened = ArchiveReaderAdapter.Read(new MemoryStream(zipBytes, writable: false), "opened.zip",
            readerOptions: null, zipOptions: null, readerArchiveOptions: new ReaderArchiveOptions { Password = "correct horse" }).ToArray();

        static bool Warns(ReaderChunk chunk, string text) => chunk.Warnings?.Any(warning => warning.Contains(text, StringComparison.Ordinal)) == true;
        ReaderChunk lockedText = Assert.Single(locked, chunk => chunk.Location.Path == "locked.zip::text.txt");
        Assert.True(Warns(lockedText, "supply Password"));
        // With the password the member decrypts and reaches the content readers; plain text has no reader here, so it
        // is skipped as unparsed rather than as unreadable.
        ReaderChunk openedText = Assert.Single(opened, chunk => chunk.Location.Path == "opened.zip::text.txt");
        Assert.False(Warns(openedText, "supply Password"));
        Assert.False(Warns(openedText, "read error"));
    }

    [Fact]
    public void LegacySolidRarReaderDecodesSharedPrefixOnce() {
        const long decodedBytes = 5_266;
        const string archiveName = "reader-solid-markdown.rar";
        var budget = new ArchiveOperationBudget(new ArchiveOperationLimits { MaxExpandedBytes = decodedBytes });
        var reader = CreateMarkdownZipReader(new ArchiveTraversalOptions {
            DeterministicOrder = true,
            MaxExpandedBytes = decodedBytes
        }, new ReaderArchiveOptions { OperationBudget = budget });
        using var source = File.OpenRead(Path.Combine(AppContext.BaseDirectory, "Fixtures", "LegacyRarSolid", archiveName));

        ReaderChunk[] chunks = reader.Enumerate(source, archiveName, new ReaderOptions {
            MaxChars = 8_000,
            ResourceLimits = new ReaderResourceLimits { MaxNestedInputBytes = decodedBytes, MaxNestedDocuments = 3 }
        }).ToArray();

        Assert.Collection(chunks,
            chunk => AssertDocument(chunk, "A-FIRST.md", "First solid text document."),
            chunk => AssertDocument(chunk, "B-NEXT.md", "Second solid text document."),
            chunk => AssertDocument(chunk, "C-LAST.md", "Third solid text document."));
        Assert.Equal(decodedBytes, budget.Usage.ExpandedBytes);

        static void AssertDocument(ReaderChunk chunk, string name, string expectedText) {
            Assert.Equal(ReaderInputKind.Markdown, chunk.Kind);
            Assert.Equal(archiveName + "::" + name, chunk.Location.Path);
            Assert.Contains(expectedText, chunk.Text ?? string.Empty, StringComparison.Ordinal);
        }
    }

    [Fact]
    public void DocumentReaderZip_WarningChunks_UseVirtualPathForSourceIdentity() {
        var zipBytes = BuildZipWithLargeEntryBytes();

        using var first = new MemoryStream(zipBytes, writable: false);
        using var second = new MemoryStream(zipBytes, writable: false);

        var firstWarning = ArchiveReaderAdapter.Read(
            first,
            sourceName: "first.zip",
            readerOptions: new ReaderOptions { MaxInputBytes = 512, MaxChars = 8_000, ComputeHashes = true },
            zipOptions: new ArchiveTraversalOptions { DeterministicOrder = true })
            .Single(c => c.Kind == ReaderInputKind.Zip && (c.Warnings?.Count ?? 0) > 0);

        var secondWarning = ArchiveReaderAdapter.Read(
            second,
            sourceName: "second.zip",
            readerOptions: new ReaderOptions { MaxInputBytes = 512, MaxChars = 8_000, ComputeHashes = true },
            zipOptions: new ArchiveTraversalOptions { DeterministicOrder = true })
            .Single(c => c.Kind == ReaderInputKind.Zip && (c.Warnings?.Count ?? 0) > 0);

        Assert.Contains("first.zip::big.txt", firstWarning.Location.Path ?? string.Empty, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("second.zip::big.txt", secondWarning.Location.Path ?? string.Empty, StringComparison.OrdinalIgnoreCase);
        Assert.NotNull(firstWarning.SourceId);
        Assert.NotNull(secondWarning.SourceId);
        Assert.False(string.IsNullOrWhiteSpace(firstWarning.SourceHash));
        Assert.False(string.IsNullOrWhiteSpace(secondWarning.SourceHash));
        Assert.NotEqual(firstWarning.SourceId, secondWarning.SourceId);
        Assert.NotNull(firstWarning.ChunkHash);
        Assert.NotNull(secondWarning.ChunkHash);
        Assert.True(firstWarning.TokenEstimate.HasValue && firstWarning.TokenEstimate.Value >= 1);
        Assert.True(secondWarning.TokenEstimate.HasValue && secondWarning.TokenEstimate.Value >= 1);
        Assert.NotEqual(firstWarning.ChunkHash, secondWarning.ChunkHash);
        Assert.Equal(2048, firstWarning.SourceLength);
        Assert.Equal(2048, secondWarning.SourceLength);
    }

    [Fact]
    public void DocumentReaderZip_PreservesCaseSensitiveVirtualSourceIdentity() {
        var zipBytes = BuildZipWithCaseDistinctEntries();

        using var stream = new MemoryStream(zipBytes, writable: false);
        OfficeDocumentReader reader = CreateMarkdownZipReader(
            new ArchiveTraversalOptions { DeterministicOrder = true });

        var chunks = reader.Enumerate(stream, "case-sensitive.zip",
            new ReaderOptions { MaxChars = 8_000, ComputeHashes = true })
            .Where(c => c.Kind == ReaderInputKind.Markdown)
            .ToList();

        var upperChunk = Assert.Single(chunks, c => string.Equals(c.Location.Path, "case-sensitive.zip::Docs/Readme.md", StringComparison.Ordinal));
        var lowerChunk = Assert.Single(chunks, c => string.Equals(c.Location.Path, "case-sensitive.zip::docs/readme.md", StringComparison.Ordinal));

        Assert.NotEqual(upperChunk.SourceId, lowerChunk.SourceId);
        Assert.NotEqual(upperChunk.ChunkHash, lowerChunk.ChunkHash);
        Assert.Equal(upperChunk.SourceHash, lowerChunk.SourceHash);
    }

    [Fact]
    public void DocumentReaderZip_FileReads_CanonicalizeEquivalentArchivePathsForIdentity() {
        var tempDirectory = Path.Combine(Path.GetTempPath(), "officeimo-reader-zip-canonical-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(tempDirectory);
        var zipPath = Path.Combine(tempDirectory, "canonical.zip");

        lock (ReaderCurrentDirectoryLock.Gate) {
            var originalCurrentDirectory = Environment.CurrentDirectory;
            try {
                File.WriteAllBytes(zipPath, BuildSimpleZipBytes());

                Environment.CurrentDirectory = tempDirectory;
                var relativePath = Path.GetFileName(zipPath);
                var fullPath = Path.GetFullPath(relativePath).Replace('\\', '/');
                OfficeDocumentReader reader = CreateMarkdownZipReader(
                    new ArchiveTraversalOptions { DeterministicOrder = true });

                var relativeChunk = reader.Enumerate(relativePath,
                    new ReaderOptions { MaxChars = 8_000, ComputeHashes = true })
                    .Single(c => c.Kind == ReaderInputKind.Markdown);

                var fullChunk = reader.Enumerate(zipPath,
                    new ReaderOptions { MaxChars = 8_000, ComputeHashes = true })
                    .Single(c => c.Kind == ReaderInputKind.Markdown);

                Assert.Equal(fullPath + "::docs/readme.md", relativeChunk.Location.Path);
                Assert.Equal(relativeChunk.Location.Path, fullChunk.Location.Path);
                Assert.Equal(relativeChunk.SourceId, fullChunk.SourceId);
                Assert.Equal(relativeChunk.ChunkHash, fullChunk.ChunkHash);
                Assert.Equal(relativeChunk.SourceHash, fullChunk.SourceHash);
            } finally {
                Environment.CurrentDirectory = originalCurrentDirectory;
                if (File.Exists(zipPath)) File.Delete(zipPath);
                if (Directory.Exists(tempDirectory)) Directory.Delete(tempDirectory, recursive: true);
            }
        }
    }

    [Fact]
    public void IncludeFileSelectsNonZipMembersBeforeTheyCountTowardTheSelectionLimit() {
        using var tar = new MemoryStream();
        TestArchives.Write(ArchiveFormat.Tar, tar, new[] {
            ArchiveWriteEntry.File("alpha.md", Encoding.UTF8.GetBytes("# Alpha")),
            ArchiveWriteEntry.File("zeta.md", Encoding.UTF8.GetBytes("# Zeta"))
        });
        tar.Position = 0;
        OfficeDocumentReader reader = CreateMarkdownZipReader(new ArchiveTraversalOptions {
            DeterministicOrder = true, MaxSelectedEntryCount = 1, IncludeFile = path => path == "zeta.md"
        });

        ReaderChunk[] chunks = reader.Enumerate(tar, "notes.tar").ToArray();

        Assert.Equal("notes.tar::zeta.md", Assert.Single(chunks).Location.Path);
    }

    private static ReaderArchiveOptions? WithTraversal(ReaderArchiveOptions? options, ArchiveTraversalOptions? traversal) {
        if (traversal == null) return options;
        options ??= new ReaderArchiveOptions();
        options.Traversal = traversal;
        return options;
    }

    private static OfficeDocumentReader CreateMarkdownZipReader(
        ArchiveTraversalOptions? zipOptions = null,
        ReaderArchiveOptions? readerArchiveOptions = null) =>
        new OfficeDocumentReaderBuilder()
            .AddMarkdownHandler()
            .AddArchiveHandler(WithTraversal(readerArchiveOptions, zipOptions))
            .Build();

    [Fact]
    public void AnArchiveNamedAsTextIsStillANestedArchive() {
        using var outer = new MemoryStream();
        using (var archive = new ZipArchive(outer, ZipArchiveMode.Create, leaveOpen: true)) WriteBytesEntry(archive, "inner.txt", BuildNestedZipBytes());
        OfficeDocumentReader reader = CreateMarkdownZipReader(readerArchiveOptions: new ReaderArchiveOptions { ReadNestedArchives = false });

        ReaderChunk chunk = Assert.Single(reader.ReadDocument(outer.ToArray(), "outer.zip").Chunks);

        Assert.Contains(chunk.Warnings!, warning => warning.Contains("ReadNestedArchives is disabled"));
    }

    [Fact]
    public void DocumentReaderZip_DisabledNestedZipWarnings_IncludeEntryMetadata() {
        var zipPath = Path.Combine(Path.GetTempPath(), "officeimo-reader-zip-disabled-nested-" + Guid.NewGuid().ToString("N") + ".zip");
        try {
            var nestedZipBytes = BuildNestedZipBytes();

            using (var fs = new FileStream(zipPath, FileMode.Create, FileAccess.ReadWrite, FileShare.None))
            using (var archive = new ZipArchive(fs, ZipArchiveMode.Create, leaveOpen: false)) {
                WriteBytesEntry(archive, "nested/archive.zip", nestedZipBytes);
            }

            var warningChunk = ArchiveReaderAdapter.Read(
                zipPath,
                readerOptions: new ReaderOptions { MaxChars = 8_000, ComputeHashes = true },
                zipOptions: new ArchiveTraversalOptions { DeterministicOrder = true },
                readerArchiveOptions: new ReaderArchiveOptions { ReadNestedArchives = false })
                .Single(c => c.Kind == ReaderInputKind.Zip && (c.Warnings?.Any(w => w.Contains("ReadNestedArchives is disabled", StringComparison.OrdinalIgnoreCase)) ?? false));

            Assert.Contains("nested/archive.zip", warningChunk.Location.Path ?? string.Empty, StringComparison.OrdinalIgnoreCase);
            Assert.NotNull(warningChunk.SourceId);
            Assert.False(string.IsNullOrWhiteSpace(warningChunk.SourceHash));
            Assert.NotNull(warningChunk.ChunkHash);
            Assert.True(warningChunk.TokenEstimate.HasValue && warningChunk.TokenEstimate.Value >= 1);
            Assert.True(warningChunk.SourceLength > 0);
            Assert.NotNull(warningChunk.SourceLastWriteUtc);
        } finally {
            if (File.Exists(zipPath)) File.Delete(zipPath);
        }
    }

    [Fact]
    public void DocumentReaderZip_MaxNestedDepthWarnings_IncludeEntryMetadata() {
        var zipPath = Path.Combine(Path.GetTempPath(), "officeimo-reader-zip-max-depth-" + Guid.NewGuid().ToString("N") + ".zip");
        try {
            var nestedZipBytes = BuildNestedZipBytes();

            using (var fs = new FileStream(zipPath, FileMode.Create, FileAccess.ReadWrite, FileShare.None))
            using (var archive = new ZipArchive(fs, ZipArchiveMode.Create, leaveOpen: false)) {
                WriteBytesEntry(archive, "nested/archive.zip", nestedZipBytes);
            }

            var warningChunk = ArchiveReaderAdapter.Read(
                zipPath,
                readerOptions: new ReaderOptions { MaxChars = 8_000, ComputeHashes = true },
                zipOptions: new ArchiveTraversalOptions { DeterministicOrder = true },
                readerArchiveOptions: new ReaderArchiveOptions { ReadNestedArchives = true, MaxNestedDepth = 0 })
                .Single(c => c.Kind == ReaderInputKind.Zip && (c.Warnings?.Any(w => w.Contains("MaxNestedDepth", StringComparison.OrdinalIgnoreCase)) ?? false));

            Assert.Contains("nested/archive.zip", warningChunk.Location.Path ?? string.Empty, StringComparison.OrdinalIgnoreCase);
            Assert.NotNull(warningChunk.SourceId);
            Assert.False(string.IsNullOrWhiteSpace(warningChunk.SourceHash));
            Assert.NotNull(warningChunk.ChunkHash);
            Assert.True(warningChunk.TokenEstimate.HasValue && warningChunk.TokenEstimate.Value >= 1);
            Assert.True(warningChunk.SourceLength > 0);
            Assert.NotNull(warningChunk.SourceLastWriteUtc);
        } finally {
            if (File.Exists(zipPath)) File.Delete(zipPath);
        }
    }

    private static byte[] BuildNestedZipBytes() {
        using var ms = new MemoryStream();
        using (var nestedArchive = new ZipArchive(ms, ZipArchiveMode.Create, leaveOpen: true)) {
            WriteTextEntry(nestedArchive, "nested.md", "# Nested\n\nBody");
        }

        return ms.ToArray();
    }

    private static byte[] BuildSimpleZipBytes() {
        using var ms = new MemoryStream();
        using (var archive = new ZipArchive(ms, ZipArchiveMode.Create, leaveOpen: true)) {
            WriteTextEntry(archive, "docs/readme.md", "# Stream\n\nFrom non-seekable stream.");
        }

        return ms.ToArray();
    }

    private static byte[] BuildZipWithLargeEntryBytes() {
        using var ms = new MemoryStream();
        using (var archive = new ZipArchive(ms, ZipArchiveMode.Create, leaveOpen: true)) {
            WriteTextEntry(archive, "big.txt", new string('x', 2048));
        }

        return ms.ToArray();
    }

    private static byte[] BuildZipWithCaseDistinctEntries() {
        using var ms = new MemoryStream();
        using (var archive = new ZipArchive(ms, ZipArchiveMode.Create, leaveOpen: true)) {
            const string content = "# Shared\n\nCase-sensitive entry content.";
            WriteTextEntry(archive, "Docs/Readme.md", content);
            WriteTextEntry(archive, "docs/readme.md", content);
        }

        return ms.ToArray();
    }

    private static void WriteTextEntry(ZipArchive archive, string entryPath, string content) {
        var entry = archive.CreateEntry(entryPath, CompressionLevel.Optimal);
        using var stream = entry.Open();
        using var writer = new StreamWriter(stream, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false), 4096, leaveOpen: false);
        writer.Write(content);
    }

    private static void WriteBytesEntry(ZipArchive archive, string entryPath, byte[] bytes) {
        var entry = archive.CreateEntry(entryPath, CompressionLevel.Optimal);
        using var stream = entry.Open();
        stream.Write(bytes, 0, bytes.Length);
    }

    private sealed class SwitchAfterFullReadStream : MemoryStream {
        private readonly byte[] _replacement;

        internal SwitchAfterFullReadStream(byte[] initial, byte[] replacement)
            : base(Math.Max(initial.Length, replacement.Length)) {
            _replacement = replacement;
            base.Write(initial, 0, initial.Length);
            base.Position = 0;
        }

        internal bool Switched { get; private set; }

        public override int Read(byte[] buffer, int offset, int count) {
            int read = base.Read(buffer, offset, count);
            if (!Switched && read > 0 && base.Position == base.Length) {
                base.Position = 0;
                base.SetLength(0);
                base.Write(_replacement, 0, _replacement.Length);
                base.Position = base.Length;
                Switched = true;
            }
            return read;
        }
    }
}
