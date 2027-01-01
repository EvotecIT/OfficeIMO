using System.IO.Compression;
using OfficeIMO.Reader;
using OfficeIMO.Reader.Archives;

namespace OfficeIMO.Archives.Tests;

public sealed class ArchiveReaderFormatTests {
    [Fact]
    public void SevenZipMembersReachDocumentHandlers() {
        ReaderChunk[] chunks = Read(SevenZip("solid-lzma2.7z"), "notes.7z");
        Assert.Contains(chunks, chunk => chunk.Location.Path == "notes.7z::notes/café.txt" && chunk.Text.Contains("Harbour lights, chapter two."));
        Assert.Contains(chunks, chunk => chunk.Location.Path == "notes.7z::notes/second.txt" && chunk.Text.Contains("Harbour lights, chapter ten."));
        Assert.DoesNotContain(chunks, chunk => chunk.Kind == ReaderInputKind.Zip);
    }

    [Theory]
    [InlineData("mixed-lzma2.7z", 1, 274000)]
    [InlineData("solid-lzma2.7z", 6, 2765504)]
    public void SevenZipWorkIsChargedOnceToTheSharedBudget(string fixture, int entries, long selected) {
        // The member of the first archive has no known extension, so its content is read to recognize it.
        byte[] archive = SevenZip(fixture);
        var budget = new ArchiveOperationBudget();
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddPlainTextHandlers()
            .AddArchiveHandler(options: new ReaderArchiveOptions { OperationBudget = budget }).Build();
        _ = reader.Enumerate(new MemoryStream(archive), fixture, new ReaderOptions { ComputeHashes = false }).ToArray();
        Assert.Equal(archive.Length, budget.Usage.InputBytes);
        Assert.Equal(entries, budget.Usage.EntryCount);
        Assert.Equal(selected, budget.Usage.SelectedBytes);
    }

    [Theory]
    [InlineData(false, "z.txt")]
    [InlineData(true, "a.txt")]
    public void TarReaderAppliesPathDepthAndEntryCountBeforeEmittingInTheRequestedOrder(bool deterministic, string expected) {
        byte[] data = Encoding.UTF8.GetBytes("archive document");
        byte[] archive = TarArchiveTests.Write(new[] {
            ArchiveWriteEntry.File("a/deep.txt", data), ArchiveWriteEntry.File("z.txt", data), ArchiveWriteEntry.File("a.txt", data)
        });
        ReaderChunk[] chunks = ReadWith(new ArchiveTraversalOptions {
            MaxPathDepth = 1, MaxSelectedEntryCount = 1, DeterministicOrder = deterministic
        }, archive, "documents.tar");

        Assert.Contains(chunks, chunk => chunk.Text.Contains("MaxPathDepth (1)") && chunk.Location.Path == "documents.tar::a/deep.txt");
        Assert.Contains(chunks, chunk => chunk.Text.Contains("MaxSelectedEntryCount (1)"));
        ReaderChunk document = Assert.Single(chunks, chunk => chunk.Text.Contains("archive document"));
        Assert.Equal("documents.tar::" + expected, document.Location.Path);
    }

    [Fact]
    public void TarReaderDoesNotChargeUnselectedFilesToTheEmittedBytesLimit() {
        byte[] archive = TarArchiveTests.Write(new[] {
            ArchiveWriteEntry.File("unrecognized.bin", new byte[2048]),
            ArchiveWriteEntry.File("note.txt", Encoding.UTF8.GetBytes("within the selected-output limit"))
        });
        var limits = new ArchiveTraversalOptions { MaxExpandedBytes = 64 };
        var result = Assert.Single(ReadWith(limits, archive, "documents.tar"), chunk => chunk.Warnings == null);
        Assert.Contains("within the selected-output limit", result.Text);

        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddPlainTextHandlers()
            .AddArchiveHandler(new ReaderArchiveOptions { Traversal = limits }).Build();
        OfficeDocumentReadResult document = reader.ReadDocument(archive, "documents.tar");
        Assert.Equal(result.Text, Assert.Single(document.Chunks).Text);
        Assert.Contains(document.Diagnostics, diagnostic => diagnostic.Code == "unsupported-content" &&
            diagnostic.Location?.Path == "documents.tar::unrecognized.bin");
    }

    [Theory]
    [InlineData(1, long.MaxValue, false)]
    [InlineData(2, long.MaxValue, true)]
    // What a document needs is not known before it is read, so a lower limit is left to the documents.
    [InlineData(2, 100, false)]
    public void MembersWithUnknownNamesOnlyUseWhatTheDocumentsLeaveOfALimit(int entries, long selectedBytes, bool readsBoth) {
        byte[] archive = TarArchiveTests.Write(new[] {
            ArchiveWriteEntry.File("README", Encoding.UTF8.GetBytes("unnamed")),
            ArchiveWriteEntry.File("note.txt", Encoding.UTF8.GetBytes("named document"))
        });
        ReaderChunk[] chunks = ReadWith(new ArchiveTraversalOptions { MaxSelectedEntryCount = entries }, archive, "documents.tar",
            options: new ReaderArchiveOptions {
                OperationBudget = new ArchiveOperationBudget(new ArchiveOperationLimits { MaxSelectedBytes = selectedBytes })
            });

        Assert.Contains(chunks, chunk => chunk.Text == "named document");
        Assert.Equal(readsBoth, chunks.Any(chunk => chunk.Text == "unnamed"));
    }

    [Theory]
    [InlineData(false, "named document")]
    [InlineData(true, "named document", "second")]
    public void MembersWithUnknownNamesShareOneNameAndTheFilter(bool filtered, params string[] expected) {
        // Two members are called A. Both count, and a member that the filter leaves out does not.
        using var archive = new MemoryStream();
        using (var zip = new System.IO.Compression.ZipArchive(archive, System.IO.Compression.ZipArchiveMode.Create, leaveOpen: true)) {
            foreach ((string name, string text) in new[] { ("A", "one"), ("A", "two"), ("README", "second"), ("z.txt", "named document") }) {
                if (name == "README" && !filtered) continue;
                using var writer = new StreamWriter(zip.CreateEntry(name).Open());
                writer.Write(text);
            }
        }
        var asked = new List<string>();
        ReaderChunk[] chunks = ReadWith(new ArchiveTraversalOptions {
            MaxSelectedEntryCount = 2, IncludeFile = name => { asked.Add(name); return !filtered || name != "A"; }
        }, archive.ToArray(), "documents.zip");

        Assert.Equal(expected, chunks.Where(chunk => chunk.Warnings == null).Select(chunk => chunk.Text).OrderBy(text => text, StringComparer.Ordinal));
        Assert.Equal(filtered ? 1 : 0, asked.Count(static name => name == "README"));
    }

    [Fact]
    public void DocumentsThatTheFilterLeavesOutTakeNoPlaceFromMembersWithUnknownNames() {
        byte[] archive = TarArchiveTests.Write(new[] {
            ArchiveWriteEntry.File("README", Encoding.UTF8.GetBytes("unnamed")),
            ArchiveWriteEntry.File("z.txt", Encoding.UTF8.GetBytes("named document"))
        });
        var asked = new List<string>();

        ReaderChunk[] chunks = ReadWith(new ArchiveTraversalOptions {
            MaxSelectedEntryCount = 1, IncludeFile = name => { asked.Add(name); return name != "z.txt"; }
        }, archive, "documents.tar");

        Assert.Equal("unnamed", Assert.Single(chunks, static chunk => chunk.Warnings == null).Text);
        Assert.Equal(new[] { "README", "z.txt" }, asked.OrderBy(static name => name, StringComparer.Ordinal));
    }

    [Fact]
    public void AMemberWithAnUnknownNameTakesNoChunksFromTheDocuments() {
        byte[] archive = TarArchiveTests.Write(new[] {
            ArchiveWriteEntry.File("README", Encoding.UTF8.GetBytes("unnamed")),
            ArchiveWriteEntry.File("z.txt", Encoding.UTF8.GetBytes("named document"))
        });
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddPlainTextHandlers().AddArchiveHandler().Build();

        OfficeDocumentReadResult result = reader.ReadDocument(archive, "documents.tar", new ReaderOptions { ResourceLimits = new ReaderResourceLimits { MaxChunks = 2 } });

        Assert.Equal("named document", Assert.Single(result.Chunks).Text);
        Assert.Contains(result.Diagnostics, static item => item.Location?.Path == "documents.tar::README");
        // The notice about README takes no chunk from the documents either.
        ReaderChunk[] chunks = reader.Enumerate(archive, "documents.tar", new ReaderOptions { ResourceLimits = new ReaderResourceLimits { MaxChunks = 2 } }).ToArray();
        Assert.Equal("named document", Assert.Single(chunks).Text);
    }

    [Fact]
    public void TheNoticeAboutSkippedMembersStaysWhereItJustFits() {
        byte[] archive = TarArchiveTests.Write(new[] { ArchiveWriteEntry.File("README", Encoding.UTF8.GetBytes("unnamed")) });
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddPlainTextHandlers().AddArchiveHandler().Build();
        ReaderChunk[] Read(int characters) => reader.Enumerate(archive, "documents.tar",
            new ReaderOptions { ResourceLimits = new ReaderResourceLimits { MaxChunkCharacters = characters } }).ToArray();
        string notice = Assert.Single(Read(1000)).Text;

        Assert.Equal(notice, Assert.Single(Read(notice.Length)).Text);
        Assert.Empty(Read(notice.Length - 1));
    }

    [Fact]
    public void AMemberWithAnUnknownNameIsNotOpenedDeeperThanTheLimit() {
        byte[] inner = TarArchiveTests.Write(new[] { ArchiveWriteEntry.File("b.txt", Encoding.UTF8.GetBytes("inner")) });
        byte[] archive = TarArchiveTests.Write(new[] { ArchiveWriteEntry.File("A", inner), ArchiveWriteEntry.File("z.txt", Encoding.UTF8.GetBytes("named document")) });
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddPlainTextHandlers().AddArchiveHandler().Build();

        OfficeDocumentReadResult result = reader.ReadDocument(archive, "documents.tar", new ReaderOptions { ResourceLimits = new ReaderResourceLimits { MaxNestedDepth = 1 } });

        Assert.Equal("named document", Assert.Single(result.Chunks).Text);
    }

    [Fact]
    public void TarReaderReservesTheSharedSelectionBeforeTheFirstChunk() {
        byte[] text = Encoding.UTF8.GetBytes("selected document");
        byte[] archive = TarArchiveTests.Write(new[] {
            ArchiveWriteEntry.File("first.txt", text), ArchiveWriteEntry.File("second.txt", text)
        });
        var budget = new ArchiveOperationBudget(new ArchiveOperationLimits { MaxSelectedBytes = text.Length });
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddPlainTextHandlers()
            .AddArchiveHandler(options: new ReaderArchiveOptions { OperationBudget = budget }).Build();
        using var input = new MemoryStream(archive);
        using var chunks = reader.Enumerate(input, "documents.tar", new ReaderOptions { ComputeHashes = false }).GetEnumerator();

        var error = Assert.Throws<OfficeLimitExceededException>(() => chunks.MoveNext());
        Assert.Equal("Operation.MaxSelectedBytes", error.LimitName);
        Assert.Equal(0, budget.Usage.SelectedBytes);
        Assert.Equal(0, budget.Usage.ExpandedBytes);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void TarReaderChargesAdmittedMembersOnceAndSkipsDisabledNestedArchives(bool compressed) {
        byte[] text = Encoding.UTF8.GetBytes("selected document");
        byte[] archive = TarArchiveTests.Write(new[] {
            ArchiveWriteEntry.File("first.txt", text), ArchiveWriteEntry.File("ignored.zip", new byte[256]),
            ArchiveWriteEntry.File("second.txt", text)
        }, new TarArchiveWriterOptions { Compression = compressed ? ArchiveCompression.GZip : ArchiveCompression.Stored });
        long selected = 2L * text.Length;
        var budget = new ArchiveOperationBudget(new ArchiveOperationLimits { MaxSelectedBytes = selected });
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddPlainTextHandlers()
            .AddArchiveHandler(
                new ReaderArchiveOptions { OperationBudget = budget, ReadNestedArchives = false }).Build();
        using var input = new MemoryStream(archive);

        ReaderChunk[] chunks = reader.Enumerate(input, compressed ? "documents.tar.gz" : "documents.tar",
            new ReaderOptions { ComputeHashes = false }).ToArray();
        Assert.Equal(2, chunks.Count(chunk => chunk.Text.Contains("selected document")));
        Assert.Contains(chunks, chunk => chunk.Text.Contains("ReadNestedArchives is disabled"));
        Assert.Equal(selected, budget.Usage.SelectedBytes);
        if (!compressed) Assert.Equal(selected, budget.Usage.ExpandedBytes);
    }

    [Fact]
    public void NestedTarOverItsOwnSelectionLimitLeavesOuterSiblingsReadable() {
        byte[] contents = Encoding.UTF8.GetBytes(new string('b', 3072));
        byte[] nested = TarArchiveTests.Write(new[] {
            ArchiveWriteEntry.File("a.txt", contents), ArchiveWriteEntry.File("b.txt", contents)
        }, new TarArchiveWriterOptions { Compression = ArchiveCompression.GZip });
        Assert.True(nested.Length < 4096);
        ReaderChunk[] result = ReadWith(new ArchiveTraversalOptions { MaxExpandedBytes = 4096 },
            Zip(("inner.tar.gz", nested), ("outer.txt", Encoding.UTF8.GetBytes("outer sibling"))), "bundle.zip");

        Assert.Contains(result, chunk => chunk.Location.Path == "bundle.zip::inner.tar.gz" && chunk.Text.Contains("Skipped nested archive"));
        Assert.Contains(result, chunk => chunk.Location.Path == "bundle.zip::outer.txt" && chunk.Text.Contains("outer sibling"));
        Assert.DoesNotContain(result, chunk => chunk.Location.Path?.Contains("inner.tar.gz::") == true);
    }

    [Fact]
    public void CabinetMembersReachDocumentHandlers() {
        byte[] cabinet = ArchiveFixtures.StoredCab(("docs\\readme.txt", Encoding.UTF8.GetBytes("hello from a cabinet")));
        ReaderChunk chunk = Assert.Single(Read(cabinet, "policy.cab"));
        Assert.Equal("policy.cab::docs/readme.txt", chunk.Location.Path);
        Assert.Contains("hello from a cabinet", chunk.Text);
    }

    [Fact]
    public void CabinetFoldersAreDecodedOnceForAllTheirDocuments() {
        byte[] text = Encoding.UTF8.GetBytes(new string('a', 4000));
        byte[] cabinet = ArchiveFixtures.StoredCab(("one.txt", text), ("two.txt", text), ("three.txt", text));
        var budget = new ArchiveOperationBudget();
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddPlainTextHandlers()
            .AddArchiveHandler(options: new ReaderArchiveOptions { OperationBudget = budget }).Build();
        ReaderChunk[] chunks = reader.Enumerate(new MemoryStream(cabinet), "three.cab", new ReaderOptions { ComputeHashes = false }).ToArray();
        Assert.Equal(3, chunks.Select(chunk => chunk.Location.Path).Distinct().Count());
        // One pass over the 12,000-byte folder, not one per member.
        Assert.Equal(3L * text.Length, budget.Usage.ExpandedBytes);
    }

    [Fact]
    public void CabinetMembersRespectTheTraversalExpansionLimits() {
        byte[] cabinet = ArchiveFixtures.StoredCab(("big.txt", Encoding.UTF8.GetBytes(new string('b', 2048))), ("small.txt", Encoding.UTF8.GetBytes("small")));
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddPlainTextHandlers()
            .AddArchiveHandler(new ReaderArchiveOptions { Traversal = new ArchiveTraversalOptions { MaxEntryBytes = 1024 } }).Build();
        ReaderChunk[] chunks = reader.Enumerate(new MemoryStream(cabinet), "big.cab").ToArray();
        Assert.Contains(chunks, chunk => chunk.Text == "small");
        Assert.DoesNotContain(chunks, chunk => chunk.Text?.Contains("bbb") == true);

        reader = new OfficeDocumentReaderBuilder().AddPlainTextHandlers()
            .AddArchiveHandler(new ReaderArchiveOptions { Traversal = new ArchiveTraversalOptions { MaxExpandedBytes = 1024 } }).Build();
        Assert.Throws<OfficeLimitExceededException>(() => reader.Enumerate(new MemoryStream(cabinet), "big.cab").ToArray());
    }

    [Fact]
    public void AZipMemberWithAnUndeclaredNameIsReadWithAWarning() {
        byte[] zip = ArchiveZipInspectionTests.Zip(("a.txt", "kept"), ("b.txt", "read"));
        zip[30] = zip[ArchiveZipInspectionTests.Central(zip) + 46] = 0xa3; // "Ł" in code page 1250, not valid UTF-8
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddPlainTextHandlers().AddArchiveHandler().Build();
        ReaderChunk[] chunks = reader.Enumerate(new MemoryStream(zip), "names.zip").ToArray();
        Assert.Contains(chunks, chunk => chunk.Text == "read");
        Assert.Contains(chunks, chunk => chunk.Text == "kept" && chunk.Location.Path == "names.zip::\u00fa.txt");
        Assert.Contains(chunks, chunk => chunk.Warnings?.Any(warning => warning.Contains("ZipLegacyCodePage")) == true);
    }

    [Fact]
    public void InstallerPackagesNeedTheOptIn() {
        byte[] msi = ArchiveFixtures.MsiFiles(false, false, 1, null, new MsiFixtureFile("readme.txt", "hello from an installer"));
        // Without the opt-in the handler does not claim .msi, so the package never reaches the archive reader.
        Assert.DoesNotContain(Read(msi, "setup.msi"), chunk => chunk.Kind == ReaderInputKind.Zip || (chunk.Location.Path ?? string.Empty).Contains("::"));

        ReaderChunk chunk = Assert.Single(Read(msi, "setup.msi", new ReaderArchiveOptions { ReadInstallerPackages = true }));
        Assert.StartsWith("setup.msi::", chunk.Location.Path);
        Assert.EndsWith("/readme.txt", chunk.Location.Path);
        Assert.Contains("hello from an installer", chunk.Text);
    }

    [Fact]
    public void NestedArchivesOfEveryKindShareOnePath() {
        byte[] outer = Zip(
            ("inner.7z", SevenZip("solid-lzma2.7z")),
            ("inner.cab", ArchiveFixtures.StoredCab(("readme.txt", Encoding.UTF8.GetBytes("cabinet inside zip")))),
            ("inner.tar.xz", TarWrapper("archive.tar.xz")),
            ("setup.msi", ArchiveFixtures.MsiFiles(false, false, 1, null, new MsiFixtureFile("readme.txt", "installer inside zip"))));

        ReaderChunk[] chunks = Read(outer, "outer.zip", new ReaderArchiveOptions { ReadInstallerPackages = true });

        Assert.Contains(chunks, chunk => chunk.Location.Path == "outer.zip::inner.7z::notes/café.txt");
        Assert.Contains(chunks, chunk => chunk.Location.Path == "outer.zip::inner.cab::readme.txt" && chunk.Text.Contains("cabinet inside zip"));
        Assert.Contains(chunks, chunk => chunk.Location.Path == "outer.zip::inner.tar.xz::docs/text.txt");
        Assert.Contains(chunks, chunk => (chunk.Location.Path ?? string.Empty).StartsWith("outer.zip::setup.msi::", StringComparison.Ordinal)
            && chunk.Text.Contains("installer inside zip"));

        // Without the opt-in, a nested installer is not an archive and not a document, so it is passed over.
        Assert.DoesNotContain(Read(outer, "outer.zip"), chunk => (chunk.Location.Path ?? string.Empty).Contains("setup.msi"));
    }

    [Fact]
    public void NestingDepthAndSizeLimitsApplyAcrossKinds() {
        byte[] innerZip = Zip(("deep.txt", Encoding.UTF8.GetBytes("three levels down")));
        byte[] cabinet = ArchiveFixtures.StoredCab(("inner.zip", innerZip));
        byte[] outer = Zip(("middle.cab", cabinet));

        Assert.Contains(Read(outer, "outer.zip", new ReaderArchiveOptions { MaxNestedDepth = 2 }),
            chunk => chunk.Location.Path == "outer.zip::middle.cab::inner.zip::deep.txt");

        ReaderChunk depth = Assert.Single(Read(outer, "outer.zip", new ReaderArchiveOptions { MaxNestedDepth = 1 }));
        Assert.Equal("outer.zip::middle.cab::inner.zip", depth.Location.Path);
        Assert.Contains("MaxNestedDepth (1)", depth.Text);

        ReaderChunk size = Assert.Single(Read(outer, "outer.zip", new ReaderArchiveOptions { MaxNestedArchiveBytes = 64 }));
        Assert.Equal("outer.zip::middle.cab", size.Location.Path);
        Assert.Contains("MaxNestedArchiveBytes", size.Text);

        ReaderChunk disabled = Assert.Single(Read(outer, "outer.zip", new ReaderArchiveOptions { ReadNestedArchives = false }));
        Assert.Contains("ReadNestedArchives is disabled", disabled.Text);
    }

    [Fact]
    public void DamagedNestedArchivesBecomeWarnings() {
        byte[] damaged = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentSevenZipAes", "hand-next-crc-bad.7z"));
        byte[] outer = Zip(("broken.7z", damaged), ("ok.txt", Encoding.UTF8.GetBytes("still read")));
        ReaderChunk[] chunks = Read(outer, "outer.zip");
        Assert.Contains(chunks, chunk => chunk.Location.Path == "outer.zip::ok.txt" && chunk.Text.Contains("still read"));
        Assert.Contains(chunks, chunk => chunk.Location.Path == "outer.zip::broken.7z" && chunk.Text.Contains("Skipped nested archive"));
    }

    [Fact]
    public void NestedArchivesOverTheirOwnLimitsLeaveTheirSiblings() {
        byte[] outer = Zip(("inner.7z", SevenZip("solid-lzma2.7z")), ("ok.txt", Encoding.UTF8.GetBytes("still read")));
        ReaderChunk[] chunks = ReadWith(null, outer, "outer.zip", options: new ReaderArchiveOptions { MaxEntryCount = 2 });
        Assert.Contains(chunks, chunk => chunk.Location.Path == "outer.zip::inner.7z" && chunk.Text.Contains("Skipped nested archive"));
        Assert.Contains(chunks, chunk => chunk.Location.Path == "outer.zip::ok.txt" && chunk.Text.Contains("still read"));

        // The cumulative budget still ends the whole read.
        Assert.Throws<OfficeLimitExceededException>(() => ReadWith(null, outer, "outer.zip", options: new ReaderArchiveOptions {
            OperationBudget = new ArchiveOperationBudget(new ArchiveOperationLimits { MaxEntryCount = 3 })
        }));
    }

    [Fact]
    public void ArchivesRecognizedByContentKeepTheNestedLimits() {
        byte[] inner = Zip(("deep.txt", Encoding.UTF8.GetBytes("hidden archive")));
        byte[] outer = Zip(("inner.txt", inner));
        var options = new ReaderOptions { ComputeHashes = false, DetectionMode = ReaderDetectionMode.PreferContent };

        Assert.Contains(ReadWith(null, outer, "outer.zip", options), chunk => chunk.Location.Path == "outer.zip::inner.txt::deep.txt");
        ReaderChunk skipped = Assert.Single(ReadWith(null, outer, "outer.zip", options, new ReaderArchiveOptions { MaxNestedDepth = 0 }));
        Assert.Contains("MaxNestedDepth (0)", skipped.Text);
    }

    [Fact]
    public void DamagedCabinetFoldersCostOnlyTheirOwnMembers() {
        byte[] cabinet = TwoFolderCab(damageFirst: true);
        ReaderChunk[] chunks = Read(cabinet, "docs.cab");
        Assert.Contains(chunks, chunk => chunk.Location.Path == "docs.cab::bad.txt" && chunk.Text.Contains("read error"));
        Assert.Contains(chunks, chunk => chunk.Location.Path == "docs.cab::good.txt" && chunk.Text.Contains("readable"));
    }

    [Fact]
    public void DamagedSevenZipDeflateFolderBecomesAWarning() {
        byte[] damaged = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentSevenZipDeflate", "fixed-trailing-zero.7z"));
        // Name the member payload.txt so a text handler wants it.
        SevenZipArchiveTests.RewriteNextHeader(damaged, (bytes, start) => {
            int name = bytes.AsSpan(start).IndexOf(Encoding.Unicode.GetBytes("payload.bin")) + start;
            Encoding.Unicode.GetBytes("txt").CopyTo(bytes, name + 16);
        });
        ReaderChunk chunk = Assert.Single(Read(damaged, "damaged.7z"));
        Assert.Equal("damaged.7z::payload.txt", chunk.Location.Path);
        Assert.Contains("read error", chunk.Text);
    }

    [Fact]
    public void MaxSelectedEntryCountStopsSevenZipAndCabinetTraversal() {
        var options = new ArchiveTraversalOptions { MaxSelectedEntryCount = 1 };
        ReaderChunk[] cabinet = ReadWith(options, TwoFolderCab(damageFirst: false), "docs.cab");
        Assert.Contains(cabinet, chunk => chunk.Location.Path == "docs.cab::bad.txt" && chunk.Text.Contains("damaged"));
        Assert.Contains(cabinet, chunk => chunk.Text.Contains("MaxSelectedEntryCount (1)"));
        Assert.DoesNotContain(cabinet, chunk => chunk.Text.Contains("readable"));

        ReaderChunk[] sevenZip = ReadWith(new ArchiveTraversalOptions { MaxSelectedEntryCount = 2 }, SevenZip("independent-lzma.7z"), "notes.7z");
        Assert.Contains(sevenZip, chunk => chunk.Text.Contains("MaxSelectedEntryCount (2)"));
        Assert.Single(new[] { "notes.7z::notes/café.txt", "notes.7z::notes/second.txt" }, path =>
            sevenZip.Any(chunk => chunk.Location.Path == path && chunk.Text.Contains("Harbour lights")));
    }

    [Fact]
    public void RegisteredExtensionsFollowTheInstallerOption() {
        string[] plain = Extensions(new OfficeDocumentReaderBuilder().AddPlainTextHandlers().AddArchiveHandler().Build());
        Assert.Contains(".7z", plain);
        Assert.Contains(".cab", plain);
        Assert.DoesNotContain(".msi", plain);

        string[] withInstallers = Extensions(new OfficeDocumentReaderBuilder().AddPlainTextHandlers()
            .AddArchiveHandler(options: new ReaderArchiveOptions { ReadInstallerPackages = true }).Build());
        Assert.Contains(".msi", withInstallers);
    }

    private static string[] Extensions(OfficeDocumentReader reader) =>
        reader.Capabilities.Single(capability => capability.Id == OfficeDocumentReaderBuilderArchiveExtensions.HandlerId).Extensions.ToArray();

    private static ReaderChunk[] Read(byte[] bytes, string name, ReaderArchiveOptions? options = null) {
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddPlainTextHandlers()
            .AddArchiveHandler(options: options).Build();
        return reader.Enumerate(new MemoryStream(bytes), name, new ReaderOptions { ComputeHashes = false }).ToArray();
    }

    private static ReaderArchiveOptions? WithTraversal(ReaderArchiveOptions? options, ArchiveTraversalOptions? traversal) {
        if (traversal == null) return options;
        options ??= new ReaderArchiveOptions();
        options.Traversal = traversal;
        return options;
    }

    private static ReaderChunk[] ReadWith(ArchiveTraversalOptions? traversal, byte[] bytes, string name, ReaderOptions? readerOptions = null,
        ReaderArchiveOptions? options = null) =>
        new OfficeDocumentReaderBuilder().AddPlainTextHandlers().AddArchiveHandler(WithTraversal(options, traversal)).Build()
            .Enumerate(new MemoryStream(bytes), name, readerOptions ?? new ReaderOptions { ComputeHashes = false }).ToArray();

    /// <summary>A stored cabinet with bad.txt and good.txt in a folder each; damaging the first gives it a wrong checksum.</summary>
    private static byte[] TwoFolderCab(bool damageFirst) {
        byte[][] payloads = { Encoding.ASCII.GetBytes("damaged folder"), Encoding.ASCII.GetBytes("readable folder") };
        string[] names = { "bad.txt\0", "good.txt\0" };
        int files = 36 + 2 * 8;
        int data = files + names.Sum(name => 16 + name.Length);
        using var memory = new MemoryStream();
        using var writer = new BinaryWriter(memory);
        writer.Write(Encoding.ASCII.GetBytes("MSCF")); writer.Write(0); writer.Write(data + payloads.Sum(payload => 8 + payload.Length)); writer.Write(0);
        writer.Write(files); writer.Write(0); writer.Write((byte)3); writer.Write((byte)1); writer.Write((ushort)2); writer.Write((ushort)2);
        writer.Write((ushort)0); writer.Write(0);
        int offset = data;
        foreach (byte[] payload in payloads) {
            writer.Write(offset); writer.Write((ushort)1); writer.Write((ushort)0);
            offset += 8 + payload.Length;
        }
        for (int index = 0; index < 2; index++) {
            writer.Write(payloads[index].Length); writer.Write(0); writer.Write((ushort)index);
            writer.Write((ushort)0); writer.Write((ushort)0); writer.Write((ushort)0);
            writer.Write(Encoding.ASCII.GetBytes(names[index]));
        }
        for (int index = 0; index < 2; index++) {
            // A zero checksum means unchecked.
            writer.Write(damageFirst && index == 0 ? 0xDEADBEEFu : 0u);
            writer.Write((ushort)payloads[index].Length); writer.Write((ushort)payloads[index].Length); writer.Write(payloads[index]);
        }
        return memory.ToArray();
    }

    private static byte[] Zip(params (string Name, byte[] Data)[] members) {
        using var output = new MemoryStream();
        using (var archive = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true)) {
            foreach (var (name, data) in members) {
                using Stream entry = archive.CreateEntry(name).Open();
                entry.Write(data, 0, data.Length);
            }
        }
        return output.ToArray();
    }

    private static byte[] SevenZip(string name) =>
        File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentSevenZip", name));

    private static byte[] TarWrapper(string name) =>
        File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentTarWrappers", name));
}
