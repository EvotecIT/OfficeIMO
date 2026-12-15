using OfficeIMO.Archives;
using OfficeIMO.Reader;
using OfficeIMO.Reader.All;
using OfficeIMO.Reader.Archives;
using System.Text;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Hosts that register every OfficeIMO handler read documents inside each container and codec the archive
/// engine supports, including those without a signature that are chosen by name.</summary>
public sealed class ReaderArchivesAllPresetTests {
    private const string Note = "# Quarterly archive note\n\nThe archive keeps this paragraph readable.\n";

    private static readonly ArchiveWriteEntry[] Entries = {
        ArchiveWriteEntry.File("docs/note.md", Encoding.UTF8.GetBytes(Note))
    };

    public static IEnumerable<object[]> Containers() {
        yield return new object[] { "image.iso", "docs/note.md" };
        yield return new object[] { "bundle.tar.br", "docs/note.md" };
        yield return new object[] { "bundle.tar.lz", "docs/note.md" };
        yield return new object[] { "note.md.br", "note.md" };
        yield return new object[] { "repaired.zip", "docs/note.md" };
    }

    [Theory]
    [MemberData(nameof(Containers))]
    public void PresetReadsTheDocumentInsideTheContainer(string name, string member) {
        byte[] container = Build(name);
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddAllOfficeIMOHandlers().Build();

        ReaderChunk[] chunks = reader.Enumerate(new MemoryStream(container), name, new() { ComputeHashes = false }).ToArray();

        Assert.Contains(chunks, chunk => chunk.Location.Path == name + "::" + member
            && chunk.Text.Contains("The archive keeps this paragraph readable."));
    }

    private static byte[] Build(string name) {
        using var output = new MemoryStream();
        switch (name) {
            case "image.iso":
                TestArchives.Write(ArchiveFormat.Iso9660, output, Entries);
                break;
            case "bundle.tar.br":
                TestArchives.Write(ArchiveFormat.TarBrotli, output, Entries);
                break;
            case "bundle.tar.lz":
                TestArchives.Write(ArchiveFormat.TarLzip, output, Entries);
                break;
            case "note.md.br":
                ArchiveCodec.Compress(new MemoryStream(Encoding.UTF8.GetBytes(Note)), output, ArchiveCompression.Brotli);
                break;
            case "repaired.zip":
                // A ZIP whose central directory is gone is rebuilt by opt-in recovery; the rebuilt archive reads normally.
                using (var damaged = new MemoryStream()) {
                    TestArchives.Write(ArchiveFormat.Zip, damaged, Entries);
                    byte[] bytes = damaged.ToArray();
                    int directory = BitConverter.ToInt32(bytes, bytes.Length - 22 + 16);
                    ArchiveRecovery.Recover(new MemoryStream(bytes, 0, directory), output);
                }
                break;
            default:
                throw new ArgumentOutOfRangeException(nameof(name));
        }
        return output.ToArray();
    }

    [Theory]
    [InlineData("bundle.zip")]
    [InlineData("bundle.tar")]
    [InlineData("bundle.tar.gz")]
    [InlineData("image.iso")]
    public void AMemberOverMaxEntryBytesIsSkippedWithAWarningAndTheRestIsRead(string name) {
        var entries = new[] {
            ArchiveWriteEntry.File("big.txt", Encoding.UTF8.GetBytes(new string('x', 4096))),
            ArchiveWriteEntry.File("docs/note.md", Encoding.UTF8.GetBytes(Note))
        };
        string path = Path.Combine(Path.GetTempPath(), "officeimo-limit-" + Guid.NewGuid().ToString("N") + "-" + name);
        try {
            using (FileStream output = File.Create(path)) {
                if (name.EndsWith(".zip", StringComparison.Ordinal)) TestArchives.Write(ArchiveFormat.Zip, output, entries);
                else if (name.EndsWith(".iso", StringComparison.Ordinal)) TestArchives.Write(ArchiveFormat.Iso9660, output, entries);
                else TestArchives.Write(new ArchiveFormat(ArchiveContainer.Tar, name.EndsWith(".gz", StringComparison.Ordinal) ? ArchiveCompression.GZip : ArchiveCompression.Stored), output, entries);
            }
            OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
                .AddAllOfficeIMOHandlers(new ReaderAllOptions { Archives = new ReaderArchiveOptions { Traversal = new ArchiveTraversalOptions { MaxEntryBytes = 1024 } } })
                .Build();

            List<ReaderChunk> chunks = reader.Enumerate(path).ToList();

            Assert.Contains(chunks, chunk => chunk.Warnings?.Any(warning => warning.Contains("exceeds MaxEntryBytes (1024)")) == true);
            Assert.Contains(chunks, chunk => chunk.Text.Contains("The archive keeps this paragraph readable."));
            Assert.DoesNotContain(chunks, chunk => chunk.Text.Contains("xxxx"));
        } finally {
            File.Delete(path);
        }
    }

#if NET
    [Fact]
    public void ABrotliNamedLinkToAnExtensionlessFileIsReadAsBrotli() {
        if (OperatingSystem.IsWindows()) return; // Creating symbolic links needs a privilege Windows test hosts usually lack.
        string folder = Path.Combine(Path.GetTempPath(), "officeimo-link-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(folder);
        try {
            string target = Path.Combine(folder, "payload");
            File.WriteAllBytes(target, Build("note.md.br"));
            string link = Path.Combine(folder, "note.md.br");
            File.CreateSymbolicLink(link, target);

            OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddAllOfficeIMOHandlers().Build();
            Assert.Contains(reader.Enumerate(link), chunk => chunk.Text.Contains("The archive keeps this paragraph readable."));
        } finally {
            Directory.Delete(folder, recursive: true);
        }
    }
#endif

    [Fact]
    public void PathInputIsReadInPlaceAndAChangeDuringTheReadFailsIt() {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-in-place-" + Guid.NewGuid().ToString("N") + ".zip");
        try {
            TestArchives.Write(ArchiveFormat.Zip, path, new[] {
                ArchiveWriteEntry.File("first.txt", Encoding.UTF8.GetBytes(Note)),
                ArchiveWriteEntry.File("second.txt", Encoding.UTF8.GetBytes(Note))
            });
            // The adapter yields member by member, so the change lands between two members.
            using IEnumerator<ReaderChunk> chunks = OfficeIMO.Reader.Archives.ArchiveReaderAdapter.Read(path,
                new ReaderOptions { ComputeHashes = false }, null, null).GetEnumerator();
            Assert.True(chunks.MoveNext());
            File.AppendAllText(path, "appended while the archive is read");

            // A private copy of the archive would not see the change; reading the file in place does.
            IOException error = Assert.ThrowsAny<IOException>(() => { while (chunks.MoveNext()) { } });
            Assert.Contains("changed while it was being read", error.Message);
        } finally {
            File.Delete(path);
        }
    }
}
