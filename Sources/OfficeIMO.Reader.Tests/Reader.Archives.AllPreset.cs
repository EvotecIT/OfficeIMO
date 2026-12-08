using OfficeIMO.Archives;
using OfficeIMO.Reader;
using OfficeIMO.Reader.All;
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
                Iso9660ArchiveWriter.Create(output, Entries);
                break;
            case "bundle.tar.br":
                TarArchiveWriter.Create(output, Entries, new TarArchiveWriterOptions { Compression = ArchiveCompression.Brotli });
                break;
            case "bundle.tar.lz":
                TarArchiveWriter.Create(output, Entries, new TarArchiveWriterOptions { Compression = ArchiveCompression.Lzip });
                break;
            case "note.md.br":
                BrotliArchive.Compress(new MemoryStream(Encoding.UTF8.GetBytes(Note)), output);
                break;
            case "repaired.zip":
                // A ZIP whose central directory is gone is rebuilt by opt-in recovery; the rebuilt archive reads normally.
                using (var damaged = new MemoryStream()) {
                    ZipArchiveWriter.Create(damaged, Entries);
                    byte[] bytes = damaged.ToArray();
                    int directory = BitConverter.ToInt32(bytes, bytes.Length - 22 + 16);
                    ZipArchiveRecovery.Recover(new MemoryStream(bytes, 0, directory), output);
                }
                break;
            default:
                throw new ArgumentOutOfRangeException(nameof(name));
        }
        return output.ToArray();
    }

    [Fact]
    public void PathInputIsReadInPlaceAndAChangeDuringTheReadFailsIt() {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-in-place-" + Guid.NewGuid().ToString("N") + ".zip");
        try {
            ZipArchiveWriter.Create(path, new[] {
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
