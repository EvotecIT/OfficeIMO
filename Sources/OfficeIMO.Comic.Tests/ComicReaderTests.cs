using System.IO.Compression;
using System.Security.Cryptography;
using OfficeIMO.Epub;

namespace OfficeIMO.Comic.Tests;

public sealed class ComicReaderTests {
    [Theory]
    [InlineData("light.cbz")]
    [InlineData("light.cbt")]
    [InlineData("light.cb7")]
    [InlineData("light.cbr")]
    public async Task AsyncFileAndStreamUseTheSelectedContainer(string name) {
        string path = Path.Combine(AppContext.BaseDirectory, "Fixtures", name);
        using var comic = await ComicDocument.LoadAsync(path);
        using var input = File.OpenRead(path);
        using var streamed = await ComicDocument.LoadAsync(input, new ComicLoadOptions { SourceName = name });
        Assert.Equal(name, comic.SourceName);
        Assert.Equal(comic.Format, streamed.Format);
        Assert.Equal(comic.PageCount, streamed.PageCount);
        Assert.True(input.CanRead);
    }

    [Theory]
    [InlineData("light.cbz")]
    [InlineData("light.cbr")]
    [InlineData("light.cb7")]
    [InlineData("light.cbt")]
    public void HiddenPreviewDoesNotShiftPageBytesOrComicInfoIndices(string name) {
        using Stream source = File.OpenRead(Path.Combine(AppContext.BaseDirectory, "Fixtures", name));
        var imported = EpubImport.Import(source, name);
        using var output = new MemoryStream();
        imported.Value.Save(output);
        output.Position = 0;
        var book = EpubDocument.Load(output, new EpubLoadOptions { IncludeResourceData = true });
        Assert.Equal("Light shift", book.Title);
        Assert.Equal("Lee", book.Creator);
        Assert.Equal(new[] { "Dawn", "Noon" }, book.TableOfContents.Select(item => item.Label));
        using var hash = SHA256.Create();
        string Digest(EpubResource resource) =>
            BitConverter.ToString(hash.ComputeHash(resource.Bytes!)).Replace("-", "").ToLowerInvariant();
        Assert.Equal("386a7a59f848d09b1c14fd860bd44cb0c945b9ef236562343280f4d839263d55",
            Digest(Assert.Single(book.Resources, item => item.Path.EndsWith("/image-1.png", StringComparison.Ordinal))));
        Assert.Equal("80a0f548675ed11a5d81fa5c7a72e65cf69bc7fa579b9f6d4721144983dac727",
            Digest(Assert.Single(book.Resources, item => item.Properties == "cover-image")));
    }

    [Theory]
    [InlineData("harbour.cbz", "harbour.cbz")]
    [InlineData("harbour.cbt", "harbour.cbt")]
    [InlineData("harbour.cb7", "harbour.cb7")]
    [InlineData("harbour.cbr", "harbour.cbr")]
    [InlineData("harbour-legacy.cbr", "harbour-legacy.cbr")]
    [InlineData("harbour-legacy-compressed.cbr", "harbour-legacy-compressed.cbr")]
    [InlineData("harbour-compressed.cbr", "harbour-compressed.cbr")]
    [InlineData("harbour-solid.cbr", "harbour-solid.cbr")]
    [InlineData("harbour.cbz", "harbour.cbr")]
    [InlineData("harbour.cb7", "harbour.cbr")]
    public void ImportsProducerComicsInNumericOrderWithBookmarksAndCanvases(string fixture, string name) {
        using Stream source = File.OpenRead(Path.Combine(AppContext.BaseDirectory, "Fixtures", fixture));
        var imported = EpubImport.Import(source, name);
        using var artifact = new MemoryStream();
        imported.Value.Save(artifact);
        artifact.Position = 0;
        var book = EpubDocument.Load(artifact, new EpubLoadOptions { IncludeRawHtml = true, IncludeResourceData = true });
        Assert.Equal("The Harbour Comic", book.Title);
        Assert.Equal("Ada Reader", book.Creator);
        Assert.Equal(new[] { "Cover", "The Signal", "The Ending" }, book.TableOfContents.Select(item => item.Label));
        Assert.Equal(3, book.Chapters.Count);
        Assert.All(book.Chapters, chapter => Assert.True(chapter.IsFixedLayout));
        Assert.Contains("width=120", book.Chapters[1].Html);
        Assert.Contains("width=144", book.Chapters[2].Html);
        Assert.Contains(book.Resources, item => item.Path.EndsWith("image-1.png", StringComparison.Ordinal) && item.Properties == "cover-image");
    }

    [Fact]
    public void LoadedComicSavesAsCbzWithTheOriginalPageAndMetadataBytes() {
        string fixtures = Path.Combine(AppContext.BaseDirectory, "Fixtures");
        using ComicDocument comic = ComicDocument.Load(Path.Combine(fixtures, "harbour-compressed.cbr"));
        using var output = new MemoryStream();
        OfficeConversionReport report = comic.SaveAsCbz(output, new ComicCbzExportOptions { LossPolicy = OfficeLossPolicy.Fail });
        Assert.Equal(3, report.ItemsWritten);

        using Stream original = File.OpenRead(Path.Combine(fixtures, "harbour.cbz"));
        using var expected = new ZipArchive(original, ZipArchiveMode.Read);
        output.Position = 0;
        using var exported = new ZipArchive(output, ZipArchiveMode.Read);
        foreach (ZipArchiveEntry entry in expected.Entries) {
            using Stream left = entry.Open(), right = exported.GetEntry(entry.FullName)!.Open();
            using var leftBytes = new MemoryStream(); using var rightBytes = new MemoryStream();
            left.CopyTo(leftBytes); right.CopyTo(rightBytes);
            Assert.Equal(leftBytes.ToArray(), rightBytes.ToArray());
        }
    }

    [Theory]
    [InlineData("harbour-compressed.cbr")]
    [InlineData("harbour-legacy.cbr")]
    [InlineData("harbour-legacy-compressed.cbr")]
    public void ExportsCbrWithTheOriginalPageAndMetadataBytes(string fixture) {
        string fixtures = Path.Combine(AppContext.BaseDirectory, "Fixtures");
        using Stream source = File.OpenRead(Path.Combine(fixtures, fixture));
        using var output = new MemoryStream();
        var report = ComicWriter.ExportCbz(source, output, fixture, ComicDocument.MaxInputBytes, null, new ComicCbzExportOptions { LossPolicy = OfficeLossPolicy.Fail });
        Assert.Equal(3, report.ItemsWritten);

        using Stream original = File.OpenRead(Path.Combine(fixtures, "harbour.cbz"));
        using var expected = new ZipArchive(original, ZipArchiveMode.Read);
        using var exported = new ZipArchive(output, ZipArchiveMode.Read);
        Assert.Equal(new[] { "cover.png", "page2.png", "page10.png", "ComicInfo.xml" },
            exported.Entries.Select(entry => entry.FullName));
        foreach (ZipArchiveEntry entry in expected.Entries)
            Assert.Equal(ReadBytes(entry), ReadBytes(exported.GetEntry(entry.FullName)!));

        static byte[] ReadBytes(ZipArchiveEntry entry) {
            using Stream source = entry.Open();
            using var bytes = new MemoryStream();
            source.CopyTo(bytes);
            return bytes.ToArray();
        }
    }

    [Fact]
    public void CbtExportRestoresSparsePageBytesBeforePublishingCbz() {
        using Stream source = File.OpenRead(Path.Combine(AppContext.BaseDirectory, "Fixtures", "sparse-page.cbt"));
        using var output = new MemoryStream();

        var report = ComicWriter.ExportCbz(source, output, "sparse-page.cbt", ComicDocument.MaxInputBytes, null, new ComicCbzExportOptions { LossPolicy = OfficeLossPolicy.Fail });

        Assert.Equal(1, report.ItemsWritten);
        output.Position = 0;
        using var exported = new ZipArchive(output, ZipArchiveMode.Read);
        ZipArchiveEntry page = Assert.Single(exported.Entries);
        Assert.Equal("page1.png", page.FullName);
        Assert.Equal(16_465L, page.Length);
        using Stream content = page.Open();
        using var sha256 = System.Security.Cryptography.SHA256.Create();
        Assert.Equal("6C9022BD01290CB9BE7FBF00D93CC3405CF9E57F696285FA83EECA7BC3BCCC76",
            BitConverter.ToString(sha256.ComputeHash(content)).Replace("-", ""));
    }

    [Fact]
    public void ImportsAndExportsExplicitRar5VolumesWithExactPageOrderAndBytes() {
        string fixtures = Path.Combine(AppContext.BaseDirectory, "Fixtures");
        Stream[] volumes = Enumerable.Range(1, 4)
            .Select(index => (Stream)File.OpenRead(Path.Combine(fixtures, $"harbour-split.part{index}.rar"))).ToArray();
        try {
            var imported = EpubImport.Convert(conversion => ComicDocument.LoadRar5Volumes(volumes, new ComicLoadOptions { SourceName = "harbour-split.cbr" }).ToEpub(conversion));
            using var epub = new MemoryStream();
            imported.Value.Save(epub);
            epub.Position = 0;
            var book = EpubDocument.Load(epub);
            Assert.Equal(new[] { "Cover", "The Signal", "The Ending" }, book.TableOfContents.Select(item => item.Label));

            using var output = new MemoryStream();
            var report = ComicWriter.ExportRar5VolumesAsCbz(volumes, output, "harbour-split.cbr", ComicDocument.MaxInputBytes, null, new ComicCbzExportOptions { LossPolicy = OfficeLossPolicy.Fail });
            Assert.Equal(3, report.ItemsWritten);
            using var archive = new ZipArchive(output, ZipArchiveMode.Read);
            Assert.Equal(new[] { "cover.png", "page2.png", "page10.png", "ComicInfo.xml" },
                archive.Entries.Select(entry => entry.FullName));
            string[] hashes = {
                "5513631d99693c75d81a1d9abfbe02f492e5545591952e8037fb739ea14e0c92",
                "5b2c5f3fea6705d24e0c4a26111b4b8a8cd983f7d6143173f9de9420cc3298f3",
                "fb7e2ab960f52e81d4ff0563bdeaefc4c0defa1a2e0e048401f1b5d2a1652668",
                "74a41635feca19811391d85ebc738a6d184658231c9b2606acfcbeaabbe76818"
            };
            using SHA256 sha = SHA256.Create();
            for (int index = 0; index < hashes.Length; index++) {
                using Stream content = archive.Entries[index].Open();
                Assert.Equal(hashes[index], BitConverter.ToString(sha.ComputeHash(content)).Replace("-", "").ToLowerInvariant());
            }
            Assert.All(volumes, volume => Assert.Equal(0, volume.Position));
        } finally {
            foreach (Stream volume in volumes) volume.Dispose();
        }
    }

    [Fact]
    public void CbzOutputLimitLeavesTheCallerDestinationIntact() {
        using var source = File.OpenRead(Path.Combine(AppContext.BaseDirectory, "Fixtures", "harbour.cbt"));
        using var output = new MemoryStream();
        output.WriteByte(42);
        output.Position = 0;

        var error = Assert.Throws<OfficeLimitExceededException>(() => ComicWriter.ExportCbz(source, output, "harbour.cbt", ComicDocument.MaxInputBytes, null, new ComicCbzExportOptions { MaxOutputBytes = 32 }));
        Assert.Equal("MaxOutputBytes", error.LimitName);

        Assert.Contains("output limit", error.Message, StringComparison.Ordinal);
        Assert.Equal(new byte[] { 42 }, output.ToArray());
    }

    [Fact]
    public void CbtExportRequiresTruncationBeforeOverwritingASeekableDestination() {
        using var source = File.OpenRead(Path.Combine(AppContext.BaseDirectory, "Fixtures", "harbour.cbt"));
        byte[] original = Enumerable.Repeat((byte)42, 8192).ToArray();
        using var output = new NonResizableStream((byte[])original.Clone());

        Assert.Throws<NotSupportedException>(() => ComicWriter.ExportCbz(source, output, "harbour.cbt", ComicDocument.MaxInputBytes, null, new ComicCbzExportOptions()));

        Assert.Equal(original, output.ToArray());
    }

    private sealed class NonResizableStream(byte[] contents) : MemoryStream(contents, writable: true) {
        public override void SetLength(long value) => throw new NotSupportedException("This destination cannot be resized.");
    }

    [Fact]
    public void CbzExportRejectsLinkedCbtPagesBeforeChangingTheDestination() {
        using var source = File.OpenRead(Path.Combine(AppContext.BaseDirectory, "Fixtures", "harbour-linked.cbt"));
        using var output = new MemoryStream();
        output.WriteByte(42);
        output.Position = 0;

        var error = Assert.Throws<OfficeInvalidFileException>(() => ComicWriter.ExportCbz(source, output, "harbour-linked.cbt", ComicDocument.MaxInputBytes, null, new ComicCbzExportOptions { LossPolicy = OfficeLossPolicy.Fail }));

        Assert.Contains("page3.png", error.Message, StringComparison.Ordinal);
        Assert.Contains("hard link", error.Message, StringComparison.Ordinal);
        Assert.Equal(new byte[] { 42 }, output.ToArray());
    }

    [Fact]
    public void StrictCbzExportReportsHiddenMembersBeforeChangingTheDestination() {
        using var source = new MemoryStream();
        using (Stream fixture = File.OpenRead(Path.Combine(AppContext.BaseDirectory, "Fixtures", "harbour.cbz")))
            fixture.CopyTo(source);
        string[] hiddenPaths = { ".page3.png", "__MACOSX/cover.png" };
        source.Position = 0;
        using (var zip = new ZipArchive(source, ZipArchiveMode.Update, leaveOpen: true)) {
            foreach (string path in hiddenPaths) {
                using Stream page = zip.GetEntry("cover.png")!.Open();
                using Stream entry = zip.CreateEntry(path).Open();
                page.CopyTo(entry);
            }
        }
        source.Position = 0;
        using var output = new MemoryStream();
        output.WriteByte(42);
        output.Position = 0;

        var error = Assert.Throws<OfficeConversionException>(() => ComicWriter.ExportCbz(source, output, "harbour.cbz", ComicDocument.MaxInputBytes, null, new ComicCbzExportOptions { LossPolicy = OfficeLossPolicy.Fail }));

        Assert.Equal(hiddenPaths, error.Report.Diagnostics.Where(diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Omission)
            .Select(diagnostic => diagnostic.Location).OrderBy(path => path, StringComparer.Ordinal));
        Assert.Equal(new byte[] { 42 }, output.ToArray());
    }

    [Fact]
    public void LegacyCbrWithAnUnsupportedCodecVersionFailsBeforePublishingOutput() {
        const string fixture = "harbour-legacy-compressed.cbr";
        using Stream source = new MemoryStream(WithCodecVersion(
            File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", fixture)), 20));

        var error = Assert.Throws<NotSupportedException>(() => EpubImport.Import(source, fixture));

        Assert.Contains("legacy RAR method", error.Message, StringComparison.Ordinal);
        Assert.Contains(".png", error.Message, StringComparison.Ordinal);

        source.Position = 0;
        using var output = new MemoryStream();
        output.WriteByte(42);
        output.Position = 0;
        var exportError = Assert.Throws<NotSupportedException>(() => ComicWriter.ExportCbz(source, output, fixture, ComicDocument.MaxInputBytes, null, new ComicCbzExportOptions()));
        Assert.Contains("RAR_LEGACY_COMPRESSION", exportError.Message, StringComparison.Ordinal);
        Assert.Equal(new byte[] { 42 }, output.ToArray());

        // Declares another codec version for every file and renews each header's checksum.
        static byte[] WithCodecVersion(byte[] archive, byte version) {
            int block = 7 + BitConverter.ToUInt16(archive, 12);
            while (archive[block + 2] == 0x74) {
                int header = BitConverter.ToUInt16(archive, block + 5);
                archive[block + 24] = version;
                uint crc = uint.MaxValue;
                for (int i = block + 2; i < block + header; i++) {
                    crc ^= archive[i];
                    for (int bit = 0; bit < 8; bit++) crc = (crc & 1) != 0 ? crc >> 1 ^ 0xedb88320 : crc >> 1;
                }
                crc = ~crc;
                archive[block] = (byte)crc;
                archive[block + 1] = (byte)(crc >> 8);
                block += header + BitConverter.ToInt32(archive, block + 7);
            }
            return archive;
        }
    }

    [Theory]
    [InlineData("comic.cbz")]
    [InlineData("comic.cbt")]
    [InlineData("comic.cb7")]
    [InlineData("comic.cbr")]
    public void ContentThatIsNotAnArchiveIsAnInvalidFile(string name) {
        using var source = new MemoryStream(Enumerable.Repeat((byte)'x', 2048).ToArray());

        Assert.Equal(OfficeLimitOwners.Comic, Assert.Throws<OfficeInvalidFileException>(() => EpubImport.Import(source, name)).Owner);
    }

    [Fact]
    public void RejectsGifHeaderWithoutFrameData() {
        using var source = new MemoryStream();
        using (var zip = new ZipArchive(source, ZipArchiveMode.Create, leaveOpen: true))
        using (Stream entry = zip.CreateEntry("1.gif").Open()) {
            // Valid GIF signature and logical screen alone do not constitute an image.
            byte[] header = { 71, 73, 70, 56, 57, 97, 1, 0, 1, 0, 0, 0, 0 };
            entry.Write(header, 0, header.Length);
        }
        source.Position = 0;
        Assert.Equal(OfficeLimitOwners.Comic, Assert.Throws<OfficeInvalidFileException>(() => EpubImport.Import(source)).Owner);
    }
}
