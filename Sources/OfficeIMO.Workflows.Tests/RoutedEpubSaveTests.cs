using OfficeIMO.Epub;
using System.IO.Compression;

namespace OfficeIMO.Workflows.Tests;

// OfficeConversionOptions.EpubSave on routes that write EPUB, and in saved batches.
public sealed class RoutedEpubSaveTests {
    [Fact]
    public void EpubSaveSettingsReachTheWriterUnderTheConversionsOwnLimit() {
        byte[] source = BookProject.Create("Weather", "en-GB").Export().Bytes;
        byte[] Convert(OfficeConversionOptions? options) {
            using var input = new MemoryStream(source, writable: false);
            using var output = new MemoryStream();
            OfficeConverter.Convert(input, OfficeDocumentFormat.Epub, output, OfficeDocumentFormat.Epub, options);
            return output.ToArray();
        }

        using (var archive = new ZipArchive(new MemoryStream(Convert(new OfficeConversionOptions { EpubSave = new EpubSaveOptions { CompressEntries = false } }))))
            Assert.All(archive.Entries, entry => Assert.Equal(entry.Length, entry.CompressedLength));
        // A larger limit on the nested options does not widen the conversion's limit.
        Assert.ThrowsAny<Exception>(() => Convert(new OfficeConversionOptions { MaxOutputBytes = 64, EpubSave = new EpubSaveOptions { MaxOutputBytes = 1_000_000 } }));
        Assert.Throws<ArgumentException>(() => Convert(new OfficeConversionOptions { EpubSave = new EpubSaveOptions { GrayscaleImages = true } }));
    }

    [Fact]
    public void SavedBatchesKeepTheReaderProfileAndRefuseOtherEpubSettings() {
        string root = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "officeimo-epub-batch-" + Guid.NewGuid().ToString("N"))).FullName;
        try {
            OfficeBatchOptions Job(EpubSaveOptions save) => new() {
                InputDirectory = root, OutputDirectory = Path.Combine(root, "out"), TargetExtension = ".epub",
                ConversionOptions = new OfficeConversionOptions { EpubSave = save }
            };
            var saved = Job(new EpubSaveOptions { ReaderProfile = EpubReaderProfile.EInkLarge, GrayscaleImages = true });

            EpubSaveOptions restored = OfficeBatchOptions.Parse(saved.ToJson(root), root).ConversionOptions.EpubSave!;

            Assert.Equal((EpubReaderProfile.EInkLarge, true), (restored.ReaderProfile, restored.GrayscaleImages));
            Assert.Throws<NotSupportedException>(() => Job(new EpubSaveOptions { ObfuscateFonts = true }).ToJson(root));
        } finally { Directory.Delete(root, recursive: true); }
    }
}
