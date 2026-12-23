using System.IO.Compression;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests {
    /// <summary>Minimized damaged .ppt files: each must load or be rejected as invalid data, never fail another way.</summary>
    public class PowerPointLegacyPptMalformedInputTests {
        private static MemoryStream Fixture(string name) {
            using FileStream file = File.OpenRead(Path.Combine(AppContext.BaseDirectory, "Documents", "Fuzzing", name));
            using var gzip = new GZipStream(file, CompressionMode.Decompress);
            var buffer = new MemoryStream();
            gzip.CopyTo(buffer);
            buffer.Position = 0;
            return buffer;
        }

        [Theory]
        [InlineData("ppt-layout-signature.ppt.gz")]
        [InlineData("ppt-notes-size-overflow.ppt.gz")]
        [InlineData("ppt-slide-size-out-of-range.ppt.gz")]
        public void LegacyPpt_DamagedDocumentRecordsAreRejectedAsInvalidData(string fixture) {
            Assert.Equal(OfficeLimitOwners.PowerPoint, Assert.Throws<OfficeInvalidFileException>(() => PowerPointDocument.Load(Fixture(fixture))).Owner);
        }

        [Fact]
        public void LegacyPpt_TableBorderWiderThanDrawingMLAllowsLoads() {
            using PowerPointDocument document = PowerPointDocument.Load(Fixture("ppt-table-border-width.ppt.gz"));

            using PowerPointDocument reloaded = PowerPointDocument.Load(new MemoryStream(document.ToBytes()));
            Assert.Equal(document.Slides.Count, reloaded.Slides.Count);
        }

        [Theory]
        [InlineData("ppt-text-control-characters.ppt.gz")]
        [InlineData("ppt-property-name-control-characters.ppt.gz")]
        [InlineData("ppt-shape-name-control-characters.ppt.gz")]
        public void LegacyPpt_ControlCharactersBecomeReplacementCharacters(string fixture) {
            using PowerPointDocument document = PowerPointDocument.Load(Fixture(fixture));

            byte[] saved = document.ToBytes();
            using var package = new ZipArchive(new MemoryStream(saved), ZipArchiveMode.Read);
            Assert.Contains(package.Entries.Where(entry => entry.FullName.EndsWith(".xml", StringComparison.Ordinal)), entry => {
                using var reader = new StreamReader(entry.Open());
                return reader.ReadToEnd().Contains('\uFFFD');
            });
            using PowerPointDocument reloaded = PowerPointDocument.Load(new MemoryStream(saved));
            Assert.Equal(document.Slides.Count, reloaded.Slides.Count);
        }
    }
}
