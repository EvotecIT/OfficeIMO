namespace OfficeIMO.Archives.Tests {

    public sealed class ArchiveIndependentProducerTests {
        [Theory]
        [InlineData("7zip-utf8.zip", 0, false)]
        // 7-Zip writes an Info-ZIP Unicode Path field next to the unflagged name, so no code page is needed.
        [InlineData("7zip-unflagged-utf8.zip", 0, false)]
        [InlineData("7zip-unflagged-utf8.zip", 1250, false)]
        [InlineData("python-cp1250.zip", 1250, true)]
        [InlineData("python-streaming.zip", 0, false)]
        [InlineData("python-streaming-zip64.zip", 0, false)]
        public void IndependentZipProducersRetainNamesAndCompletePayloadsAcrossPublicRoutes(string fixture, int codePage, bool requiresCodePage) {
            string path = Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentZip", fixture);
            byte[] bytes = File.ReadAllBytes(path);
            int? encoding = codePage == 0 ? null : codePage;
            if (requiresCodePage) {
                Assert.Throws<NotSupportedException>(() => ArchiveFormatReader.ReadZip(bytes));
                using var refused = new ArchiveFixtures();
                Assert.Throws<NotSupportedException>(() => ArchiveReader.Extract(path, refused.Destination));
                Assert.False(Directory.Exists(refused.Destination));
            }
            using var inspection = ArchiveReader.Open(path, new() { ZipLegacyCodePage = encoding });
            Assert.Equal("zażółć-gęślą-jaźń.txt", Assert.Single(inspection.Traverse().Entries).Path);
            var entry = Assert.Single(inspection.Entries);
            Assert.Equal("zażółć-gęślą-jaźń.txt", entry.RawName);
            using var batch = inspection.ReadMembers(new[] { entry.Ordinal }, 1024);
            byte[] expected = Encoding.UTF8.GetBytes("Polish filename and payload: Zażółć gęślą jaźń.\n");
            using var actual = new MemoryStream(); batch.Members[0].Content.CopyTo(actual);
            Assert.Equal(expected, actual.ToArray());
            Assert.Equal(expected, Assert.Single(ArchiveFormatReader.ReadZip(bytes, new() { ZipLegacyCodePage = encoding })).Data);
            using var output = new ArchiveFixtures();
            var result = ArchiveReader.Extract(path, output.Destination, new() { ZipLegacyCodePage = encoding });
            Assert.Equal(expected, File.ReadAllBytes(Path.Combine(output.Destination, Assert.Single(result.Files).RelativePath)));
        }
    }
}
