namespace OfficeIMO.Email.Store.Tests;

public sealed class PstPublicationConcurrencyTests {
    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void Busy_publication_entry_leaves_the_existing_output_pair_unchanged(
        bool includeManifest, bool holdManifest) {
        string directory = Path.Combine(Path.GetTempPath(), "OfficeIMO.PstPublication." + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string sourcePath = Path.Combine(directory, "source.pst");
            using (var writer = EmailStorePstWriter.Create(sourcePath)) {
                string folder = writer.AddFolder("Inbox");
                writer.AddItem(folder, new EmailDocument { Subject = "Source message" });
                writer.Complete();
            }
            string destination = Path.Combine(directory, "destination.pst");
            string manifest = Path.Combine(directory, "destination.tsv");
            File.WriteAllText(destination, "prior PST");
            File.WriteAllText(manifest, "prior manifest");

            using (EmailStoreSession input = EmailStoreSession.Open(sourcePath))
            using (FileStream held = EmailStoreSession.AcquirePstPublicationLock(
                       holdManifest ? manifest : destination, CancellationToken.None)) {
                var options = new EmailStorePstConversionOptions(overwriteExisting: true,
                    verificationManifestPath: includeManifest ? manifest : null);
                IOException error = Assert.Throws<IOException>(() => input.ExportToPst(destination, options));
                Assert.Contains("publication lock", error.Message, StringComparison.Ordinal);
            }

            Assert.Equal("prior PST", File.ReadAllText(destination));
            Assert.Equal("prior manifest", File.ReadAllText(manifest));
            Assert.Equal(3, Directory.GetFileSystemEntries(directory).Length);
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }
}
