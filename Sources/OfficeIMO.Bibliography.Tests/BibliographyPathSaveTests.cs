namespace OfficeIMO.Bibliography.Tests;

public sealed class BibliographyPathSaveTests {
    [Theory]
    [InlineData(true, true)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(false, false)]
    public async Task RepeatedSavesKeepConvertedFileReadable(bool asynchronous, bool specifyFormat) {
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".json");
        try {
            using var document = BibliographyDocument.Parse("@book{key,title={Original}}");
            var options = new BibliographySaveOptions { LossPolicy = OfficeLossPolicy.Report };
            if (specifyFormat) options.Format = BibliographyFormat.CslJson;
            if (asynchronous) await document.SaveAsync(path, options);
            else document.Save(path, options);
            byte[] original = File.ReadAllBytes(path);
            Assert.Throws<NotSupportedException>(() => document.Save(path, new BibliographySaveOptions { Format = BibliographyFormat.Ris }));
            Assert.Equal(original, File.ReadAllBytes(path));
            if (asynchronous) await document.SaveAsync();
            else document.Save();
            using var reopened = BibliographyDocument.Load(path);
            Assert.Equal(BibliographyFormat.CslJson, reopened.SourceFormat);
            Assert.Equal("Original", Assert.Single(reopened.Items).Title);
        } finally {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task PathSaveReplacesCompleteArtifactAndReopens(bool asynchronous) {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-bibliography-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        string path = Path.Combine(directory, "references.bib");
        File.WriteAllText(path, "original");
        try {
            BibliographyDocument document = BibliographyDocument.Parse("@book{key,title={Title}}", new BibliographyLoadOptions { Format = BibliographyFormat.BibLatex });
            document.Items[0].Title = "Edited";
            BibliographyConversionReport result = asynchronous ? await document.SaveAsync(path) : document.Save(path);
            Assert.Equal(path, result.OutputPath);
            Assert.Equal(document.ToBytes(), File.ReadAllBytes(path));
            Assert.Equal("Edited", BibliographyDocument.Load(path).Items[0].Title);
            Assert.Equal(new[] { path }, Directory.GetFiles(directory));
        } finally {
            Directory.Delete(directory, true);
        }
    }
}
