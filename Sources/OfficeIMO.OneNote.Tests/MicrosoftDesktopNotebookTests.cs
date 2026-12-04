namespace OfficeIMO.OneNote.Tests;

public sealed class MicrosoftDesktopNotebookTests {
    [Fact]
    public void ReadsAndRepackagesADesktopNotebookWithCopiedGlobalIds() {
        string directory = Path.Combine(AppContext.BaseDirectory, "Fixtures", "MicrosoftDesktopNotebook");
        var options = new OneNoteNotebookReaderOptions { IncludeRecycleBin = true };
        OneNoteNotebook notebook = OneNoteNotebookReader.Read(directory, options);
        OneNoteSection section = Assert.Single(notebook.Sections, item => item.Name == "Independent Proof");
        try {
            Assert.True(notebook.IsContentComplete);
            Assert.Equal(2, section.Pages.Count);
            OneNoteExtendedGuid siblingId = Assert.IsType<OneNoteExtendedGuid>(section.Pages[1].Id);
            Assert.NotEqual(Guid.Empty, siblingId.Identifier);
            section.Pages[0].Title = "Verified desktop notebook edit";

            using var package = new MemoryStream(OneNotePackageWriter.Write(notebook));
            OneNoteNotebook reopened = OneNotePackageReader.Read(package, options: options);
            using OneNoteSection edited = Assert.Single(reopened.Sections, item => item.Name == section.Name);
            Assert.True(reopened.IsContentComplete);
            Assert.Equal(section.Pages.Count, edited.Pages.Count);
            Assert.Equal("Verified desktop notebook edit", edited.Pages[0].Title);
            Assert.Equal(siblingId, edited.Pages[1].Id);
        } finally {
            section.Dispose();
        }
    }
}
