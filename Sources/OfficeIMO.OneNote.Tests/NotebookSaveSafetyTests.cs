namespace OfficeIMO.OneNote.Tests;

public sealed class NotebookSaveSafetyTests {
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void MetadataOnlyNotebookCannotOverwriteACompletePackage(bool readPackage) {
        string directory = Path.Combine(Path.GetTempPath(), "OfficeIMO-OneNote-Save-" + Guid.NewGuid().ToString("N"));
        try {
            Directory.CreateDirectory(directory);
            string packagePath = Path.Combine(directory, "Source.onepkg");
            string notebookPath = Path.Combine(directory, "Source");
            var notebook = new OneNoteNotebook { Name = "Source" };
            OneNoteSection section = OneNoteSection.Create();
            section.Name = "Notes";
            section.Pages.Add(new OneNotePage { Title = "Original page" });
            notebook.Sections.Add(section);
            OneNotePackageWriter.Write(notebook, packagePath);
            if (!readPackage) OneNoteNotebookWriter.Write(notebook, notebookPath);

            var options = new OneNoteNotebookReaderOptions { LoadSectionContent = false };
            OneNoteNotebook metadata = readPackage
                ? OneNotePackageReader.Read(packagePath, options)
                : OneNoteNotebookReader.Read(notebookPath, options);
            Assert.False(metadata.IsContentComplete);
            OneNoteSection placeholder = Assert.Single(metadata.Sections);
            Assert.False(placeholder.IsContentComplete);
            Assert.Equal("ONENOTE_WRITE_INCOMPLETE_SECTION", Assert.Throws<OneNoteFormatException>(
                () => placeholder.ToBytes()).Code);

            byte[] originalBytes = File.ReadAllBytes(packagePath);
            metadata.Diagnostics.Clear();
            metadata.Sections.Clear();
            Assert.Equal("ONENOTE_WRITE_INCOMPLETE_NOTEBOOK", Assert.Throws<OneNoteFormatException>(
                () => OneNotePackageWriter.Write(metadata, packagePath)).Code);
            Assert.Equal(originalBytes, File.ReadAllBytes(packagePath));
            Assert.Equal("Original page", Assert.Single(Assert.Single(OneNotePackageReader.Read(packagePath).Sections).Pages).Title);
        } finally {
            if (Directory.Exists(directory)) Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public void MissingFolderSectionAllowsInspectionButBlocksNativeDirectorySave() {
        string directory = Path.Combine(Path.GetTempPath(), "OfficeIMO-OneNote-Missing-" + Guid.NewGuid().ToString("N"));
        try {
            string source = Path.Combine(directory, "Source");
            string destination = Path.Combine(directory, "Destination");
            var notebook = new OneNoteNotebook { Name = "Source" };
            notebook.Sections.Add(new OneNoteSection { Name = "Missing" });
            OneNoteNotebookWriter.Write(notebook, source);
            File.Delete(Path.Combine(source, "Missing.one"));

            OneNoteNotebook partial = OneNoteNotebookReader.Read(source);
            Assert.False(partial.IsContentComplete);
            Assert.False(Assert.Single(partial.Sections).IsContentComplete);
            Assert.Equal("ONENOTE_TOC_SECTION_MISSING", Assert.Single(partial.Diagnostics).Code);
            Assert.Equal("ONENOTE_WRITE_INCOMPLETE_NOTEBOOK", Assert.Throws<OneNoteFormatException>(
                () => OneNoteNotebookWriter.Write(partial, destination)).Code);
            Assert.False(Directory.Exists(destination));
        } finally {
            if (Directory.Exists(directory)) Directory.Delete(directory, recursive: true);
        }
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void AmbiguousGroupTableOfContentsBlocksNativeSave(bool readPackage) {
        string directory = Path.Combine(Path.GetTempPath(), "OfficeIMO-OneNote-Ambiguous-" + Guid.NewGuid().ToString("N"));
        try {
            var notebook = new OneNoteNotebook { Name = "Source" };
            var group = new OneNoteSectionGroup { Name = "Group" };
            group.Sections.Add(new OneNoteSection { Name = "Notes" });
            notebook.SectionGroups.Add(group);
            OneNoteNotebookWriter.Write(notebook, directory);
            string groupDirectory = Path.Combine(directory, "Group");
            string alternate = Path.Combine(groupDirectory, "A.onetoc2");
            File.Move(Path.Combine(groupDirectory, "Open Notebook.onetoc2"), alternate);
            File.Copy(alternate, Path.Combine(groupDirectory, "B.onetoc2"));

            OneNoteNotebook partial;
            if (readPackage) {
                var entries = Directory.EnumerateFiles(directory, "*", SearchOption.AllDirectories)
                    .Select(file => new OneNoteCabinetEntry(file.Substring(directory.Length + 1), File.ReadAllBytes(file)))
                    .ToArray();
                using var package = new MemoryStream(OneNoteCabinetArchiveWriter.Write(entries, 1024 * 1024), writable: false);
                partial = OneNotePackageReader.Read(package);
            } else {
                partial = OneNoteNotebookReader.Read(directory);
            }

            Assert.False(partial.IsContentComplete);
            Assert.Empty(Assert.Single(partial.SectionGroups).Sections);
            Assert.Equal("ONENOTE_TOC_GROUP_AMBIGUOUS", Assert.Single(partial.Diagnostics).Code);
            Assert.Equal("ONENOTE_WRITE_INCOMPLETE_NOTEBOOK", Assert.Throws<OneNoteFormatException>(
                () => OneNotePackageWriter.Write(partial)).Code);
        } finally {
            if (Directory.Exists(directory)) Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public void PackageReaderRejectsMultipleNoncanonicalRootTablesOfContents() {
        byte[] toc = OneNoteTableOfContentsWriter.Write(new OneNoteNotebook());
        var entries = new[] {
            new OneNoteCabinetEntry("A.onetoc2", toc),
            new OneNoteCabinetEntry("B.onetoc2", toc)
        };
        using var package = new MemoryStream(OneNoteCabinetArchiveWriter.Write(entries, 1024 * 1024), writable: false);

        Assert.Equal("ONENOTE_ROOT_TOC_AMBIGUOUS", Assert.Throws<OfficeInvalidFileException>(
            () => OneNotePackageReader.Read(package)).Code);
    }

    [Fact]
    public void AuthoredEmptySectionCanBeSavedAndReopened() {
        var notebook = new OneNoteNotebook { Name = "Source" };
        OneNoteSection authored = OneNoteSection.Create();
        authored.Name = "Empty notes";
        notebook.Sections.Add(authored);
        using var package = new MemoryStream(OneNotePackageWriter.Write(notebook), writable: false);

        OneNoteNotebook reopened = OneNotePackageReader.Read(package);

        Assert.True(reopened.IsContentComplete);
        OneNoteSection empty = Assert.Single(reopened.Sections);
        Assert.True(empty.IsContentComplete);
        Assert.Empty(empty.Pages);
    }

    [Fact]
    public void SaveReplacesSectionWhileExistingReaderKeepsItsOriginalContent() {
        string directory = Path.Combine(Path.GetTempPath(), "OfficeIMO-OneNote-Replace-" + Guid.NewGuid().ToString("N"));
        try {
            string sectionPath = Path.Combine(directory, "Planning.one");
            using (OneNoteSection section = OneNoteSection.Create(sectionPath)) {
                section.Pages.Add(new OneNotePage { Title = "Before" });
                section.Save();
            }

            using var existingReader = new FileStream(sectionPath, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete);
            using OneNoteSection edited = OneNoteSection.Load(sectionPath);
            Assert.Single(edited.Pages).Title = "After";
            edited.Save();

            using OneNoteSection original = OneNoteSection.Load(existingReader);
            using OneNoteSection replacement = OneNoteSection.Load(sectionPath);
            Assert.Equal("Before", Assert.Single(original.Pages).Title);
            Assert.Equal("After", Assert.Single(replacement.Pages).Title);
        } finally {
            if (Directory.Exists(directory)) Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public void ReadOnlyDestinationSurvivesRejectedNativeSectionSave() {
        string directory = Path.Combine(Path.GetTempPath(), "OfficeIMO-OneNote-ReadOnly-" + Guid.NewGuid().ToString("N"));
        string sectionPath = Path.Combine(directory, "Planning.one");
        try {
            using OneNoteSection section = OneNoteSection.Create(sectionPath);
            section.Pages.Add(new OneNotePage { Title = "Original" });
            section.Save();
            byte[] original = File.ReadAllBytes(sectionPath);
            File.SetAttributes(sectionPath, File.GetAttributes(sectionPath) | FileAttributes.ReadOnly);

            Assert.Single(section.Pages).Title = "Edited";
            Exception? error = Record.Exception(() => section.Save());
            Assert.True(error is IOException or UnauthorizedAccessException, error?.ToString());
            Assert.IsNotType<OneNoteFormatException>(error);
            Assert.Equal(original, File.ReadAllBytes(sectionPath));
            Assert.Equal(sectionPath, Assert.Single(Directory.GetFiles(directory)));
        } finally {
            if (File.Exists(sectionPath)) File.SetAttributes(sectionPath, File.GetAttributes(sectionPath) & ~FileAttributes.ReadOnly);
            if (Directory.Exists(directory)) Directory.Delete(directory, recursive: true);
        }
    }
}
