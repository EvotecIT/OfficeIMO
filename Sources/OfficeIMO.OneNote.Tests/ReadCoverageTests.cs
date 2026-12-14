namespace OfficeIMO.OneNote.Tests;

public sealed class ReadCoverageTests {
    [Fact]
    public void StandaloneTocWithUnnamedEntryCannotBeRewritten() {
        byte[] source = WriteToc("Conventional.onetoc2", "Planning.one", string.Empty);
        using var input = new MemoryStream(source, writable: false);
        OneNoteNotebook loaded = OneNoteNotebookReader.Read(
            input, "Conventional.onetoc2", new OneNoteNotebookReaderOptions { LoadSectionContent = false });

        Assert.Equal("Planning", Assert.Single(loaded.Sections).Name);
        Assert.False(loaded.IsContentComplete);
        Assert.Equal("ONENOTE_TOC_ENTRY_OMITTED", Assert.Single(loaded.Diagnostics).Code);
        Assert.Equal("ONENOTE_WRITE_INCOMPLETE_NOTEBOOK",
            Assert.Throws<OneNoteFormatException>(() => OneNoteTableOfContentsWriter.Write(loaded)).Code);

        using var limitedInput = new MemoryStream(source, writable: false);
        Assert.Equal("ONENOTE_TOC_ENTRY_LIMIT", Assert.Throws<OfficeLimitExceededException>(() =>
            OneNoteNotebookReader.Read(limitedInput, options: new OneNoteNotebookReaderOptions { MaxNotebookEntries = 1 })).Code);
    }

    [Fact]
    public void UnnamedEntryInPackagedGroupBlocksNativeNotebookSave() {
        const string rootName = "Open Notebook.onetoc2";
        byte[] root = WriteToc(rootName, "Group");
        byte[] group = WriteToc(rootName, string.Empty);
        byte[] package = OneNoteCabinetArchiveWriter.Write(new[] {
            new OneNoteCabinetEntry(rootName, root),
            new OneNoteCabinetEntry("Group/" + rootName, group)
        }, 1024 * 1024);
        using var input = new MemoryStream(package, writable: false);
        OneNoteNotebook loaded = OneNotePackageReader.Read(input);

        Assert.False(Assert.Single(loaded.SectionGroups).IsContentComplete);
        Assert.False(loaded.IsContentComplete);
        OneNoteDiagnostic diagnostic = Assert.Single(loaded.Diagnostics);
        Assert.Equal("ONENOTE_TOC_ENTRY_OMITTED", diagnostic.Code);
        Assert.EndsWith("::Group/" + rootName, diagnostic.SourcePath);
        Assert.Equal("ONENOTE_WRITE_INCOMPLETE_NOTEBOOK",
            Assert.Throws<OneNoteFormatException>(() => OneNotePackageWriter.Write(loaded)).Code);

        using var rootReadBack = new MemoryStream(OneNoteTableOfContentsWriter.Write(loaded), writable: false);
        Assert.Equal("Group", Assert.Single(OneNoteNotebookReader.Read(rootReadBack).SectionGroups).Name);
    }

    [Fact]
    public void MissingCurrentPageContentAllowsReadingButBlocksNativeSectionSave() {
        var source = new OneNoteSection {
            Name = "Planning",
            Pages = { new OneNotePage { Title = "Available" }, new OneNotePage { Title = "Unavailable" } }
        };
        OneNoteWriteGraph graph = new OneNoteWriteGraphBuilder().BuildSection(source);
        OneNoteWriteObjectSpace missingPageSpace = graph.ObjectSpaces.Single(space => space.Id.Equals(source.Pages[1].Id));
        OneNoteWriteObject manifest = missingPageSpace.Objects.Single(item => item.Jcid == OneNoteSchema.JcidPageManifestNode);
        OneNoteWriteProperty[] remainingProperties = manifest.Properties
            .Where(property => property.RawId != OneNoteSchema.ContentChildNodes)
            .ToArray();
        missingPageSpace.Objects[missingPageSpace.Objects.IndexOf(manifest)] =
            new OneNoteWriteObject(manifest.Id, manifest.Jcid, remainingProperties);

        using var input = new MemoryStream(OneNoteRevisionStoreWriter.Write(graph), writable: false);
        using OneNoteSection loaded = OneNoteSection.Load(input);
        Assert.Equal("Available", Assert.Single(loaded.Pages).Title);
        Assert.False(loaded.IsContentComplete);
        Assert.Equal("ONENOTE_SECTION_PAGE_OMITTED", Assert.Single(loaded.Diagnostics).Code);
        Assert.Equal("ONENOTE_WRITE_INCOMPLETE_SECTION",
            Assert.Throws<OneNoteFormatException>(() => loaded.ToBytes()).Code);
    }

    [Fact]
    public void DuplicateCurrentPageReferencesKeepTheSectionComplete() {
        var source = new OneNoteSection { Name = "Planning", Pages = { new OneNotePage { Title = "Current" } } };
        OneNoteWriteGraph graph = new OneNoteWriteGraphBuilder().BuildSection(source);
        OneNoteWriteObjectSpace sectionSpace = graph.ObjectSpaces.Single(space => space.Id.Equals(graph.RootObjectSpaceId));
        OneNoteWriteObject series = sectionSpace.Objects.Single(item => item.Jcid == OneNoteSchema.JcidPageSeriesNode);
        OneNoteWriteProperty pageReferences = series.Properties.Single(property => property.RawId == OneNoteSchema.ChildGraphSpaceElementNodes);
        OneNoteExtendedGuid pageId = Assert.Single(pageReferences.References);
        OneNoteWriteProperty duplicateRefs = new OneNoteWriteProperty(
            pageReferences.RawId, references: new[] { pageId, pageId }, referenceKind: pageReferences.ReferenceKind);
        sectionSpace.Objects[sectionSpace.Objects.IndexOf(series)] = new OneNoteWriteObject(
            series.Id, series.Jcid, series.Properties.Select(property => ReferenceEquals(property, pageReferences) ? duplicateRefs : property));

        using var input = new MemoryStream(OneNoteRevisionStoreWriter.Write(graph), writable: false);
        using OneNoteSection loaded = OneNoteSection.Load(input);
        Assert.True(loaded.IsContentComplete);
        using var saved = new MemoryStream(loaded.ToBytes(), writable: false);
        using OneNoteSection reopened = OneNoteSection.Load(saved);
        Assert.Equal("Current", Assert.Single(reopened.Pages).Title);
    }

    private static byte[] WriteToc(string name, params string[] entries) {
        OneNoteWriteGraph graph = new OneNoteWriteGraphBuilder().BuildTableOfContents(
            Guid.NewGuid(), Guid.Empty, name,
            entries.Select((entry, index) => new OneNoteTocWriteEntry(Guid.NewGuid(), entry, (uint)index, null)),
            null, null);
        return OneNoteRevisionStoreWriter.Write(graph);
    }
}
