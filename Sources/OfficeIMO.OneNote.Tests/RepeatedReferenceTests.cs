using System.Text;

namespace OfficeIMO.OneNote.Tests;

public sealed class RepeatedReferenceTests {
    private static readonly Guid Identifier = new Guid("5D0B7F3A-6E1C-4D52-9A87-1B2C3D4E5F60");

    [Fact]
    public void ContentReferencedTwiceAtEveryLevelIsPlacedOnce() {
        OneNoteWriteGraph graph = BuildPage(out OneNoteWriteObjectSpace space);
        const int levels = 48;
        for (uint level = 1; level <= levels; level++) {
            space.Objects.Add(level == levels
                ? new OneNoteWriteObject(Id(level), OneNoteSchema.JcidRichTextNode, new[] { Text("Leaf") })
                : new OneNoteWriteObject(Id(level), OneNoteSchema.JcidOutlineNode, new[] { Children(Id(level + 1), Id(level + 1)) }));
        }
        SetPageChildren(space, Id(1));

        using OneNoteSection loaded = OneNoteSection.Load(new MemoryStream(OneNoteRevisionStoreWriter.Write(graph)));

        OneNotePage page = Assert.Single(loaded.Pages);
        Assert.Equal(levels, OneNoteElementTraversal.Enumerate(page).Count());
        Assert.Equal("Leaf", Assert.Single(Assert.Single(OneNoteElementTraversal.Enumerate(page).OfType<OneNoteParagraph>()).Runs).Text);
        Assert.Contains(loaded.Diagnostics, item => item.Code == "ONENOTE_REPEATED_CONTENT" &&
            item.LossKind == global::OfficeIMO.OfficeConversionLossKind.Omission);
        Assert.False(loaded.IsContentComplete);
    }

    [Fact]
    public void VersionsThatRepeatALargePageStopAtTheObjectLimit() {
        OneNoteWriteGraph graph = BuildPage(out OneNoteWriteObjectSpace space);
        OneNoteExtendedGuid[] texts = Enumerable.Range(1, 100).Select(index => Id((uint)index)).ToArray();
        foreach (OneNoteExtendedGuid text in texts) space.Objects.Add(new OneNoteWriteObject(text, OneNoteSchema.JcidRichTextNode, new[] { Text("Line") }));
        SetPageChildren(space, texts);
        AddDependentVersions(graph, space, 50);
        byte[] data = OneNoteRevisionStoreWriter.Write(graph);

        using (OneNoteSection loaded = OneNoteSection.Load(new MemoryStream(data))) {
            Assert.Equal(50, Assert.Single(loaded.Pages).VersionHistory.Count);
        }
        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            OneNoteSection.Load(new MemoryStream(data), new OneNoteLoadOptions { MaxObjects = 1000 }));
        Assert.Equal("ONENOTE_MATERIALIZED_OBJECT_LIMIT", exception.Code);
        Assert.Equal(nameof(OneNoteLoadOptions.MaxObjects), exception.LimitName);
    }

    [Fact]
    public void ObjectsThatAllUseTheSameFileBytesAreRejected() {
        OneNoteWriteGraph graph = BuildPage(out OneNoteWriteObjectSpace space);
        OneNoteExtendedGuid[] texts = Enumerable.Range(1, 100).Select(index => Id((uint)index)).ToArray();
        foreach (OneNoteExtendedGuid text in texts) {
            space.Objects.Add(new OneNoteWriteObject(text, OneNoteSchema.JcidRichTextNode, new[] { Text(text.Value == 1 ? new string('x', 20000) : "Line") }));
        }
        SetPageChildren(space, texts);
        byte[] data = OneNoteRevisionStoreWriter.Write(graph);
        OneNoteFileNode[] nodes = OneNoteRevisionStore.Load(new MemoryStream(data)).Objects
            .Where(item => item.Id.Identifier == Identifier).Select(item => item.DeclarationNode).ToArray();
        OneNoteFileNode large = nodes.Single(node => node.ChunkLength > 20000);
        // The chunk reference follows the four-byte node header.
        foreach (OneNoteFileNode node in nodes) Array.Copy(data, large.FileOffset + 4, data, node.FileOffset + 4, large.ChunkEncodedLength);

        OfficeInvalidFileException exception = Assert.Throws<OfficeInvalidFileException>(() => OneNoteSection.Load(new MemoryStream(data)));

        Assert.Equal("ONENOTE_SHARED_CHUNKS", exception.Code);
    }

    [Fact]
    public void SectionListedTwiceInAPackageIsLoadedOnce() {
        var section = OneNoteSection.Create().Name("Notes");
        section.AddPage(new OneNotePage { Title = "Only page" });
        OneNoteWriteGraph toc = new OneNoteWriteGraphBuilder().BuildTableOfContents(
            Guid.NewGuid(), Guid.Empty, "Open Notebook.onetoc2",
            new[] { 0U, 1U }.Select(order => new OneNoteTocWriteEntry(Guid.NewGuid(), "Notes.one", order, null)),
            null,
            null);
        byte[] package = OneNoteCabinetArchiveWriter.Write(new[] {
            new OneNoteCabinetEntry("Open Notebook.onetoc2", OneNoteRevisionStoreWriter.Write(toc)),
            new OneNoteCabinetEntry("Notes.one", section.ToBytes())
        }, long.MaxValue);

        OneNoteNotebook loaded = OneNotePackageReader.Read(new MemoryStream(package));

        Assert.Equal(new[] { 1, 0 }, loaded.Sections.Select(item => item.Pages.Count));
        Assert.Contains(loaded.Diagnostics, item => item.Code == "ONENOTE_TOC_SECTION_REPEATED");
        Assert.False(loaded.IsContentComplete);
    }

    [Fact]
    public void AllRecognitionAlternativesOfAWordSurviveASave() {
        string[] alternatives = Enumerable.Range(0, 1_500).Select(index => "word" + index).ToArray();
        var section = OneNoteSection.Create().Name("Ink");
        var page = new OneNotePage { Title = "Ink" };
        var ink = new OneNoteInk();
        ink.Ink.Add(new global::OfficeIMO.Drawing.OfficeInkStroke { RecognizedText = "word0", RecognitionAlternatives = alternatives, LanguageId = 1033 }
            .AddPoint(0.1, 0.2).AddPoint(0.3, 0.4));
        page.AddDirectContent(ink);
        section.AddPage(page);

        using OneNoteSection loaded = OneNoteSection.Load(new MemoryStream(section.ToBytes()));

        IReadOnlyList<string> kept = Assert.Single(OneNoteElementTraversal.Enumerate(Assert.Single(loaded.Pages)).OfType<OneNoteInk>()).Strokes.Single().RecognitionAlternatives;
        Assert.Equal(alternatives, kept);
        Assert.Throws<NotSupportedException>(() => ((IList<string>)kept)[0] = "changed");
    }

    [Fact]
    public void PasswordProtectedSectionIsSkippedAndTheRestOfTheNotebookIsRead() {
        static byte[] Section(string title) {
            var section = OneNoteSection.Create().Name(title);
            section.AddPage(new OneNotePage { Title = title });
            return section.ToBytes();
        }
        byte[] locked = Section("Locked");
        // The encryption flag follows the role in the revision manifest, after the four-byte node header.
        foreach (OneNoteFileNode node in OneNoteRevisionStore.Load(new MemoryStream(locked)).FileNodeLists.SelectMany(list => list.Nodes)
                     .Where(node => node.Id == OneNoteFileNodeId.RevisionManifestStart6)) locked[node.FileOffset + 4 + 44] = 1;
        OneNoteWriteGraph toc = new OneNoteWriteGraphBuilder().BuildTableOfContents(Guid.NewGuid(), Guid.Empty, "Open Notebook.onetoc2",
            new[] { new OneNoteTocWriteEntry(Guid.NewGuid(), "Locked.one", 0, null), new OneNoteTocWriteEntry(Guid.NewGuid(), "Open.one", 1, null) }, null, null);
        byte[] package = OneNoteCabinetArchiveWriter.Write(new[] {
            new OneNoteCabinetEntry("Open Notebook.onetoc2", OneNoteRevisionStoreWriter.Write(toc)),
            new OneNoteCabinetEntry("Locked.one", locked),
            new OneNoteCabinetEntry("Open.one", Section("Open"))
        }, long.MaxValue);

        OneNoteNotebook loaded = OneNotePackageReader.Read(new MemoryStream(package));

        Assert.Equal("Open", Assert.Single(loaded.Sections.SelectMany(section => section.Pages)).Title);
        Assert.False(loaded.IsContentComplete);
    }

    [Fact]
    public void RecognizedInkIsReadThroughTheShortestPath() {
        var section = OneNoteSection.Create().Name("Ink");
        var page = new OneNotePage { Title = "Ink" };
        var ink = new OneNoteInk();
        ink.Ink.Add(new global::OfficeIMO.Drawing.OfficeInkStroke { RecognizedText = "hello", LanguageId = 1033 }.AddPoint(0.1, 0.2).AddPoint(0.3, 0.4));
        page.AddDirectContent(ink);
        section.AddPage(page);
        OneNoteWriteGraph graph = new OneNoteWriteGraphBuilder().BuildSection(section);
        OneNoteWriteObjectSpace space = graph.ObjectSpaces.Single(item => item.Id.Equals(page.Id));
        OneNoteWriteProperty Recognized(params OneNoteExtendedGuid[] ids) =>
            new OneNoteWriteProperty(OneNoteSchema.RecognizedTextChildNodes, references: ids);
        OneNoteExtendedGuid line = space.Objects.Single(item => item.Jcid == OneNoteSchema.JcidRecognizedTextLine).Id;
        // The first branch reaches the line so late that its word lies past the supported depth.
        for (uint index = 1; index <= 6; index++)
            space.Objects.Add(new OneNoteWriteObject(Id(index), OneNoteSchema.JcidRecognizedTextLine, new[] { Recognized(index == 6 ? line : Id(index + 1)) }));
        SetProperty(space, OneNoteSchema.JcidRecognizedTextRoot, Recognized(Id(1), line));

        using OneNoteSection loaded = OneNoteSection.Load(new MemoryStream(OneNoteRevisionStoreWriter.Write(graph)));

        OneNoteInk result = Assert.Single(OneNoteElementTraversal.Enumerate(Assert.Single(loaded.Pages)).OfType<OneNoteInk>());
        Assert.Equal("hello", Assert.Single(result.Strokes).RecognizedText);
    }

    [Fact]
    public async Task OutlinesNestedInOutlinesAreMeasuredOnceForEachLevel() {
        var section = OneNoteSection.Create().Name("Nested");
        var page = new OneNotePage { Title = "Nested" };
        var outline = new OneNoteOutline();
        page.AddOutline(outline);
        for (int level = 0; level < 60; level++) {
            var child = new OneNoteOutline();
            outline.AddChild(child);
            outline = child;
        }
        var paragraph = new OneNoteParagraph();
        paragraph.AddRun(new OneNoteTextRun { Text = "Leaf" });
        outline.AddChild(paragraph);
        section.AddPage(page);

        // Measuring each level twice would need 2^60 steps.
        Task<int> render = Task.Run(() => section.ToImages().Count);

        Assert.Same(render, await Task.WhenAny(render, Task.Delay(TimeSpan.FromMinutes(1))));
        Assert.Equal(1, await render);
    }

    private static OneNoteWriteGraph BuildPage(out OneNoteWriteObjectSpace space) {
        var section = OneNoteSection.Create().Name("Section");
        var page = new OneNotePage { Title = "Page" };
        section.AddPage(page);
        OneNoteWriteGraph graph = new OneNoteWriteGraphBuilder().BuildSection(section);
        space = graph.ObjectSpaces.Single(item => item.Id.Equals(page.Id));
        return graph;
    }

    private static void AddDependentVersions(OneNoteWriteGraph graph, OneNoteWriteObjectSpace space, int count) {
        OneNoteExtendedGuid historyContext = Id(200);
        OneNoteExtendedGuid historyRoot = Id(201);
        OneNoteExtendedGuid proxy = Id(202);
        OneNoteExtendedGuid[] contexts = Enumerable.Range(0, count).Select(_ => NewId()).ToArray();
        var history = new OneNoteWriteObjectSpace(space.Id, NewId(), historyContext);
        history.Objects.Add(new OneNoteWriteObject(historyRoot, OneNoteSchema.JcidVersionHistoryContent, new[] { Children(proxy) }));
        history.Objects.Add(new OneNoteWriteObject(proxy, OneNoteSchema.JcidVersionProxy, new[] { Contexts(contexts) }));
        history.Roots[1] = historyRoot;
        graph.ObjectSpaces.Add(history);
        SetProperty(space, OneNoteSchema.JcidPageManifestNode, Contexts(historyContext));
        foreach (OneNoteExtendedGuid context in contexts) {
            var version = new OneNoteWriteObjectSpace(space.Id, NewId(), context, space.RevisionId);
            foreach (KeyValuePair<uint, OneNoteExtendedGuid> root in space.Roots) {
                version.Roots[root.Key] = root.Value;
                version.Objects.Add(space.Objects.Single(item => item.Id.Equals(root.Value)));
            }
            graph.ObjectSpaces.Add(version);
        }
    }

    private static void SetPageChildren(OneNoteWriteObjectSpace space, params OneNoteExtendedGuid[] children) =>
        SetProperty(space, OneNoteSchema.JcidPageNode, Children(children));

    private static void SetProperty(OneNoteWriteObjectSpace space, uint jcid, OneNoteWriteProperty value) {
        int index = space.Objects.ToList().FindIndex(item => item.Jcid == jcid);
        OneNoteWriteObject source = space.Objects[index];
        space.Objects[index] = new OneNoteWriteObject(source.Id, source.Jcid, source.Properties
            .Where(property => (property.RawId & 0x03FFFFFFU) != (value.RawId & 0x03FFFFFFU))
            .Concat(new[] { value }));
    }

    private static OneNoteWriteProperty Children(params OneNoteExtendedGuid[] ids) =>
        new OneNoteWriteProperty(OneNoteSchema.ElementChildNodes, references: ids);

    private static OneNoteWriteProperty Contexts(params OneNoteExtendedGuid[] ids) =>
        new OneNoteWriteProperty(OneNoteSchema.VersionHistoryGraphSpaceContextNodes, references: ids, referenceKind: OneNoteWriteReferenceKind.Context);

    private static OneNoteWriteProperty Text(string value) =>
        new OneNoteWriteProperty(0x1C001C22, data: Encoding.Unicode.GetBytes(value));

    private static OneNoteExtendedGuid Id(uint value) => new OneNoteExtendedGuid(Identifier, value, 17);

    private static OneNoteExtendedGuid NewId() => new OneNoteExtendedGuid(Guid.NewGuid(), 1, 17);
}
