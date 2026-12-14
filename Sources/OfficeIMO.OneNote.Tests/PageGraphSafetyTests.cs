namespace OfficeIMO.OneNote.Tests;

public sealed class PageGraphSafetyTests {
    [Fact]
    public void SharedConflictPageIsRetainedOnlyOnFirstDagBranchAndCanBeRewritten() {
        var section = new OneNoteSection { Name = "Shared conflicts" };
        var current = new OneNotePage { Title = "Current" };
        var first = new OneNotePage { Title = "First", IsConflictPage = true };
        var second = new OneNotePage { Title = "Second", IsConflictPage = true };
        var shared = new OneNotePage { Title = "Shared", IsConflictPage = true };
        first.ConflictPages.Add(shared);
        current.ConflictPages.Add(first);
        current.ConflictPages.Add(second);
        section.Pages.Add(current);

        OneNoteWriteGraph graph = new OneNoteWriteGraphBuilder().BuildSection(section);
        AddConflictReferences(graph, second, shared.Id!);

        OneNoteSection loaded = OneNoteSection.Load(
            new MemoryStream(OneNoteRevisionStoreWriter.Write(graph)),
            new OneNoteLoadOptions { PreserveUnknownData = false });

        OneNotePage loadedCurrent = Assert.Single(loaded.Pages);
        OneNotePage firstShared = Assert.Single(loadedCurrent.ConflictPages[0].ConflictPages);
        Assert.Equal("Shared", firstShared.Title);
        Assert.Empty(loadedCurrent.ConflictPages[1].ConflictPages);

        byte[] rewritten = loaded.ToBytes();
        OneNotePage reopened = Assert.Single(OneNoteSection.Load(new MemoryStream(rewritten)).Pages);
        Assert.Equal("Shared", Assert.Single(reopened.ConflictPages[0].ConflictPages).Title);
        Assert.Empty(reopened.ConflictPages[1].ConflictPages);
    }

    [Fact]
    public void CyclicConflictReferenceIsPrunedAndCanBeRewritten() {
        var section = new OneNoteSection { Name = "Cyclic conflicts" };
        var current = new OneNotePage { Title = "Current" };
        var conflict = new OneNotePage { Title = "Conflict", IsConflictPage = true };
        current.ConflictPages.Add(conflict);
        section.Pages.Add(current);
        OneNoteWriteGraph graph = new OneNoteWriteGraphBuilder().BuildSection(section);
        AddConflictReferences(graph, conflict, current.Id!);

        OneNoteSection loadedSection = OneNoteSection.Load(
            new MemoryStream(OneNoteRevisionStoreWriter.Write(graph)),
            new OneNoteLoadOptions { PreserveUnknownData = false });

        OneNotePage loaded = Assert.Single(loadedSection.Pages);
        Assert.Empty(Assert.Single(loaded.ConflictPages).ConflictPages);
        OneNotePage reopened = Assert.Single(OneNoteSection.Load(
            new MemoryStream(loadedSection.ToBytes())).Pages);
        Assert.Empty(Assert.Single(reopened.ConflictPages).ConflictPages);
    }

    [Fact]
    public void DuplicateVersionContextReferenceIsPrunedAndCanBeRewritten() {
        var section = new OneNoteSection { Name = "Duplicate history" };
        var current = new OneNotePage { Title = "Current" };
        current.VersionHistory.Add(new OneNotePage { Title = "Earlier", IsVersionHistoryPage = true });
        section.Pages.Add(current);
        OneNoteWriteGraph graph = new OneNoteWriteGraphBuilder().BuildSection(section);
        ReplaceProxyVersionContexts(graph, context => new[] { context, context });

        OneNoteSection loadedSection = OneNoteSection.Load(
            new MemoryStream(OneNoteRevisionStoreWriter.Write(graph)),
            new OneNoteLoadOptions { PreserveUnknownData = false });

        OneNotePage loaded = Assert.Single(loadedSection.Pages);
        Assert.Equal("Earlier", Assert.Single(loaded.VersionHistory).Title);
        OneNotePage reopened = Assert.Single(OneNoteSection.Load(
            new MemoryStream(loadedSection.ToBytes())).Pages);
        Assert.Equal("Earlier", Assert.Single(reopened.VersionHistory).Title);
    }

    [Fact]
    public void StaleVersionFlagWithoutHistoryLinkKeepsSectionWritable() {
        var source = new OneNoteSection { Name = "Removed history" };
        var current = new OneNotePage { Title = "Current" };
        source.Pages.Add(current);
        OneNoteWriteGraph graph = new OneNoteWriteGraphBuilder().BuildSection(source);
        AdvertiseVersionPages(graph, current);
        using var native = new MemoryStream(OneNoteRevisionStoreWriter.Write(graph));

        using OneNoteSection loaded = OneNoteSection.Load(native);

        Assert.True(loaded.IsContentComplete);
        Assert.Empty(Assert.Single(loaded.Pages).VersionHistory);
        using var rewritten = new MemoryStream(loaded.ToBytes());
        using OneNoteSection reopened = OneNoteSection.Load(rewritten);
        Assert.Equal("Current", Assert.Single(reopened.Pages).Title);
    }

    [Theory]
    [InlineData("conflict page")]
    [InlineData("history container")]
    [InlineData("history container reference")]
    [InlineData("history proxy reference")]
    [InlineData("version context reference")]
    [InlineData("version context with history role")]
    [InlineData("version page")]
    public void MissingRelatedContentKeepsCurrentPageButBlocksNativeSave(string missing) {
        var source = new OneNoteSection { Name = "Related pages" };
        var current = new OneNotePage { Title = "Current" };
        if (missing != "conflict page") {
            current.VersionHistory.Add(new OneNotePage { Title = "Earlier", IsVersionHistoryPage = true });
        }
        source.Pages.Add(current);
        OneNoteWriteGraph graph = new OneNoteWriteGraphBuilder().BuildSection(source);
        var absentContext = new OneNoteExtendedGuid(Guid.NewGuid(), 1, 17);
        switch (missing) {
            case "conflict page":
                AddConflictReferences(graph, current, AddNonPageObjectSpace(graph).Id);
                break;
            case "history container":
                ReplaceVersionHistoryContexts(graph, current, absentContext);
                break;
            case "history container reference":
                ReplaceVersionHistoryContexts(graph, current);
                break;
            case "history proxy reference":
                AdvertiseVersionPages(graph, current);
                RemoveHistoryProxyReferences(graph);
                break;
            case "version context reference":
                ReplaceProxyVersionContexts(graph, _ => Array.Empty<OneNoteExtendedGuid>());
                break;
            case "version context with history role":
                OneNoteExtendedGuid historyContext = HistoryContainer(graph).ContextId!;
                ReplaceProxyVersionContexts(graph, _ => new[] { historyContext });
                break;
            case "version page":
                ReplaceProxyVersionContexts(graph, _ => new[] { absentContext });
                break;
        }
        using var native = new MemoryStream(OneNoteRevisionStoreWriter.Write(graph));

        using OneNoteSection loaded = OneNoteSection.Load(native);

        Assert.Equal("Current", Assert.Single(loaded.Pages).Title);
        Assert.False(loaded.IsContentComplete);
        Assert.Contains(loaded.Diagnostics, diagnostic => diagnostic.Code == "ONENOTE_SECTION_PAGE_OMITTED" &&
            diagnostic.LossKind == global::OfficeIMO.OfficeConversionLossKind.Omission);
        Assert.Equal("ONENOTE_WRITE_INCOMPLETE_SECTION", Assert.Throws<OneNoteFormatException>(() => loaded.ToBytes()).Code);
    }

    [Fact]
    public void RelatedPageDepthLimitFailsBeforeUnboundedRecursion() {
        byte[] data = WriteConflictChain(4);

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            OneNoteSection.Load(new MemoryStream(data), new OneNoteLoadOptions {
                MaxPageRelationshipDepth = 3
            }));

        Assert.Equal("ONENOTE_PAGE_GRAPH_DEPTH", exception.Code);
        Assert.Equal(nameof(OneNoteLoadOptions.MaxPageRelationshipDepth), exception.LimitName);
    }

    [Fact]
    public void DistinctPageGraphNodeLimitBoundsMaterialization() {
        byte[] data = WriteConflictChain(3);

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            OneNoteSection.Load(new MemoryStream(data), new OneNoteLoadOptions {
                MaxPageGraphNodes = 2
            }));

        Assert.Equal("ONENOTE_PAGE_GRAPH_LIMIT", exception.Code);
        Assert.Equal(nameof(OneNoteLoadOptions.MaxPageGraphNodes), exception.LimitName);
    }

    [Fact]
    public void PageGraphLimitsAllowTheExactConfiguredBoundary() {
        byte[] data = WriteConflictChain(3);

        OneNotePage loaded = Assert.Single(OneNoteSection.Load(
            new MemoryStream(data),
            new OneNoteLoadOptions {
                MaxPageGraphNodes = 3,
                MaxPageRelationshipDepth = 3
            }).Pages);

        Assert.Equal("Page 2", Assert.Single(Assert.Single(loaded.ConflictPages).ConflictPages).Title);
    }

    [Fact]
    public void InvalidRelatedSpacesConsumePageGraphBudgetBeforeMaterialization() {
        var section = new OneNoteSection { Name = "Invalid references" };
        var current = new OneNotePage { Title = "Current" };
        section.Pages.Add(current);
        OneNoteWriteGraph graph = new OneNoteWriteGraphBuilder().BuildSection(section);
        OneNoteWriteObjectSpace extraSpace = AddNonPageObjectSpace(graph);
        AddConflictReferences(graph, current, graph.ObjectSpaces[0].Id, extraSpace.Id);

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            OneNoteSection.Load(
                new MemoryStream(OneNoteRevisionStoreWriter.Write(graph)),
                new OneNoteLoadOptions { MaxPageGraphNodes = 2 }));

        Assert.Equal("ONENOTE_PAGE_GRAPH_LIMIT", exception.Code);
        Assert.Equal(nameof(OneNoteLoadOptions.MaxPageGraphNodes), exception.LimitName);
    }

    [Fact]
    public void InvalidVersionHistoryContextsConsumePageGraphBudgetBeforeMaterialization() {
        var section = new OneNoteSection { Name = "Invalid history" };
        var current = new OneNotePage { Title = "Current" };
        current.VersionHistory.Add(new OneNotePage { Title = "Earlier", IsVersionHistoryPage = true });
        section.Pages.Add(current);
        OneNoteWriteGraph graph = new OneNoteWriteGraphBuilder().BuildSection(section);
        ReplaceVersionHistoryContexts(
            graph,
            current,
            new OneNoteExtendedGuid(Guid.NewGuid(), 1, 17),
            new OneNoteExtendedGuid(Guid.NewGuid(), 1, 17));

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            OneNoteSection.Load(
                new MemoryStream(OneNoteRevisionStoreWriter.Write(graph)),
                new OneNoteLoadOptions { MaxPageGraphNodes = 2 }));

        Assert.Equal("ONENOTE_PAGE_GRAPH_LIMIT", exception.Code);
        Assert.Equal(nameof(OneNoteLoadOptions.MaxPageGraphNodes), exception.LimitName);
    }

    private static byte[] WriteConflictChain(int pageCount) {
        var section = new OneNoteSection { Name = "Deep conflicts" };
        var root = new OneNotePage { Title = "Page 0" };
        OneNotePage parent = root;
        for (int index = 1; index < pageCount; index++) {
            var child = new OneNotePage { Title = "Page " + index, IsConflictPage = true };
            parent.ConflictPages.Add(child);
            parent = child;
        }
        section.Pages.Add(root);
        return section.ToBytes();
    }

    private static OneNoteWriteObjectSpace AddNonPageObjectSpace(OneNoteWriteGraph graph) {
        var spaceId = new OneNoteExtendedGuid(Guid.NewGuid(), 1, 17);
        var rootId = new OneNoteExtendedGuid(Guid.NewGuid(), 1, 17);
        var space = new OneNoteWriteObjectSpace(spaceId, new OneNoteExtendedGuid(Guid.NewGuid(), 1, 17));
        space.Objects.Add(new OneNoteWriteObject(rootId, OneNoteSchema.JcidSectionMetadata));
        space.Roots[1] = rootId;
        graph.ObjectSpaces.Add(space);
        return space;
    }

    private static void ReplaceProxyVersionContexts(
        OneNoteWriteGraph graph, Func<OneNoteExtendedGuid, OneNoteExtendedGuid[]> replacement) {
        OneNoteWriteObjectSpace historySpace = HistoryContainer(graph);
        int proxyIndex = historySpace.Objects.ToList().FindIndex(item => item.Jcid == OneNoteSchema.JcidVersionProxy);
        OneNoteWriteObject proxy = historySpace.Objects[proxyIndex];
        OneNoteWriteProperty context = proxy.Properties.Single(property =>
            (property.RawId & 0x03FFFFFFU) == (OneNoteSchema.VersionHistoryGraphSpaceContextNodes & 0x03FFFFFFU));
        OneNoteExtendedGuid contextId = Assert.Single(context.References);
        OneNoteWriteProperty[] properties = proxy.Properties
            .Select(property => ReferenceEquals(property, context)
                ? new OneNoteWriteProperty(
                    context.RawId,
                    references: replacement(contextId),
                    referenceKind: OneNoteWriteReferenceKind.Context,
                    preserveRawId: true)
                : property)
            .ToArray();
        historySpace.Objects[proxyIndex] = new OneNoteWriteObject(proxy.Id, proxy.Jcid, properties);
    }

    private static void RemoveHistoryProxyReferences(OneNoteWriteGraph graph) {
        OneNoteWriteObjectSpace historySpace = HistoryContainer(graph);
        int historyIndex = historySpace.Objects.ToList().FindIndex(item => item.Jcid == OneNoteSchema.JcidVersionHistoryContent);
        OneNoteWriteObject history = historySpace.Objects[historyIndex];
        historySpace.Objects[historyIndex] = new OneNoteWriteObject(history.Id, history.Jcid, history.Properties
            .Where(property => (property.RawId & 0x03FFFFFFU) != (OneNoteSchema.ElementChildNodes & 0x03FFFFFFU))
            .ToArray());
    }

    private static void AdvertiseVersionPages(OneNoteWriteGraph graph, OneNotePage page) {
        OneNoteWriteObjectSpace space = graph.ObjectSpaces.Single(item => item.Id.Equals(page.Id) && item.ContextId == null);
        int index = space.Objects.ToList().FindIndex(item => item.Id.Equals(space.Roots[2]));
        OneNoteWriteObject metadata = space.Objects[index];
        space.Objects[index] = new OneNoteWriteObject(metadata.Id, metadata.Jcid, metadata.Properties
            .Concat(new[] { new OneNoteWriteProperty(OneNoteSchema.HasVersionPages, boolean: true) }));
    }

    private static OneNoteWriteObjectSpace HistoryContainer(OneNoteWriteGraph graph) => graph.ObjectSpaces.Single(space =>
        space.Objects.Any(item => item.Jcid == OneNoteSchema.JcidVersionHistoryContent));

    private static void ReplaceVersionHistoryContexts(
        OneNoteWriteGraph graph,
        OneNotePage page,
        params OneNoteExtendedGuid[] contextIds) {
        OneNoteWriteObjectSpace pageSpace = graph.ObjectSpaces.Single(space =>
            space.Id.Equals(page.Id) && space.ContextId == null);
        int manifestIndex = pageSpace.Objects.ToList().FindIndex(item => item.Jcid == OneNoteSchema.JcidPageManifestNode);
        OneNoteWriteObject manifest = pageSpace.Objects[manifestIndex];
        OneNoteWriteProperty[] properties = manifest.Properties
            .Select(property =>
                (property.RawId & 0x03FFFFFFU) == (OneNoteSchema.VersionHistoryGraphSpaceContextNodes & 0x03FFFFFFU)
                    ? new OneNoteWriteProperty(
                        property.RawId,
                        references: contextIds,
                        referenceKind: OneNoteWriteReferenceKind.Context,
                        preserveRawId: true)
                    : property)
            .ToArray();
        pageSpace.Objects[manifestIndex] = new OneNoteWriteObject(manifest.Id, manifest.Jcid, properties);
    }

    private static void AddConflictReferences(
        OneNoteWriteGraph graph,
        OneNotePage parent,
        params OneNoteExtendedGuid[] childIds) {
        OneNoteWriteObjectSpace parentSpace = graph.ObjectSpaces.Single(space => space.Id.Equals(parent.Id));
        int manifestIndex = parentSpace.Objects.ToList().FindIndex(item => item.Jcid == OneNoteSchema.JcidPageManifestNode);
        OneNoteWriteObject manifest = parentSpace.Objects[manifestIndex];
        OneNoteWriteProperty[] properties = manifest.Properties
            .Where(property => (property.RawId & 0x03FFFFFFU) != (OneNoteSchema.ChildGraphSpaceElementNodes & 0x03FFFFFFU))
            .Concat(new[] {
                new OneNoteWriteProperty(
                    OneNoteSchema.ChildGraphSpaceElementNodes,
                    references: childIds,
                    referenceKind: OneNoteWriteReferenceKind.ObjectSpace)
            })
            .ToArray();
        parentSpace.Objects[manifestIndex] = new OneNoteWriteObject(manifest.Id, manifest.Jcid, properties);
    }
}
