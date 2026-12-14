namespace OfficeIMO.OneNote.Tests;

public sealed class RevisionMaterializationTests {
    [Fact]
    public void PropertySetsDecodeWithTheLimitsInEffectWhenTheStoreWasRead() {
        OneNoteSection section = OneNoteSection.Create();
        var page = new OneNotePage { Title = "Limits" };
        var paragraph = new OneNoteParagraph();
        paragraph.Runs.Add(new OneNoteTextRun { Text = "Body" });
        page.DirectContent.Add(paragraph);
        section.Pages.Add(page);
        byte[] data = section.ToBytes();
        var options = new OneNoteLoadOptions();

        OneNoteRevisionStore store = OneNoteRevisionStoreReader.Read(new MemoryStream(data, false), options);
        options.MaxPropertiesPerObject = 1;
        options.MaxPropertySetDepth = 1;

        int properties = store.Objects.Where(item => item.PropertySet != null).Sum(item => item.PropertySet!.Properties.Count);
        Assert.True(properties > 1);
    }

    [Fact]
    public void LaterRoleDeclarationSelectsIncrementalRevisionForActiveView() {
        OneNoteExtendedGuid objectSpaceId = Id(1);
        OneNoteRevisionManifest original = Revision(10, objectSpaceId, null, 1, 0);
        OneNoteRevisionManifest imported = Revision(11, objectSpaceId, original.Id, 1, 1);
        OneNoteRevisionManifest edited = Revision(12, objectSpaceId, imported.Id, 4, 2);
        edited.AddRoleAssociation(null, 1, 3);

        var emptyRoot = new OneNoteFileNodeList(0, Array.Empty<OneNoteFileNodeListFragment>(), Array.Empty<OneNoteFileNode>());
        var store = new OneNoteRevisionStore(
            new OneNoteFileHeader(),
            emptyRoot,
            new[] { emptyRoot },
            new[] { original, imported, edited },
            Array.Empty<OneNoteRevisionStoreObject>(),
            Array.Empty<OneNoteFileDataStoreObject>());

        OneNoteMaterializedObjectSpace? current = new OneNoteObjectSpaceMaterializer(store).TryGetCurrentSpace(objectSpaceId);

        Assert.NotNull(current);
        Assert.Same(edited, current.Revision);
        Assert.Equal(new[] { original.Id, imported.Id, edited.Id },
            new OneNoteObjectSpaceMaterializer(store).GetRevisionChain(edited).Select(item => item.Id));
    }

    [Fact]
    public void ContextRoleDoesNotReplaceDefaultContextActiveView() {
        OneNoteExtendedGuid objectSpaceId = Id(20);
        OneNoteExtendedGuid contextId = Id(21);
        OneNoteRevisionManifest active = Revision(22, objectSpaceId, null, 1, 0);
        OneNoteRevisionManifest history = Revision(23, objectSpaceId, active.Id, 1, 1, contextId);

        var emptyRoot = new OneNoteFileNodeList(0, Array.Empty<OneNoteFileNodeListFragment>(), Array.Empty<OneNoteFileNode>());
        var store = new OneNoteRevisionStore(
            new OneNoteFileHeader(),
            emptyRoot,
            new[] { emptyRoot },
            new[] { active, history },
            Array.Empty<OneNoteRevisionStoreObject>(),
            Array.Empty<OneNoteFileDataStoreObject>());
        var materializer = new OneNoteObjectSpaceMaterializer(store);

        Assert.Same(active, materializer.TryGetCurrentSpace(objectSpaceId)!.Revision);
        Assert.Same(history, materializer.TryGetSpace(objectSpaceId, contextId)!.Revision);
    }

    [Fact]
    public void EncryptedCurrentRevisionFailsClosedInsteadOfFallingBackToOlderPlaintext() {
        OneNoteExtendedGuid objectSpaceId = Id(30);
        OneNoteRevisionManifest plaintext = Revision(31, objectSpaceId, null, 1, 0);
        OneNoteRevisionManifest encrypted = Revision(32, objectSpaceId, plaintext.Id, 1, 1);
        encrypted.IsEncrypted = true;
        var emptyRoot = new OneNoteFileNodeList(0, Array.Empty<OneNoteFileNodeListFragment>(), Array.Empty<OneNoteFileNode>());
        var store = new OneNoteRevisionStore(
            new OneNoteFileHeader(),
            emptyRoot,
            new[] { emptyRoot },
            new[] { plaintext, encrypted },
            Array.Empty<OneNoteRevisionStoreObject>(),
            Array.Empty<OneNoteFileDataStoreObject>());

        NotSupportedException exception = Assert.Throws<NotSupportedException>(() =>
            new OneNoteObjectSpaceMaterializer(store).TryGetCurrentSpace(objectSpaceId));

        Assert.Contains("ONENOTE_ENCRYPTED_CURRENT_REVISION", exception.Message, StringComparison.Ordinal);
        Assert.Contains("will not be substituted", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void PlaintextCurrentRevisionFailsClosedWhenItsDependencyIsEncrypted() {
        OneNoteExtendedGuid objectSpaceId = Id(40);
        OneNoteRevisionManifest encryptedBase = Revision(41, objectSpaceId, null, 1, 0);
        encryptedBase.IsEncrypted = true;
        OneNoteRevisionManifest plaintextCurrent = Revision(42, objectSpaceId, encryptedBase.Id, 1, 1);
        var emptyRoot = new OneNoteFileNodeList(0, Array.Empty<OneNoteFileNodeListFragment>(), Array.Empty<OneNoteFileNode>());
        var store = new OneNoteRevisionStore(
            new OneNoteFileHeader(),
            emptyRoot,
            new[] { emptyRoot },
            new[] { encryptedBase, plaintextCurrent },
            Array.Empty<OneNoteRevisionStoreObject>(),
            Array.Empty<OneNoteFileDataStoreObject>());

        NotSupportedException exception = Assert.Throws<NotSupportedException>(() =>
            new OneNoteObjectSpaceMaterializer(store).TryGetCurrentSpace(objectSpaceId));

        Assert.Contains("ONENOTE_ENCRYPTED_REVISION_DEPENDENCY", exception.Message, StringComparison.Ordinal);
        Assert.Contains("cannot be materialized safely", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void ObjectReaderTraversesLongFileNodeListChainsWithoutCallStackRecursion() {
        const int depth = 20_000;
        var list = new OneNoteFileNodeList(
            depth,
            Array.Empty<OneNoteFileNodeListFragment>(),
            Array.Empty<OneNoteFileNode>());
        for (int index = depth - 1; index >= 0; index--) {
            var reference = new OneNoteFileNode(
                (ushort)OneNoteFileNodeId.ObjectSpaceManifestListReference,
                4,
                0,
                0,
                OneNoteFileNodeBaseType.FileNodeListReference,
                index,
                null,
                Array.Empty<byte>()) {
                ReferencedFileNodeList = list
            };
            list = new OneNoteFileNodeList(
                (uint)index,
                Array.Empty<OneNoteFileNodeListFragment>(),
                new[] { reference });
        }

        OneNoteRevisionStoreObjectReadResult result = OneNoteRevisionStoreObjectReader.Read(
            new MemoryStream(),
            list,
            0,
            new OneNoteLoadOptions());

        Assert.Empty(result.Revisions);
        Assert.Empty(result.Objects);
        Assert.Empty(result.FileDataObjects);
    }

    private static OneNoteRevisionManifest Revision(
        uint value,
        OneNoteExtendedGuid objectSpaceId,
        OneNoteExtendedGuid? dependencyId,
        uint role,
        int sourceOrder,
        OneNoteExtendedGuid? contextId = null) {
        var revision = new OneNoteRevisionManifest(Id(value)) {
            ObjectSpaceId = objectSpaceId,
            DependencyId = dependencyId,
            Role = role,
            ContextId = contextId
        };
        revision.AddRoleAssociation(contextId, role, sourceOrder);
        return revision;
    }

    private static OneNoteExtendedGuid Id(uint value) => new OneNoteExtendedGuid(
        new Guid("11111111-2222-3333-4444-555555555555"), value, 20);
}
