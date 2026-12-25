namespace OfficeIMO.Email.Store.Tests;

public sealed class PstMailboxMigrationFolderTests {
    [Fact]
    public void MigrationReadsFoldersWithoutContentsTablesInFolderOrder() {
        using var source = new MemoryStream(PstTestFileBuilder.Create(includeFallbackArchive: true));
        using EmailStoreSession session = EmailStoreSession.Open(source, "fallback.pst");
        var root = new EmailStoreFolderId("pst:00000122");
        var inbox = new EmailStoreFolderId("pst:00008022");
        var archive = new EmailStoreFolderId("pst:00008042");
        session.SetPstMailboxMigrationFolders(new[] { root, inbox, archive }, CancellationToken.None);

        Assert.Empty(session.EnumerateItems(EmailStoreEnumerationOptions.ForFolder(root)));
        Assert.Equal(new[] { "pst:00008004", "pst:00008044" },
            session.EnumerateItems(EmailStoreEnumerationOptions.ForFolder(inbox)).Select(item => item.Id.Value));
        Assert.Equal("pst:00008024", Assert.Single(session.EnumerateItems(EmailStoreEnumerationOptions.ForFolder(archive))).Id.Value);

        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();
        Assert.Throws<OperationCanceledException>(() =>
            session.EnumerateItems(EmailStoreEnumerationOptions.ForFolder(archive), cancellation.Token).ToArray());
    }

    [Fact]
    public void MigrationScansTheNodesOnceForAllFoldersWithoutContentsTables() {
        const int folderCount = 600;
        string path = Path.Combine(Path.GetTempPath(), "officeimo-fallback-scan-" + Guid.NewGuid().ToString("N") + ".pst");
        try {
            byte[] store;
            using (var pst = new PstWriterFile(path)) {
                var nodes = new List<PstWriterNode> { Node(pst, 0x122, 0x122, "Root") };
                for (uint index = 0; index < folderCount; index++) {
                    uint folder = 0x8002 + index * 0x20;
                    nodes.Add(Node(pst, folder, 0x122, "Folder"));
                    nodes.Add(Node(pst, folder + 2, folder, "Message"));
                }
                PstWriterTreeRoot nbt = pst.WriteNodeTree(nodes);
                pst.FinalizeFile(nbt, pst.WriteBlockTree(), nodes);
            }
            store = File.ReadAllBytes(path);
            using var source = new CountingStream(store);
            // Pages that stay in memory would hide a second scan.
            using EmailStoreSession session = EmailStoreSession.Open(source, "fallback.pst",
                new EmailStoreReaderOptions { MaxCachedBTreePages = 4 });
            EmailStoreFolderId[] folders = session.Folders.Where(folder => folder.Name == "Folder").Select(folder => folder.Id).ToArray();
            session.SetPstMailboxMigrationFolders(folders, CancellationToken.None);
            source.BytesRead = 0;

            Assert.Equal(folderCount, folders.Sum(folder => session.EnumerateItems(EmailStoreEnumerationOptions.ForFolder(folder)).Count()));

            // The node tree has over 80 pages of 512 bytes. Finding one missing table takes a few of them, a scan takes all.
            Assert.True(source.BytesRead < folderCount * 20L * 512, $"The migration read {source.BytesRead} bytes.");
        } finally {
            File.Delete(path);
        }

        static PstWriterNode Node(PstWriterFile file, uint nid, uint parent, string name) {
            PstWriterContextResult context = PstPropertyContextWriter.Write(file, new[] {
                new MapiProperty(nid % 0x20 == 4 ? (ushort)0x0037 : (ushort)0x3001, MapiPropertyType.Unicode, name)
            }, 65001, null, null, null, null, "fallback scan properties");
            return new PstWriterNode(nid, parent, context.DataBid, context.SubnodeBid);
        }
    }

    [Fact]
    public void StoppingAfterOneFallbackReferenceDoesNotCacheAnIncompleteFolderIndex() {
        using var source = new MemoryStream(PstTestFileBuilder.Create(includeFallbackArchive: true));
        using EmailStoreSession session = EmailStoreSession.Open(source, "fallback.pst");
        var inbox = new EmailStoreFolderId("pst:00008022");
        var archive = new EmailStoreFolderId("pst:00008042");
        session.SetPstMailboxMigrationFolders(new[] { inbox, archive }, CancellationToken.None);

        Assert.Equal("pst:00008004", session.EnumerateItems(EmailStoreEnumerationOptions.ForFolder(inbox)).First().Id.Value);

        Assert.Equal("pst:00008024", Assert.Single(session.EnumerateItems(EmailStoreEnumerationOptions.ForFolder(archive))).Id.Value);
        Assert.Equal(new[] { "pst:00008004", "pst:00008044" },
            session.EnumerateItems(EmailStoreEnumerationOptions.ForFolder(inbox)).Select(item => item.Id.Value));
    }
}
