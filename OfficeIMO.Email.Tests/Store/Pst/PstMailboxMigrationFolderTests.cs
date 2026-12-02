namespace OfficeIMO.Email.Store.Tests;

public sealed class PstMailboxMigrationFolderTests {
    [Fact]
    public void MigrationReusesOneNodeScanAcrossMissingContentsTablesAndKeepsFolderOrder() {
        using var source = new MemoryStream(PstTestFileBuilder.Create(includeFallbackArchive: true));
        // The budget allows finding three absent tables and a shared scan, but not a full scan per folder.
        using EmailStoreSession session = EmailStoreSession.Open(source, "fallback.pst",
            new EmailStoreReaderOptions(maxNodeCount: 72));
        var root = new EmailStoreFolderId("pst:00000122");
        var inbox = new EmailStoreFolderId("pst:00008022");
        var archive = new EmailStoreFolderId("pst:00008042");
        session.SetPstMailboxMigrationFolders(new[] { root, inbox, archive }, CancellationToken.None);

        Assert.Empty(session.EnumerateItems(root));
        Assert.Equal(new[] { "pst:00008004", "pst:00008044" },
            session.EnumerateItems(inbox).Select(item => item.Id));
        Assert.Equal("pst:00008024", Assert.Single(session.EnumerateItems(archive)).Id);

        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();
        Assert.Throws<OperationCanceledException>(() =>
            session.EnumerateItems(archive, cancellationToken: cancellation.Token).ToArray());
    }
}
