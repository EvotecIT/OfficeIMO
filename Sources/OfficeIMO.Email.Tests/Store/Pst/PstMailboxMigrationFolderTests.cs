namespace OfficeIMO.Email.Store.Tests;

public sealed class PstMailboxMigrationFolderTests {
    [Fact]
    public void MigrationReusesOneNodeScanAcrossMissingContentsTablesAndKeepsFolderOrder() {
        using var source = new MemoryStream(PstTestFileBuilder.Create(includeFallbackArchive: true));
        // The budget allows finding three absent tables and a shared scan, but not a full scan per folder.
        using EmailStoreSession session = EmailStoreSession.Open(source, "fallback.pst",
            new EmailStoreReaderOptions { MaxNodeCount = 72 });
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
    public void MigrationCanReadAnEarlyFallbackReferenceWithinTheNodeVisitBudget() {
        using var source = new MemoryStream(PstTestFileBuilder.Create(includeFallbackArchive: true));
        // This permits the current table lookup and first Inbox reference before a full scan would exhaust the budget.
        using EmailStoreSession session = EmailStoreSession.Open(source, "fallback.pst",
            new EmailStoreReaderOptions { MaxNodeCount = 46 });
        var inbox = new EmailStoreFolderId("pst:00008022");
        var archive = new EmailStoreFolderId("pst:00008042");
        session.SetPstMailboxMigrationFolders(new[] { inbox, archive }, CancellationToken.None);

        Assert.Equal("pst:00008004", session.EnumerateItems(EmailStoreEnumerationOptions.ForFolder(inbox)).First().Id.Value);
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
