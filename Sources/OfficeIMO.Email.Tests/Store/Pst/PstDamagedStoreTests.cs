using System.IO.Compression;

namespace OfficeIMO.Email.Store.Tests;

public sealed class PstDamagedStoreTests {
    public static IEnumerable<object[]> DamagedHeaders() {
        // A Unicode header cut off before its crypt-method byte (offset 513).
        yield return new object[] { "truncated Unicode header", (Func<byte[], byte[]>)(store => store.AsSpan(0, 512).ToArray()) };
        // A node B-tree root offset that does not fit a signed 64-bit stream position.
        yield return new object[] { "root offset beyond the stream range", (Func<byte[], byte[]>)(store => {
            store.AsSpan(224, 8).Fill(0xFF);
            return store;
        }) };
    }

    [Theory]
    [MemberData(nameof(DamagedHeaders))]
    public void OpenRejectsDamagedUnicodeHeaderAsInvalidData(string description, Func<byte[], byte[]> damage) {
        byte[] store = damage(PstTestFileBuilder.Create());

        var exception = Assert.Throws<OfficeInvalidFileException>(() => {
            using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(store), "mailbox.pst");
            _ = session.EnumerateItems().ToList();
        });
        Assert.False(string.IsNullOrEmpty(exception.Message), description);
        Assert.Equal(OfficeLimitOwners.EmailStore, exception.Owner);
    }

    [Fact]
    public void OpenRejectsNodeEntryBeyondTheStreamRangeAsInvalidData() {
        Assert.Equal(OfficeLimitOwners.EmailStore, Assert.Throws<OfficeInvalidFileException>(() => ReadAll(Fixture("node-entry-overflow.pst.gz"))).Owner);
    }

    [Fact]
    public void OpenKeepsTheFirstOfTwoFoldersWithTheSameNodeId() {
        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(Fixture("duplicate-node-id.pst.gz")), "mailbox.pst");

        Assert.NotEmpty(session.Folders);
        Assert.Equal(session.Folders.Count, session.Folders.Select(folder => folder.Id.Value).Distinct(StringComparer.Ordinal).Count());
    }

    private static IReadOnlyList<EmailStoreDiagnostic> ReadAll(byte[] store) {
        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(store), "mailbox.pst");
        foreach (EmailStoreItemReference reference in session.EnumerateItems()) _ = session.ReadItem(reference);
        return session.Diagnostics.ToList();
    }

    /// <summary>Minimized damaged stores found by fuzzing, stored compressed.</summary>
    private static byte[] Fixture(string name) {
        var assembly = typeof(PstDamagedStoreTests).Assembly;
        string resource = assembly.GetManifestResourceNames().Single(item => item.EndsWith(".Pst." + name, StringComparison.Ordinal));
        using Stream stream = assembly.GetManifestResourceStream(resource)!;
        using var gzip = new GZipStream(stream, CompressionMode.Decompress);
        using var buffer = new MemoryStream();
        gzip.CopyTo(buffer);
        return buffer.ToArray();
    }
}
