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
            using EmailStore session = EmailStore.Open(new MemoryStream(store), "mailbox.pst");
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
        using EmailStore session = EmailStore.Open(new MemoryStream(Fixture("duplicate-node-id.pst.gz")), "mailbox.pst");

        Assert.NotEmpty(session.Folders);
        Assert.Equal(session.Folders.Count, session.Folders.Select(folder => folder.Id.Value).Distinct(StringComparer.Ordinal).Count());
    }

    [Theory]
    [InlineData("contents-item-missing.pst.gz")]
    [InlineData("contents-item-listed-twice.pst.gz")]
    public void ADamagedListOfItemsDoesNotStopTheReadersOfAWholeStore(string fixture) {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-damaged-pst-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try {
            using EmailStore session = EmailStore.Open(new MemoryStream(Fixture(fixture)), "mailbox.pst");

            Assert.NotEmpty(session.EnumerateItems());
            _ = session.GetReminders();
            EmailConversationGraph graph = session.BuildConversationGraph();
            Assert.Equal(graph.Nodes.Count, graph.Nodes.Select(node => node.Reference.Id).Distinct().Count());
            // An export in which no message can be read says so.
            Assert.True(Record.Exception(() => session.SaveAsMbox(Path.Combine(root, "out.mbox"))) is null or OfficeConversionException);
            Assert.True(Record.Exception(() => session.SaveAsMessages(Path.Combine(root, "out"))) is null or OfficeConversionException);
            _ = session.SaveAsPst(Path.Combine(root, "out.pst"), new EmailStorePstExportOptions { LossPolicy = OfficeLossPolicy.Report });
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void AContentsRowWhoseItemBelongsToAnotherFolderIsSkippedAndReported() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-damaged-pst-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try {
            string path = Path.Combine(root, "source.pst");
            uint item, folder, other;
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path)) {
                EmailStoreFolderId inbox = writer.AddFolder("Inbox");
                writer.AddItem(inbox, EmailDocument.Create().Subject("First"));
                item = ParseNode(writer.AddItem(inbox, EmailDocument.Create().Subject("Damaged")).Value);
                writer.AddItem(inbox, EmailDocument.Create().Subject("Last"));
                folder = ParseNode(inbox.Value);
                other = ParseNode(writer.AddFolder("Other").Value);
                writer.Complete();
            }
            byte[] store = File.ReadAllBytes(path);
            int patched = 0;
            // The parent node follows the node, data and subnode identifiers of a node index entry.
            for (int offset = 0; offset + 28 <= store.Length; offset += 4) {
                if (BitConverter.ToUInt64(store, offset) != item || BitConverter.ToUInt32(store, offset + 24) != folder) continue;
                BitConverter.GetBytes(other).CopyTo(store, offset + 24);
                patched++;
            }
            Assert.True(patched > 0);

            using EmailStore session = EmailStore.Open(new MemoryStream(store), "mailbox.pst");
            Assert.Equal(new[] { "First", "Last" }, session.Search(new EmailStoreQuery()).Results.Select(match => match.Summary.Subject));
            Assert.Contains(session.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_PST_CONTENTS_ITEM_INCONSISTENT" &&
                diagnostic.HasEstablishedLoss);
            Assert.Equal(2, session.Search(new EmailStoreQuery()).Results.Count);
            Assert.Equal(2, session.SaveAsMbox(Path.Combine(root, "out.mbox")).SucceededCount);
            Assert.Equal(2, session.SaveAsMessages(Path.Combine(root, "out")).SucceededCount);
            Assert.Equal(2, session.SaveAsPst(Path.Combine(root, "out.pst"),
                new EmailStorePstExportOptions { LossPolicy = OfficeLossPolicy.Report }).ConvertedItems);
            Assert.Contains("Damaged", session.EnumerateItems(new EmailStoreScope { IncludeOrphanedItems = true })
                .Select(reference => session.ReadItem(reference).Document.Subject));
        } finally {
            Directory.Delete(root, recursive: true);
        }

        static uint ParseNode(string id) => uint.Parse(id.Substring(4), System.Globalization.NumberStyles.HexNumber,
            System.Globalization.CultureInfo.InvariantCulture);
    }

    private static IReadOnlyList<EmailDiagnostic> ReadAll(byte[] store) {
        using EmailStore session = EmailStore.Open(new MemoryStream(store), "mailbox.pst");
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
