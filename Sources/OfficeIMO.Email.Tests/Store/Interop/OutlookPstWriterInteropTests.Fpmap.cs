using OfficeIMO.Email;
using System.Security.Cryptography;

namespace OfficeIMO.Email.Store.Tests;

public sealed partial class OutlookPstWriterInteropTests {
    [ScanPstInteropFact(largeStore: true)]
    public void Generated_multi_gigabyte_pst_with_a_free_page_map_passes_scanpst() {
        ScanWithoutRepair("free-page-map", WriteFreePageMapStore, scanTimeoutMilliseconds: 600_000);
    }

    private static void WriteFreePageMapStore(string path) {
        const long firstFreePageMap = 0x7C004800;
        const int attachmentBytes = 32 * 1024 * 1024;
        const int messageCount = 64;
        var payload = new byte[attachmentBytes];
        new Random(4050).NextBytes(payload);
        string checkpoint = path + ".checkpoint";
        try {
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path,
                new EmailStorePstWriterOptions { CheckpointPath = checkpoint })) {
                EmailStoreFolderId folder = writer.AddFolder("FPMap boundary");
                for (int index = 0; index < messageCount; index++) {
                    var document = EmailDocument.Create().Subject($"Synthetic FPMap {index:D2}").MessageClass("IPM.Note");
                    document.Body.Text = $"Synthetic body {index:D2}";
                    document.AddAttachment(new EmailAttachment {
                        FileName = "payload.bin", Content = payload, Length = payload.Length
                    });
                    writer.AddItem(folder, document);
                }
                writer.Checkpoint();
            }

            using EmailStorePstWriter resumed = EmailStorePstWriter.Resume(checkpoint);
            Assert.Equal(messageCount, resumed.Complete().ItemsWritten);
        } finally {
            EmailStorePstWriter.DeleteCheckpoint(checkpoint);
        }

        using (FileStream input = File.OpenRead(path)) {
            Assert.True(input.Length >= firstFreePageMap + 512);
            byte[] map = PstBinary.ReadAt(input, firstFreePageMap, 512);
            Assert.Equal(0x85, map[496]);
            Assert.Equal(0x85, map[497]);
            Assert.Equal(0, EmailBinary.ReadUInt16(map, 498));
            Assert.Equal(PstCrc32.Compute(map, 0, 496), EmailBinary.ReadUInt32(map, 500));
            Assert.Equal((ulong)firstFreePageMap, EmailBinary.ReadUInt64(map, 504));
            byte[] amap = PstBinary.ReadAt(input, firstFreePageMap - 1024, 512);
            Assert.Equal(0xFF, amap[2]);  // The AMap reserves all eight FPMap slots.
        }

        using EmailStore session = EmailStore.Open(path,
            new EmailStoreReaderOptions { RetainAttachmentContent = false });
        EmailStoreItemReference[] items = session.EnumerateItems().ToArray();
        Assert.Equal(messageCount, items.Length);
        EmailStoreItemReference last = Assert.Single(items, item => session.ReadSummary(item).Subject == "Synthetic FPMap 63");
        EmailDocument reopened = session.ReadItem(last).Document;
        Assert.Equal("Synthetic body 63", reopened.Body.Text);
        EmailAttachment attachment = Assert.Single(reopened.Attachments);
        Assert.Equal(attachmentBytes, attachment.Length);
        using Stream content = attachment.OpenContentStream();
        using SHA256 sha = SHA256.Create();
        Assert.Equal(sha.ComputeHash(payload), sha.ComputeHash(content));
    }
}
