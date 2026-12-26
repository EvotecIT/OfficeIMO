using OfficeIMO.Email;
using System.Text;

namespace OfficeIMO.Email.Store.Tests;

public sealed class FastTransferMessageTests {
    private static readonly Guid PropertySet = new("AABECB44-0283-4AD4-AE07-3A4B359A18E9");

    [Fact]
    public void Floating_time_read_as_ole_date_encodes_for_msg() {
        var property = new MapiProperty(0x8001, MapiPropertyType.FloatingTime, 45000.25);
        Assert.Equal(BitConverter.GetBytes(45000.25), MsgValueWriter.EncodeScalar(property));
    }

    [Fact]
    public void Synthetic_message_preserves_mapi_subobjects_and_named_properties_through_pst_resume() {
        FastTransferMessage message = FastTransferMessage.Load(new MemoryStream(CreateMessage()),
            new FastTransferLoadOptions { String8CodePage = 1250 });
        EmailDocument projection = message.ToEmailDocument();
        Assert.Equal("Raport Łódź", projection.Subject);
        Assert.Equal("Ł", Assert.Single(projection.Recipients).Address.DisplayName);
        Assert.Equal("<p>Ł</p>", projection.Body.Html);
        EmailAttachment projectedFile = Assert.Single(projection.Attachments, a => a.FileName == "notes.bin");
        Assert.True(projectedFile.IsInline);
        Assert.True(projectedFile.IsContactPhoto);
        Assert.Equal("notes@fixture", projectedFile.ContentId);
        Assert.Equal("Nested", Assert.Single(projection.Attachments, a => a.EmbeddedDocument != null).EmbeddedDocument!.Subject);

        string directory = Path.Combine(Path.GetTempPath(), "officeimo-fx-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        string path = Path.Combine(directory, "transfer.pst");
        string checkpoint = Path.Combine(directory, "transfer.checkpoint");
        try {
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path,
                new EmailStorePstWriterOptions { CheckpointPath = checkpoint })) {
                EmailStoreFolderId folder = writer.AddFolder("Imported");
                // A recognized message-class property ID with an incorrect integer type.
                byte[] wrongType = { 0x03, 0x00, 0x0C, 0x40, 0x03, 0x00, 0x1A, 0x00,
                    0x01, 0x00, 0x00, 0x00, 0x03, 0x00, 0x0D, 0x40 };
                FastTransferMessage invalidItem = FastTransferMessage.Load(new MemoryStream(wrongType));
                Assert.Throws<InvalidDataException>(() => writer.AddFastTransferItem(folder, invalidItem).Value);
                writer.AddFastTransferItem(folder, message);
                writer.Checkpoint();
            }
            using (EmailStorePstWriter writer = EmailStorePstWriter.Resume(checkpoint)) {
                Assert.Equal(1, writer.Complete().ItemCount);
            }
            using var store = EmailStore.Open(path, new EmailStoreReaderOptions { RetainAttachmentContent = true });
            EmailDocument item = store.ReadItem(Assert.Single(store.EnumerateItems())).Document;
            Assert.Equal("Raport Łódź", item.Subject);
            Assert.Equal("<p>Ł</p>", item.Body.Html);
            Assert.Equal(1, item.MapiProperties.Single(p => p.PropertyTag == 0x12340003).Value);
            Assert.Equal(0x10, item.MapiProperties.Single(p => p.PropertyTag == 0x0E070003).Value);
            Assert.Equal(0, item.MapiProperties.Single(p => p.PropertyTag == 0x0E170003).Value);
            Assert.Contains(item.MapiProperties, p => p.PropertyTag == 0x30070040);
            Assert.Contains(item.MapiProperties, p => p.PropertyTag == 0x30080040);
            MapiProperty named = Assert.Single(item.MapiProperties, p => p.Name?.Name == "Labels");
            Assert.Equal(PropertySet, named.Name!.PropertySet);
            Assert.Equal(new[] { "red", "bleu" }, Assert.IsType<string[]>(named.Value));
            EmailRecipient recipient = Assert.Single(item.Recipients);
            Assert.Equal("ok@example.test", recipient.Address.Address);
            Assert.Equal("Ł", recipient.Address.DisplayName);
            MapiProperty rowName = Assert.Single(recipient.MapiProperties, p => p.Name?.LocalId == 0x8034);
            Assert.Equal(PropertySet, rowName.Name!.PropertySet);
            Assert.Equal(true, rowName.Value);
            EmailAttachment file = Assert.Single(item.Attachments, a => a.FileName == "notes.bin");
            Assert.Equal(new byte[] { 0xFF, 0x03, 0x00, 0x0C, 0x40 }, file.Content);
            Assert.Equal(2, file.MapiProperties.Single(p => p.PropertyTag == 0x12340003).Value);
            Assert.Equal(-1, file.MapiProperties.Single(p => p.PropertyTag == 0x370B0003).Value);
            Assert.Equal(0x205, file.MapiProperties.Single(p => p.PropertyTag == 0x0E210003).Value);
            Assert.Equal(true, file.MapiProperties.Single(p => p.PropertyTag == 0x7FFF000B).Value);
            EmailDocument nested = Assert.Single(item.Attachments, a => a.EmbeddedDocument != null).EmbeddedDocument!;
            Assert.Equal("Nested", nested.Subject);
            Assert.Equal(3, nested.MapiProperties.Single(p => p.PropertyTag == 0x12340003).Value);
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public void Load_reports_once_and_stays_silent_when_the_transfer_is_malformed() {
        var reports = new List<OfficeConversionReport>();
        var options = new FastTransferLoadOptions { OnReport = reports.Add };
        byte[] source = CreateMessage();

        FastTransferMessage.Load(new MemoryStream(source), options);
        Assert.Throws<InvalidDataException>(() =>
            FastTransferMessage.Load(new MemoryStream(source, 0, source.Length - 1), options));

        Assert.Equal(1, Assert.Single(reports).ItemsWritten);
    }

    [Fact]
    public void Rejects_truncation_trailing_data_and_excessive_sizes_before_returning_an_item() {
        byte[] source = CreateMessage();
        byte[] truncated = source.Take(source.Length - 1).ToArray();
        Assert.Throws<InvalidDataException>(() => FastTransferMessage.Load(new MemoryStream(truncated)));
        Assert.Throws<InvalidDataException>(() => FastTransferMessage.Load(new MemoryStream(source.Concat(new byte[] { 1 }).ToArray())));
        Assert.Throws<InvalidDataException>(() => FastTransferMessage.Load(new MemoryStream(source),
            new FastTransferLoadOptions { MaxNestedMessageDepth = 0 }));
        Assert.Throws<InvalidDataException>(() => FastTransferMessage.Load(new MemoryStream(source),
            new FastTransferLoadOptions { MaxMultiValueElements = 1 }));

        // A Unicode property with an advertised length just over the default 64 MiB limit.
        byte[] overlong = { 0x03, 0x00, 0x0C, 0x40, 0x1F, 0x00, 0x37, 0x00, 0x01, 0x00, 0x00, 0x04 };
        InvalidDataException failure = Assert.Throws<InvalidDataException>(
            () => FastTransferMessage.Load(new MemoryStream(overlong)));
        Assert.Contains("property byte limit", failure.Message);

        byte[] serverId = { 0x03, 0x00, 0x0C, 0x40, 0xFB, 0x00, 0x34, 0x12, 0x02, 0x00,
            0x00, 0x42, 0x03, 0x00, 0x0D, 0x40 };
        Assert.Contains("property byte limit", Assert.Throws<InvalidDataException>(() =>
            FastTransferMessage.Load(new MemoryStream(serverId),
                new FastTransferLoadOptions { MaxValueBytes = 1 })).Message);
    }

    private static byte[] CreateMessage() {
        // MS-OXCFXICS 2.2.4.1 and 2.2.4.2. The fixture writes wire tags and little-endian lengths
        // independently of the parser and the PST writer.
        using var buffer = new MemoryStream();
        using var wire = new BinaryWriter(buffer, Encoding.UTF8, leaveOpen: true);
        wire.Write(0x400C0003u);
        WriteUnicode(wire, 0x001A001F, "IPM.Note");
        WriteUnicode(wire, 0x0037001F, "Raport Łódź");
        wire.Write(0x3FFD0003u);
        wire.Write(1252);
        wire.Write(0x3FDE0003u);
        wire.Write(65001);
        wire.Write(0x10130102u);
        WriteBytes(wire, Encoding.UTF8.GetBytes("<p>Ł</p>"));
        wire.Write(0x0E070003u);
        wire.Write(0);
        wire.Write(0x12340003u);
        wire.Write(1);
        wire.Write(0x8ACE101Fu);
        wire.Write(PropertySet.ToByteArray());
        wire.Write((byte)1);
        wire.Write(Encoding.Unicode.GetBytes("Labels\0"));
        wire.Write(2);
        WriteBytes(wire, Encoding.Unicode.GetBytes("red\0"));
        WriteBytes(wire, Encoding.Unicode.GetBytes("bleu\0"));

        wire.Write(0x40160003u);
        wire.Write(0x0E12000Du);
        wire.Write(0x40030003u);
        wire.Write(0x0C150003u);
        wire.Write(1);
        WriteUnicode(wire, 0x3003001F, "ok@example.test");
        wire.Write(0x3001001Eu);
        WriteBytes(wire, new byte[] { 0xA3, 0 }); // Ł in the 1250 transfer connection code page.
        wire.Write(0x8ACF000Bu);
        wire.Write(PropertySet.ToByteArray());
        wire.Write((byte)0);
        wire.Write(0x8034u);
        wire.Write((ushort)1);
        wire.Write(0x40040003u);

        wire.Write(0x40160003u);
        wire.Write(0x0E13000Du);
        wire.Write(0x40000003u);
        wire.Write(0x0E210003u);
        wire.Write(0);
        wire.Write(0x37050003u);
        wire.Write(1);
        WriteUnicode(wire, 0x3707001F, "notes.bin");
        WriteUnicode(wire, 0x3712001F, "<notes@fixture>");
        wire.Write(0x37140003u);
        wire.Write(4);
        wire.Write(0x7FFF000Bu);
        wire.Write((ushort)1);
        wire.Write(0x12340003u);
        wire.Write(2);
        wire.Write(0x37010102u);
        WriteBytes(wire, new byte[] { 0xFF, 0x03, 0x00, 0x0C, 0x40 });
        wire.Write(0x400E0003u);

        wire.Write(0x40000003u);
        wire.Write(0x0E210003u);
        wire.Write(1);
        wire.Write(0x37050003u);
        wire.Write(5);
        wire.Write(0x40010003u);
        WriteUnicode(wire, 0x001A001F, "IPM.Note");
        WriteUnicode(wire, 0x0037001F, "Nested");
        wire.Write(0x12340003u);
        wire.Write(3);
        wire.Write(0x40020003u);
        wire.Write(0x400E0003u);
        wire.Write(0x400D0003u);
        return buffer.ToArray();
    }

    private static void WriteUnicode(BinaryWriter writer, uint tag, string value) {
        writer.Write(tag);
        WriteBytes(writer, Encoding.Unicode.GetBytes(value + "\0"));
    }

    private static void WriteBytes(BinaryWriter writer, byte[] bytes) {
        writer.Write(bytes.Length);
        writer.Write(bytes);
    }
}
