namespace OfficeIMO.Email.Store.Tests;

public sealed class PstString8CodePageTests {
    [Fact]
    public void String8PropertiesUseTheMessageCodePageOverTheInternetCodePage() {
        // Japanese Outlook stores ANSI subjects in cp932 and often records the MIME body as UTF-8.
        var properties = new[] {
            new MapiProperty(0x3FDE, MapiPropertyType.Integer32, 65001),
            new MapiProperty(0x3FFD, MapiPropertyType.Integer32, 932)
        };
        byte[] subject = { 0x93, 0xFA, 0x96, 0x7B };

        Assert.Equal("日本", PstPropertyContextReader.DecodeString8(subject, PstPropertyContextReader.ResolveCodePage(properties)));
    }

    [Fact]
    public void AttachmentString8NamesInheritTheMessageCodePage() {
        // Attachment property contexts carry no code-page properties of their own.
        byte[] fileName = { 0x93, 0xFA, 0x96, 0x7B, (byte)'.', (byte)'t', (byte)'x', (byte)'t' };
        using var stream = new MemoryStream(PstTestFileBuilder.Create(ansi: true, attachmentContent: new byte[] { 1, 2, 3 },
            ansiSubject: (Encoding.ASCII.GetBytes("Subject\0"), 65001, 932), string8AttachmentFileName: fileName));
        using EmailStoreSession session = EmailStoreSession.Open(stream, "mailbox.pst");

        EmailDocument document = session.ReadItem(Assert.Single(session.EnumerateItems())).Document;

        Assert.Equal("日本.txt", Assert.Single(document.Attachments).FileName);
    }
}
