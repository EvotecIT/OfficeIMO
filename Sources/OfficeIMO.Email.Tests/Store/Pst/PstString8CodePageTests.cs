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
        using EmailStore session = EmailStore.Open(stream, "mailbox.pst");

        EmailDocument document = session.ReadItem(Assert.Single(session.EnumerateItems())).Document;

        Assert.Equal("日本.txt", Assert.Single(document.Attachments).FileName);
    }

    [Fact]
    public void TextOutsideTheMessageCodePageIsStoredInFull() {
        const string Text = "caf\u00e9 \u0142\u00f3d\u017a";
        var set = new Guid("5B1C7C0E-7C0B-4B6E-9E57-0D2F5B6D1A11");
        MapiProperty[] Strings() => new[] {
            new MapiProperty(0x66AB, MapiPropertyType.String8, Text),
            new MapiProperty(0x66AC, MapiPropertyType.String8, "caf\u00e9"),
            new MapiProperty(0x8000, MapiPropertyType.String8, Text, name: new MapiNamedProperty(set, "Note")),
            new MapiProperty(0x8001, MapiPropertyType.MultipleString8, new object[] { "caf\u00e9", Text }, name: new MapiNamedProperty(set, "Notes"))
        };
        EmailDocument source = EmailDocument.Create().OutlookCodePage(1252).Subject(Text);
        source.Body.Html = "<p>" + Text + "</p>";
        EmailRecipient recipient = source.AddRecipient(EmailRecipientKind.To, new EmailAddress("ann@example.test", Text));
        var attachment = new EmailAttachment { FileName = Text + ".txt", Content = new byte[] { 1 }, Length = 1 };
        foreach (MapiProperty property in Strings()) {
            source.AddMapiProperty(property);
        }
        foreach (MapiProperty property in Strings().Take(3)) {
            recipient.MapiProperties.Add(property);
            attachment.AddMapiProperty(property);
        }
        source.AddAttachment(attachment);

        (EmailDocument stored, IReadOnlyList<EmailDiagnostic> diagnostics) = WriteAndRead(source);

        Assert.DoesNotContain(diagnostics, diagnostic => diagnostic.Severity != OfficeDiagnosticSeverity.Information);
        Assert.Equal(source.Body.Html, stored.Body.Html);
        Assert.Equal(65001, stored.Mapi.GetValueOrDefault(MapiKnownProperties.PidTag.InternetCodepage));
        Assert.Equal(1252, stored.Mapi.GetValueOrDefault(MapiKnownProperties.PidTag.MessageCodepage));
        Assert.Equal(new object[] { "caf\u00e9", Text },
            stored.MapiProperties.Single(property => property.Name?.Name == "Notes").Value);
        EmailRecipient storedRecipient = Assert.Single(stored.Recipients);
        EmailAttachment storedAttachment = Assert.Single(stored.Attachments);
        Assert.Equal(Text, storedRecipient.Address.DisplayName);
        Assert.Equal(Text, storedRecipient.MapiProperties.Single(property => property.PropertyId == 0x39FF).Value);
        Assert.Equal(Text + ".txt", storedAttachment.FileName);
        foreach (IEnumerable<MapiProperty> properties in new IEnumerable<MapiProperty>[] { stored.MapiProperties, storedRecipient.MapiProperties, storedAttachment.MapiProperties }) {
            Assert.Equal(Text, properties.Single(property => property.PropertyId == 0x66AB).Value);
            Assert.Equal("caf\u00e9", properties.Single(property => property.PropertyId == 0x66AC).Value);
            Assert.Equal(Text, properties.Single(property => property.Name?.Name == "Note").Value);
        }
    }

    [Fact]
    public void HtmlThatNoEncodingCanStoreIsReportedAsLost() {
        EmailDocument source = EmailDocument.Create().OutlookCodePage(1252).Subject("Broken");
        source.Body.Html = "<p>\ud83d</p>";

        var exception = Assert.Throws<InvalidOperationException>(() => WriteAndRead(source));

        Assert.Contains("EMAIL_MSG_STRING8_ENCODING_INVALID", exception.Message);
    }

    private static (EmailDocument Stored, IReadOnlyList<EmailDiagnostic> Diagnostics) WriteAndRead(EmailDocument source) {
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".pst");
        try {
            IReadOnlyList<EmailDiagnostic> diagnostics;
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path)) {
                writer.AddItem(writer.AddFolder("Mailbox"), source);
                diagnostics = writer.Complete().NativeDiagnostics;
            }
            using EmailStore session = EmailStore.Open(path);
            return (session.ReadItem(Assert.Single(session.EnumerateItems())).Document, diagnostics);
        } finally {
            File.Delete(path);
        }
    }
}
