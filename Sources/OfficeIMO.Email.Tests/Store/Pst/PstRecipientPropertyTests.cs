namespace OfficeIMO.Email.Store.Tests;

public sealed class PstRecipientPropertyTests {
    [Fact]
    public void ReopensAdditionalRecipientPropertiesOnlyOnTheirSourceRow() {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-recipient-properties-" + Guid.NewGuid().ToString("N") + ".pst");
        try {
            var document = new EmailDocument { Subject = "Recipient properties", MessageClass = "IPM.Note" };
            var first = new EmailRecipient(EmailRecipientKind.To, new EmailAddress("one@example.test"));
            first.MapiProperties.Add(new MapiProperty(0x0E0F, MapiPropertyType.Boolean, true));
            first.MapiProperties.Add(new MapiProperty(0x3A20, MapiPropertyType.Unicode, "First"));
            var named = new MapiNamedProperty(new Guid("3cd8c827-9c40-47a2-b4d9-78aa78e657c7"), 0x9001);
            first.MapiProperties.Add(new MapiProperty(0x8001, MapiPropertyType.Binary, new byte[] { 1, 2, 3 }, name: named));
            var second = new EmailRecipient(EmailRecipientKind.Cc, new EmailAddress("two@example.test"));
            second.MapiProperties.Add(new MapiProperty(0x5FFD, MapiPropertyType.Integer32, 123));
            document.Recipients.Add(first);
            document.Recipients.Add(second);
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path)) {
                writer.AddItem(writer.AddFolder("Inbox"), document);
                writer.Complete();
            }

            using EmailStoreSession session = EmailStoreSession.Open(path);
            IList<EmailRecipient> recipients = session.ReadItem(Assert.Single(session.EnumerateItems())).Document.Recipients;
            Assert.Collection(recipients,
                recipient => {
                    Assert.True(recipient.MapiProperties.GetNullableMapiValue(MapiKnownProperties.PidTag.Responsibility));
                    Assert.Equal("First", recipient.MapiProperties.GetMapiValue<string>(0x3A20));
                    Assert.Equal(new byte[] { 1, 2, 3 },
                        recipient.MapiProperties.GetMapiValue<byte[]>(named.PropertySet, named.LocalId!.Value));
                    Assert.DoesNotContain(recipient.MapiProperties, property => property.PropertyId == 0x5FFD);
                },
                recipient => {
                    Assert.Equal(123, recipient.MapiProperties.GetMapiValue<int>(0x5FFD));
                    Assert.DoesNotContain(recipient.MapiProperties, property => property.PropertyId == 0x3A20);
                });
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }
    }
}
