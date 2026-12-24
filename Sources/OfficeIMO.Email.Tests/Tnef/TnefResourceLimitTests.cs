using OfficeIMO.Email;
using Xunit;

namespace OfficeIMO.Email.Tests;

public sealed class TnefResourceLimitTests {
    [Fact]
    public void RejectsEmbeddedMessagePayloadBeyondTheAttachmentLimit() {
        var child = EmailDocument.Create().Format(EmailFileFormat.Tnef).Subject("embedded");
        child.Body.Text = new string('x', 2048);
        var parent = EmailDocument.Create().Format(EmailFileFormat.Tnef).Subject("parent");
        parent.AddAttachment(new EmailAttachment { FileName = "child.dat", EmbeddedDocument = child });
        byte[] bytes = new EmailDocumentWriter().ToBytes(parent, EmailFileFormat.Tnef);

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            new EmailDocumentReader(new EmailLoadOptions { MaxAttachmentBytes = 512 }).ReadDocument(bytes));

        Assert.Equal(nameof(EmailLoadOptions.MaxAttachmentBytes), exception.LimitName);
        Assert.True(exception.Actual > 512);
    }

    [Fact]
    public void RejectsAttachDataBeforeCopyingAnOversizedAttribute() {
        byte[] bytes = CreateTnefAttachment(new byte[1024]);

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            new EmailDocumentReader(new EmailLoadOptions {
                MaxAttachmentBytes = 512,
                IncludeAttachmentContent = false
            }).ReadDocument(bytes));

        Assert.Equal(nameof(EmailLoadOptions.MaxAttachmentBytes), exception.LimitName);
        Assert.Equal(1024, exception.Actual);
    }

    [Fact]
    public void RejectsMapiValueBeforeCopyingBeyondTheDecodedPropertyLimit() {
        byte[] properties = TnefMapiCodec.WriteProperties(new[] {
            new MapiProperty(0x66AA, MapiPropertyType.Binary, new byte[1024])
        }, 1252, new List<EmailDiagnostic>(), "tnef/mapi");
        byte[] bytes = CreateTnef((TnefAttributeLevel.Message, TnefConstants.MessageProperties, properties));

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            new EmailDocumentReader(new EmailLoadOptions { MaxDecodedPropertyBytes = 512 }).ReadDocument(bytes));

        Assert.Equal(nameof(EmailLoadOptions.MaxDecodedPropertyBytes), exception.LimitName);
        Assert.Equal(1024, exception.Actual);
    }

    [Fact]
    public void RejectsRecipientMapiValueBeforeCopyingItsAttribute() {
        byte[] recipients = TnefMapiCodec.WriteRecipientTable(new[] {
            (IReadOnlyList<MapiProperty>)new[] { new MapiProperty(0x66AA, MapiPropertyType.Binary, new byte[1024]) }
        }, 1252, new List<EmailDiagnostic>(), "tnef/recipients");
        byte[] bytes = CreateTnef((TnefAttributeLevel.Message, TnefConstants.RecipientTable, recipients));

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            new EmailDocumentReader(new EmailLoadOptions { MaxDecodedPropertyBytes = 512 }).ReadDocument(bytes));

        Assert.Equal(nameof(EmailLoadOptions.MaxDecodedPropertyBytes), exception.LimitName);
        Assert.Equal(1024, exception.Actual);
    }

    [Fact]
    public void RejectsAttachmentMapiPayloadBeforeCopyingItsAttribute() {
        byte[] properties = TnefMapiCodec.WriteProperties(new[] {
            new MapiProperty(0x3701, MapiPropertyType.Binary, new byte[1024]),
            new MapiProperty(0x3705, MapiPropertyType.Integer32, 1)
        }, 1252, new List<EmailDiagnostic>(), "tnef/attachment/mapi");
        byte[] bytes = CreateTnef(
            (TnefAttributeLevel.Attachment, TnefConstants.AttachRendData, new byte[14]),
            (TnefAttributeLevel.Attachment, TnefConstants.AttachmentProperties, properties));

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            new EmailDocumentReader(new EmailLoadOptions {
                MaxAttachmentBytes = 512,
                IncludeAttachmentContent = false
            }).ReadDocument(bytes));

        Assert.Equal(nameof(EmailLoadOptions.MaxAttachmentBytes), exception.LimitName);
        Assert.Equal(1024, exception.Actual);
    }

    [Fact]
    public void SumsMultivalueAttachmentMapiPayloadsBeforeMaterializingThem() {
        byte[] properties = TnefMapiCodec.WriteProperties(new[] {
            new MapiProperty(0x3701, MapiPropertyType.MultipleBinary,
                new object[] { new byte[4], new byte[4] }),
            new MapiProperty(0x3705, MapiPropertyType.Integer32, 1)
        }, 1252, new List<EmailDiagnostic>(), "tnef/attachment/mapi");
        byte[] bytes = CreateTnef(
            (TnefAttributeLevel.Attachment, TnefConstants.AttachRendData, new byte[14]),
            (TnefAttributeLevel.Attachment, TnefConstants.AttachmentProperties, properties));

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            new EmailDocumentReader(new EmailLoadOptions {
                MaxAttachmentBytes = 6,
                IncludeAttachmentContent = false
            }).ReadDocument(bytes));

        Assert.Equal(nameof(EmailLoadOptions.MaxAttachmentBytes), exception.LimitName);
        Assert.Equal(8, exception.Actual);
    }

    [Fact]
    public void KeepsAttachmentMapiPayloadOutOfDecodedPropertyBudget() {
        byte[] payload = new byte[1024];
        byte[] properties = TnefMapiCodec.WriteProperties(new[] {
            new MapiProperty(0x3701, MapiPropertyType.Binary, payload),
            new MapiProperty(0x3705, MapiPropertyType.Integer32, 1)
        }, 1252, new List<EmailDiagnostic>(), "tnef/attachment/mapi");
        byte[] bytes = CreateTnef(
            (TnefAttributeLevel.Attachment, TnefConstants.AttachRendData, new byte[14]),
            (TnefAttributeLevel.Attachment, TnefConstants.AttachmentProperties, properties));

        EmailDocument document = new EmailDocumentReader(new EmailLoadOptions {
            MaxDecodedPropertyBytes = 64,
            MaxAttachmentBytes = 2048,
            MaxTotalAttachmentBytes = 2048
        }).ReadDocument(bytes).Document;

        Assert.Equal(payload, Assert.Single(document.Attachments).Content);
    }

    [Fact]
    public void PrefersMapiPayloadWhenAttachDataAndMapiContentDiffer() {
        byte[] mapiPayload = { 3, 4, 5 };
        byte[] properties = TnefMapiCodec.WriteProperties(new[] {
            new MapiProperty(0x3701, MapiPropertyType.Binary, mapiPayload),
            new MapiProperty(0x3705, MapiPropertyType.Integer32, 1)
        }, 1252, new List<EmailDiagnostic>(), "tnef/attachment/mapi");
        byte[] bytes = CreateTnef(
            (TnefAttributeLevel.Attachment, TnefConstants.AttachRendData, new byte[14]),
            (TnefAttributeLevel.Attachment, TnefConstants.AttachData, new byte[] { 1, 2 }),
            (TnefAttributeLevel.Attachment, TnefConstants.AttachmentProperties, properties));

        EmailAttachment attachment = Assert.Single(new EmailDocumentReader().ReadDocument(bytes).Document.Attachments);

        Assert.Equal(mapiPayload, attachment.Content);
        Assert.Equal(mapiPayload.Length, attachment.Length);
    }

    [Fact]
    public void StreamingChargesEveryCopiedRepresentationAgainstTheAggregateLimit() {
        byte[] mapiPayload = { 3, 4, 5 };
        byte[] properties = TnefMapiCodec.WriteProperties(new[] {
            new MapiProperty(0x3701, MapiPropertyType.Binary, mapiPayload),
            new MapiProperty(0x3705, MapiPropertyType.Integer32, 1)
        }, 1252, new List<EmailDiagnostic>(), "tnef/attachment/mapi");
        byte[] bytes = CreateTnef(
            (TnefAttributeLevel.Attachment, TnefConstants.AttachRendData, new byte[14]),
            (TnefAttributeLevel.Attachment, TnefConstants.AttachData, new byte[] { 1, 2 }),
            (TnefAttributeLevel.Attachment, TnefConstants.AttachmentProperties, properties));
        var restrictiveOptions = new EmailLoadOptions {
            MaxAttachmentBytes = mapiPayload.Length,
            MaxTotalAttachmentBytes = mapiPayload.Length
        };

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            new EmailDocumentReader(restrictiveOptions).ReadDocument(
                new MemoryStream(bytes, writable: false), OfficeIMO.Email.EmailReadContentStorage.TemporaryFiles, "dual-payload.dat"));

        Assert.Equal(nameof(EmailLoadOptions.MaxTotalAttachmentBytes), exception.LimitName);
        Assert.Equal(5, exception.Actual);

        var permissiveOptions = new EmailLoadOptions {
            MaxAttachmentBytes = mapiPayload.Length,
            MaxTotalAttachmentBytes = 5
        };
        using EmailReadResult result = new EmailDocumentReader(permissiveOptions).ReadDocument(
            new MemoryStream(bytes, writable: false), OfficeIMO.Email.EmailReadContentStorage.TemporaryFiles, "dual-payload.dat");
        EmailAttachment attachment = Assert.Single(result.Document.Attachments);

        Assert.Equal(mapiPayload, attachment.Content);
        Assert.Equal(mapiPayload.Length, attachment.Length);
        Assert.Equal(5, result.ProcessingBudget.AttachmentBytes);
    }

    [Fact]
    public void StreamingRejectsRepeatedAttachDataForOneAttachmentBeforeAggregateBypass() {
        byte[] bytes = CreateTnef(
            (TnefAttributeLevel.Attachment, TnefConstants.AttachRendData, new byte[14]),
            (TnefAttributeLevel.Attachment, TnefConstants.AttachData, new byte[100]),
            (TnefAttributeLevel.Attachment, TnefConstants.AttachData, new byte[100]));
        var options = new EmailLoadOptions {
            MaxAttachmentBytes = 100,
            MaxTotalAttachmentBytes = 150,
            IncludeAttachmentContent = false
        };

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            new EmailDocumentReader(options).ReadDocument(
                new MemoryStream(bytes, writable: false), OfficeIMO.Email.EmailReadContentStorage.TemporaryFiles, "repeated-attach-data.dat"));

        Assert.Equal(nameof(EmailLoadOptions.MaxTotalAttachmentBytes), exception.LimitName);
        Assert.Equal(200, exception.Actual);
    }

    [Fact]
    public void RoundTripsLegacyCodePageAcrossTnefAttributesAndMapiBytes() {
        var source = EmailDocument.Create()
            .Format(EmailFileFormat.Tnef)
            .OutlookCodePage(932)
            .Subject("日本語の件名");
        source.Body.Html = "<p>日本語の本文</p>";

        EmailDocument roundTrip = new EmailDocumentReader().ReadDocument(
            new EmailDocumentWriter().ToBytes(source, EmailFileFormat.Tnef)).Document;

        Assert.Equal(932, roundTrip.OutlookCodePage);
        Assert.Equal(source.Subject, roundTrip.Subject);
        Assert.Equal(source.Body.Html, roundTrip.Body.Html);
    }

    private static byte[] CreateTnefAttachment(byte[] payload) {
        return CreateTnef(
            (TnefAttributeLevel.Attachment, TnefConstants.AttachRendData, new byte[14]),
            (TnefAttributeLevel.Attachment, TnefConstants.AttachData, payload));
    }

    private static byte[] CreateTnef(params (TnefAttributeLevel Level, uint Tag, byte[] Data)[] attributes) {
        using var stream = new MemoryStream();
        using (var writer = new BinaryWriter(stream, Encoding.UTF8, leaveOpen: true)) {
            writer.Write(TnefConstants.Signature);
            writer.Write((ushort)1);
            foreach ((TnefAttributeLevel level, uint tag, byte[] data) in attributes) {
                writer.Write((byte)level);
                writer.Write(tag);
                writer.Write(unchecked((uint)data.Length));
                writer.Write(data);
                writer.Write(unchecked((ushort)data.Sum(value => value)));
            }
        }
        return stream.ToArray();
    }

    [Fact]
    public void RejectsMultipleValuesThatOccupyNoBytes() {
        using var properties = new MemoryStream();
        using (var writer = new BinaryWriter(properties, Encoding.UTF8, leaveOpen: true)) {
            writer.Write(1u);
            writer.Write(0x30011001u); // Multiple values of the null type
            writer.Write(100_000u);
        }
        byte[] bytes = CreateTnef((TnefAttributeLevel.Message, TnefConstants.MessageProperties, properties.ToArray()));

        Assert.Throws<OfficeInvalidFileException>(() => EmailDocument.Load(bytes));
    }
}
