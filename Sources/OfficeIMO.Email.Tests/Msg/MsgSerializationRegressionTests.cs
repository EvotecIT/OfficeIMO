using OfficeIMO.Email;
using Xunit;

namespace OfficeIMO.Email.Tests;

public sealed class MsgSerializationRegressionTests {
    [Fact]
    public void PreservesUnknownMessageFlagBitsWhileUpdatingManagedFlags() {
        const int unknownFlag = 0x20000000;
        var source = EmailDocument.Create().Format(EmailFileFormat.OutlookMsg).Subject("Flags");
        source.AddMapiProperty(new MapiProperty(0x0E07, MapiPropertyType.Integer32, unknownFlag));
        source.MessageMetadata.IsDraft = true;

        EmailDocument result = new EmailDocumentReader().ReadDocument(
            new EmailDocumentWriter().ToBytes(source, EmailFileFormat.OutlookMsg)).Document;
        int flags = Assert.IsType<int>(result.MapiProperties.Single(property =>
            property.PropertyId == 0x0E07).Value);

        Assert.NotEqual(0, flags & unknownFlag);
        Assert.True(result.MessageMetadata.IsDraft);
    }

    [Fact]
    public void ClearingManagedValuesRemovesRetainedMsgProperties() {
        var source = EmailDocument.Create()
            .Subject("retained subject")
            .MessageId("retained@example.com");
        source.Body.Text = "retained text";
        source.Body.Html = "<p>retained html</p>";
        source.MessageMetadata.OwnerReactionType = "like";
        source.MessageMetadata.Categories.Add("retained category");
        source.AddHeader(new EmailHeader("X-Retained", "value"));
        byte[] first = new EmailDocumentWriter().ToBytes(source, EmailFileFormat.OutlookMsg);
        EmailDocument edited = new EmailDocumentReader().ReadDocument(first).Document;

        edited.Subject = null;
        edited.MessageId = null;
        edited.Body.Text = null;
        edited.Body.Html = null;
        edited.Body.Rtf = null;
        edited.MessageMetadata.OwnerReactionType = null;
        edited.MessageMetadata.Categories.Clear();
        edited.HeaderList.Clear();
        byte[] second = new EmailDocumentWriter().ToBytes(edited, EmailFileFormat.OutlookMsg);
        EmailDocument roundTrip = new EmailDocumentReader().ReadDocument(second).Document;

        Assert.Null(roundTrip.Subject);
        Assert.Null(roundTrip.MessageId);
        Assert.Null(roundTrip.Body.Text);
        Assert.Null(roundTrip.Body.Html);
        Assert.Null(roundTrip.Body.Rtf);
        Assert.Null(roundTrip.MessageMetadata.OwnerReactionType);
        Assert.Empty(roundTrip.MessageMetadata.Categories);
        Assert.Empty(roundTrip.Headers);
        Assert.DoesNotContain(roundTrip.MapiProperties, property =>
            property.Name == null && (property.PropertyId == 0x0037 || property.PropertyId == 0x003D ||
                property.PropertyId == 0x007D || property.PropertyId == 0x0E1D ||
                property.PropertyId == 0x1000 || property.PropertyId == 0x1013));
        Assert.DoesNotContain(roundTrip.MapiProperties, property =>
            property.Name?.PropertySet == MapiPropertySets.Reactions &&
            string.Equals(property.Name.Name, "OwnerReactionType", StringComparison.OrdinalIgnoreCase));
        Assert.DoesNotContain(roundTrip.MapiProperties, property =>
            property.Name?.PropertySet == MapiPropertySets.PublicStrings &&
            string.Equals(property.Name.Name, "Keywords", StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public void DamagedMetadataDoesNotMakeAMessageUnreadableOrUnwritable() {
        var source = new EmailDocument { MessageClass = "IPM.Appointment", OutlookItemKind = OutlookItemKind.Appointment, Subject = "Planning" };
        source.MessageMetadata.Categories.Add("Customer");
        source.MessageMetadata.Categories.Add("ZZZZ");
        source.MessageMetadata.LocaleId = int.MaxValue;
        var start = new DateTimeOffset(2026, 3, 4, 9, 0, 0, TimeSpan.Zero);
        source.Appointment = new OutlookAppointment {
            Start = start, End = start.AddHours(1), TimeZoneDescription = "Damaged",
            LegacyTimeZone = new OutlookTimeZoneStructure { Rule = new OutlookTimeZoneRule { BiasMinutes = 1_000_000 } }
        };
        byte[] msg = source.ToBytes(new EmailSaveOptions { Format = EmailFileFormat.OutlookMsg, LossPolicy = OfficeLossPolicy.Report });
        byte[] category = Encoding.Unicode.GetBytes("ZZZZ");
        for (int index = 0; index <= msg.Length - category.Length; index++) {
            if (msg.AsSpan(index, category.Length).SequenceEqual(category)) Encoding.Unicode.GetBytes("    ").CopyTo(msg, index);
        }

        EmailDocument read = EmailDocument.Load(msg);
        EmailDocument mail = EmailDocument.Load(read.ToBytes(new EmailSaveOptions { Format = EmailFileFormat.Eml, LossPolicy = OfficeLossPolicy.Report }));

        Assert.Equal(new[] { "Customer" }, read.MessageMetadata.Categories);
        Assert.Equal(1_000_000, read.Appointment!.LegacyTimeZone!.Rule.BiasMinutes);
        Assert.Equal(start, mail.Appointment!.Start);
    }

    [Fact]
    public void ClearingAttachmentContentRemovesTheRetainedMsgPayload() {
        var source = EmailDocument.Create().Subject("attachment");
        source.AddAttachment(new EmailAttachment {
            FileName = "payload.bin",
            Content = new byte[] { 1, 2, 3, 4 },
            Length = 4
        });
        EmailDocument edited = new EmailDocumentReader().ReadDocument(
            new EmailDocumentWriter().ToBytes(source, EmailFileFormat.OutlookMsg)).Document;
        EmailAttachment attachment = Assert.Single(edited.Attachments);
        attachment.Content = null;
        attachment.Length = 0;

        EmailDocument roundTrip = new EmailDocumentReader().ReadDocument(
            new EmailDocumentWriter().ToBytes(edited, EmailFileFormat.OutlookMsg)).Document;

        EmailAttachment cleared = Assert.Single(roundTrip.Attachments);
        Assert.Null(cleared.Content);
        Assert.Equal(0, cleared.Length);
        Assert.DoesNotContain(cleared.MapiProperties, property => property.PropertyId == 0x3701);
    }

    [Fact]
    public void SanitizesTransportHeadersBeforeMsgSerialization() {
        var source = EmailDocument.Create().Subject("headers");
        source.AddHeader(new EmailHeader(
            "X-Good\r\nBcc",
            "decoded",
            "ok\r\nBcc: injected@example.com"));

        byte[] bytes = new EmailDocumentWriter().ToBytes(source, EmailFileFormat.OutlookMsg);
        EmailDocument roundTrip = new EmailDocumentReader().ReadDocument(bytes).Document;
        MapiProperty transportHeaders = roundTrip.MapiProperties.Single(property => property.PropertyId == 0x007D);

        EmailHeader header = Assert.Single(roundTrip.Headers);
        Assert.Equal("X-GoodBcc", header.Name);
        Assert.Equal("ok Bcc: injected@example.com", header.Value);
        Assert.DoesNotContain("\r\nBcc:", Assert.IsType<string>(transportHeaders.Value), StringComparison.Ordinal);
        Assert.DoesNotContain(roundTrip.Headers, item =>
            string.Equals(item.Name, "Bcc", StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public void UsesTransportHeaderRecipientsWhenMsgRecipientStoragesAreMissing() {
        var source = EmailDocument.Create().Subject("transport recipients");
        source.AddHeader(new EmailHeader("To", "\"Doe, John\" <john@example.com>"));
        source.AddHeader(new EmailHeader("Cc", "Jane <jane@example.com>"));
        source.AddHeader(new EmailHeader("Bcc", "Hidden <hidden@example.com>"));
        source.AddHeader(new EmailHeader("Reply-To", "Replies <reply@example.com>"));

        byte[] bytes = new EmailDocumentWriter().ToBytes(source, EmailFileFormat.OutlookMsg);
        EmailDocument roundTrip = new EmailDocumentReader().ReadDocument(bytes).Document;

        Assert.Equal(4, roundTrip.Recipients.Count);
        Assert.Contains(roundTrip.Recipients, recipient => recipient.Kind == EmailRecipientKind.To &&
            recipient.Address.Address == "john@example.com" && recipient.Address.DisplayName == "Doe, John");
        Assert.Contains(roundTrip.Recipients, recipient => recipient.Kind == EmailRecipientKind.Cc &&
            recipient.Address.Address == "jane@example.com");
        Assert.Contains(roundTrip.Recipients, recipient => recipient.Kind == EmailRecipientKind.Bcc &&
            recipient.Address.Address == "hidden@example.com");
        Assert.Contains(roundTrip.Recipients, recipient => recipient.Kind == EmailRecipientKind.ReplyTo &&
            recipient.Address.Address == "reply@example.com");
    }

    [Fact]
    public void ReusesAggregateParserStateAcrossTnefAttachments() {
        byte[] tnef = CreateMinimalTnef();
        var source = EmailDocument.Create().Subject("aggregate TNEF");
        source.AddAttachment(new EmailAttachment {
            FileName = "one.dat", ContentType = "application/ms-tnef", Content = tnef, Length = tnef.Length
        });
        source.AddAttachment(new EmailAttachment {
            FileName = "two.dat", ContentType = "application/ms-tnef", Content = tnef, Length = tnef.Length
        });
        byte[] msg = new EmailDocumentWriter().ToBytes(source, EmailFileFormat.OutlookMsg);

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            new EmailDocumentReader(new EmailLoadOptions { MaxTnefAttributes = 1 }).ReadDocument(msg));

        Assert.Equal(nameof(EmailLoadOptions.MaxTnefAttributes), exception.LimitName);
        Assert.Equal(2, exception.Actual);
    }

    [Fact]
    public void ProjectedSemanticPartsDoNotSetMsgAttachmentMetadata() {
        var source = EmailDocument.Create().Subject("projected content");
        var semanticPart = new EmailAttachment {
            FileName = "contact.vcf",
            ContentType = "text/vcard",
            Content = Encoding.ASCII.GetBytes("BEGIN:VCARD\r\nVERSION:4.0\r\nEND:VCARD\r\n")
        };
        semanticPart.Length = semanticPart.Content.Length;
        semanticPart.IsProjectedSemanticContent = true;
        source.AddAttachment(semanticPart);

        EmailDocument result = new EmailDocumentReader().ReadDocument(
            new EmailDocumentWriter().ToBytes(source, EmailFileFormat.OutlookMsg)).Document;

        Assert.Empty(result.Attachments);
        Assert.False(Assert.IsType<bool>(result.MapiProperties.Single(property =>
            property.PropertyId == 0x0E1B).Value));
        int flags = Assert.IsType<int>(result.MapiProperties.Single(property =>
            property.PropertyId == 0x0E07).Value);
        Assert.Equal(0, flags & 0x0010);
    }

    [Theory]
    [InlineData(EmailFileFormat.OutlookMsg)]
    [InlineData(EmailFileFormat.Tnef)]
    public void HtmlOutsideTheCodePageOfTheMessageIsWrittenAsUtf8(EmailFileFormat format) {
        EmailDocument source = EmailDocument.Create().OutlookCodePage(1252).Subject("Letter");
        source.Body.Html = "<p>caf\u00e9 \u0142\u00f3d\u017a</p>";

        EmailDocument result = new EmailDocumentReader().ReadDocument(new EmailDocumentWriter().ToBytes(source, format)).Document;

        Assert.Equal(source.Body.Html, result.Body.Html);
        Assert.Equal(65001, result.Mapi.GetValueOrDefault(MapiKnownProperties.PidTag.InternetCodepage));
        Assert.Equal(1252, result.Mapi.GetValueOrDefault(MapiKnownProperties.PidTag.MessageCodepage));
    }

    [Fact]
    public void EightBitStringsOutsideTheCodePageAreWrittenAsUnicode() {
        EmailDocument source = EmailDocument.Create().OutlookCodePage(1252).Subject("Strings");
        source.AddMapiProperty(new MapiProperty(0x66AB, MapiPropertyType.String8, "\u0142\u00f3d\u017a"));
        source.AddMapiProperty(new MapiProperty(0x66AC, MapiPropertyType.MultipleString8, new object[] { "caf\u00e9", "\u0142\u00f3d\u017a" }));
        source.AddMapiProperty(new MapiProperty(0x66AD, MapiPropertyType.String8, "caf\u00e9"));

        EmailDocument result = new EmailDocumentReader().ReadDocument(
            new EmailDocumentWriter().ToBytes(source, EmailFileFormat.OutlookMsg)).Document;

        MapiProperty Read(int id) => result.MapiProperties.Single(property => property.PropertyId == id);
        Assert.Equal(MapiPropertyType.Unicode, Read(0x66AB).PropertyType);
        Assert.Equal("\u0142\u00f3d\u017a", Read(0x66AB).Value);
        Assert.Equal(MapiPropertyType.MultipleUnicode, Read(0x66AC).PropertyType);
        Assert.Equal(new object[] { "caf\u00e9", "\u0142\u00f3d\u017a" }, Read(0x66AC).Value);
        Assert.Equal(MapiPropertyType.String8, Read(0x66AD).PropertyType);
        Assert.Equal("caf\u00e9", Read(0x66AD).Value);
    }

    [Theory]
    [InlineData(MapiPropertyType.String8, "0x66AB001E")]
    [InlineData(MapiPropertyType.MultipleString8, "0x66AB101E")]
    public void EightBitTextWithHalfASurrogatePairIsReported(MapiPropertyType type, string tag) {
        EmailDocument source = EmailDocument.Create().OutlookCodePage(1252).Subject("Strings");
        // Every value counts: the first one could be written as Unicode.
        object value = type == MapiPropertyType.String8 ? "a\ud83d" : new object[] { "\u0142\u00f3d\u017a", "a\ud83d" };
        source.AddMapiProperty(new MapiProperty(0x66AB, type, value));

        var exception = Assert.Throws<OfficeConversionException>(() => new EmailDocumentWriter().ToBytes(source, EmailFileFormat.OutlookMsg));

        Assert.Contains("EMAIL_MSG_PROPERTY_WRITE_INVALID: Property " + tag, exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void StringsAndHtmlKeepTheirSeparateCodePages() {
        EmailDocument source = EmailDocument.Create().OutlookCodePage(1252).Subject("Two code pages");
        source.Body.Html = "<p>\u0142\u00f3d\u017a</p>";
        source.AddMapiProperty(new MapiProperty(0x66AD, MapiPropertyType.String8, "\u00c3\u00a9"));

        for (int round = 0; round < 2; round++) {
            EmailReadResult result = new EmailDocumentReader().ReadDocument(new EmailDocumentWriter().ToBytes(source, EmailFileFormat.OutlookMsg));
            source = result.Document;

            Assert.Empty(result.Diagnostics);
            Assert.Equal(1252, source.OutlookCodePage);
            Assert.Equal(65001, source.Mapi.GetValueOrDefault(MapiKnownProperties.PidTag.InternetCodepage));
            Assert.Equal("<p>\u0142\u00f3d\u017a</p>", source.Body.Html);
            Assert.Equal("\u00c3\u00a9", source.MapiProperties.Single(property => property.PropertyId == 0x66AD).Value);
        }
    }

    private static byte[] CreateMinimalTnef() {
        byte[] subject = Encoding.ASCII.GetBytes("nested\0");
        using var stream = new MemoryStream();
        using (var writer = new BinaryWriter(stream, Encoding.UTF8, leaveOpen: true)) {
            writer.Write(TnefConstants.Signature);
            writer.Write((ushort)1);
            writer.Write((byte)TnefAttributeLevel.Message);
            writer.Write(TnefConstants.Subject);
            writer.Write(unchecked((uint)subject.Length));
            writer.Write(subject);
            writer.Write(unchecked((ushort)subject.Sum(value => value)));
        }
        return stream.ToArray();
    }
}
