using System.Text;

namespace OfficeIMO.Email.Tests;

public sealed class OutlookMessageToEmlTests {
    [Theory]
    [InlineData("html.msg")]
    [InlineData("rtf.msg")]
    [InlineData("nested.msg")]
    public void Messages_saved_by_Outlook_convert_under_the_default_settings(string name) {
        EmailDocument source = EmailDocument.Load(NativePath(name));

        EmailDocument written = EmailDocument.Load(new MemoryStream(ToEml(source)));

        Assert.Equal(source.Subject, written.Subject);
        Assert.Equal(source.Attachments.Count, written.Attachments.Count);
        string index = Assert.Single(written.Headers, header => header.Name == "Thread-Index").Value;
        Assert.Equal(source.MessageMetadata.ConversationIndex, Convert.FromBase64String(index));
        byte[] msg = new EmailDocumentWriter().ToBytes(written, EmailFileFormat.OutlookMsg);
        Assert.Equal(source.MessageMetadata.ConversationIndex,
            EmailDocument.Load(new MemoryStream(msg)).MessageMetadata.ConversationIndex);
    }

    [Fact]
    public void A_message_converted_to_msg_converts_back_under_the_default_settings() {
        EmailDocument original = EmailDocument.Load(new MemoryStream(Encoding.ASCII.GetBytes(
            "From: Ada <ada@example.test>\r\nTo: ben@example.test\r\nSubject: Re: Plans\r\n" +
            "Date: Thu, 24 Dec 2026 10:00:00 +0100\r\nThread-Topic: First plans\r\nMessage-ID: <1@example.test>\r\nX-Custom: kept\r\n" +
            "MIME-Version: 1.0\r\nContent-Type: multipart/mixed; boundary=b\r\n\r\n" +
            "--b\r\nContent-Type: text/plain\r\n\r\nBody\r\n" +
            "--b\r\nContent-Type: text/csv; name=a.csv\r\nContent-Disposition: attachment; filename=a.csv\r\n\r\n1,2\r\n--b--\r\n")));
        byte[] msg = new EmailDocumentWriter().ToBytes(original, EmailFileFormat.OutlookMsg);

        EmailDocument written = EmailDocument.Load(new MemoryStream(ToEml(EmailDocument.Load(new MemoryStream(msg)))));

        Assert.Equal("Re: Plans", written.Subject);
        Assert.Equal(original.Date, written.Date);
        Assert.Equal("kept", Assert.Single(written.Headers, header => header.Name == "X-Custom").Value);
        Assert.Equal("First plans", Assert.Single(written.Headers, header => header.Name == "Thread-Topic").Value);
        Assert.Equal("a.csv", Assert.Single(written.Attachments).FileName);
    }

    [Theory]
    [InlineData(0x001A, "IPM.Note.Custom", "PidTagMessageClass")]
    [InlineData(0x0E02, "Hidden recipient", "PidTagDisplayBcc")]
    [InlineData(0x1090, 2, "PidTagFlagStatus")]
    [InlineData(0x1081, 103, "0x1081")]
    [InlineData(0x56AA, 0, "0x56AA")]
    public void Values_eml_drops_block_the_default_conversion_and_are_named(int id, object value, string name) {
        EmailDocument source = EmailDocument.Load(NativePath("rtf.msg"));
        source.MapiPropertyList.RemoveAll(property => property.Name == null && property.PropertyId == id);
        source.AddMapiProperty(new MapiProperty((ushort)id, value is string ? MapiPropertyType.Unicode : MapiPropertyType.Integer32, value));

        AssertBlocked(source, name);
    }

    [Fact]
    public void Values_changed_after_loading_block_the_default_conversion_when_eml_drops_them() {
        AssertBlocked(Load(document => document.MessageClass = "IPM.Note.Custom"), "PidTagMessageClass");
        AssertBlocked(Load(document => document.MessageMetadata.FollowUp.Status = OutlookFollowUpStatus.Complete), "PidTagFlagStatus");
        AssertBlocked(Load(document => document.MessageMetadata.Reminder.IsSet = true), "PidLidReminderSet");
        AssertBlocked(Load(document => document.MessageMetadata.Voting.Response = "Yes"), "PidLidVerbResponse");
        AssertBlocked(Load(document => document.MessageMetadata.Voting.Options.Add(
            new OutlookVoteOption(new string('\u00E9', 128)))), "PidLidVerbStream");
        AssertBlocked(Load(document => {
            document.Body.Html = null;
            document.Body.Rtf = @"{\rtf1 Body}";
            document.AddAttachment(new EmailAttachment { FileName = "a.bin", Content = [1], RenderingPosition = 3 });
        }), "PidTagRenderingPosition");
        AssertBlocked(Load(document => {
            var attachment = new EmailAttachment { FileName = "a.pdf", ContentType = "application/pdf", Content = [1] };
            attachment.MapiPropertyList.Add(new MapiProperty(0, MapiPropertyType.Unicode, "text/csv; charset=iso-8859-2") {
                Name = new MapiNamedProperty(MapiPropertySets.InternetHeaders, "content-type")
            });
            document.AddAttachment(attachment);
        }), "content-type");
        AssertBlocked(Load(document => document.AddMapiProperty(
            new MapiProperty(0x56AB, MapiPropertyType.Time, null) { RawData = [1, 2, 3, 4, 5, 6, 7, 0x7F] })), "0x56AB");
        AssertBlocked(Load(document => document.AddRecipient(
            new EmailRecipient(EmailRecipientKind.Bcc, new EmailAddress("hidden@example.test")))), "PidTagDisplayBcc");
        AssertBlocked(Load(document => document.AddAttachment(
            new EmailAttachment { FileName = "a.bin", Content = [1], IsHidden = true })), "PidTagAttachmentHidden");
    }

    [Fact]
    public void Undecoded_classes_and_media_types_block_the_default_conversion_but_null_properties_do_not() {
        AssertBlocked(Load(document => {
            document.MapiPropertyList.RemoveAll(property => property.Name == null && property.PropertyId == 0x001A);
            document.AddMapiProperty(new MapiProperty(0x001A, MapiPropertyType.Unicode, null) { RawData = [1] });
        }), "PidTagMessageClass");
        AssertBlocked(Load(document => {
            var attachment = new EmailAttachment { FileName = "a.bin", Content = [1] };
            attachment.MapiPropertyList.Add(new MapiProperty(0x370E, MapiPropertyType.Unicode, null) { RawData = [1] });
            document.AddAttachment(attachment);
        }), "PidTagAttachMimeTag");

        Assert.NotEmpty(ToEml(Load(document => document.AddMapiProperty(
            new MapiProperty(0x56AB, MapiPropertyType.Null, null) { RawData = new byte[8] }))));
    }

    [Theory]
    [InlineData(true, "PidTagReadReceiptRequested")]
    [InlineData(false, "PidTagOriginatorDeliveryReportRequested")]
    public void Receipt_requests_convert_only_with_an_address_to_answer_to(bool read, string name) {
        EmailDocument source = Load(document => {
            document.From = document.Sender = null;
            document.MessageMetadata.ReadReceiptRequested = read;
            document.MessageMetadata.DeliveryReceiptRequested = !read;
        });

        AssertBlocked(source, name);
        source.From = new EmailAddress("sender@example.test");
        Assert.NotEmpty(ToEml(source));
    }

    [Fact]
    public void The_accepted_language_survives_a_round_trip_through_eml() {
        MapiPropertyKey<string> language = MapiKnownProperties.PidName.AcceptLanguage;
        EmailDocument source = Load(document => {
            Assert.DoesNotContain(document.Headers, header => header.Name.EndsWith("Accept-Language", StringComparison.OrdinalIgnoreCase));
            document.Mapi.Set(language, "fr-FR");
        });

        EmailDocument eml = EmailDocument.Load(new MemoryStream(ToEml(source)));
        EmailDocument msg = EmailDocument.Load(new MemoryStream(eml.ToBytes(new EmailSaveOptions { Format = EmailFileFormat.OutlookMsg })));

        Assert.Equal("fr-FR", msg.Mapi.GetValueOrDefault(language));
    }

    [Theory]
    [InlineData(0x0E04, "Recipient", "PidTagDisplayTo")]
    [InlineData(0x0E03, "Recipient", "PidTagDisplayCc")]
    [InlineData(0x0050, "Recipient", "PidTagReplyRecipientNames")]
    [InlineData(0x007D, "no header here", "PidTagTransportMessageHeaders")]
    [InlineData(0x0017, 9, "PidTagImportance")]
    [InlineData(0x0026, 9, "PidTagPriority")]
    [InlineData(0x0036, 9, "PidTagSensitivity")]
    [InlineData(0x1009, new byte[] { 1, 2, 3 }, "PidTagRtfCompressed")]
    public void Content_that_never_reached_the_document_blocks_the_default_conversion(int id, object value, string name) {
        EmailDocument source = EmailDocument.Load(NativePath("rtf.msg"));
        source.MapiPropertyList.RemoveAll(property => property.Name == null && property.PropertyId == id);
        source.RecipientList.Clear();
        source.HeaderList.Clear();
        source.Body.Rtf = null;
        source.MapiPropertyList.RemoveAll(property => property.Name == null && property.PropertyId is 0x0E02 or 0x0E03 or 0x0E04 or 0x0050);
        Assert.NotEmpty(ToEml(source));

        source.AddMapiProperty(new MapiProperty((ushort)id, value is string ? MapiPropertyType.Unicode :
            value is int ? MapiPropertyType.Integer32 : MapiPropertyType.Binary, value));

        AssertBlocked(source, name);
    }

    [Fact]
    public void Bcc_text_without_a_recipient_is_lost_even_when_the_header_is_included() {
        EmailDocument source = Load(document => document.AddMapiProperty(new MapiProperty(0x0E02, MapiPropertyType.Unicode, "Hidden")));
        var options = new EmailSaveOptions { Format = EmailFileFormat.Eml, IncludeBccHeader = true };

        Assert.Throws<OfficeConversionException>(() => source.ToBytes(options));
        source.AddRecipient(new EmailRecipient(EmailRecipientKind.Bcc, new EmailAddress("hidden@example.test")));
        Assert.Contains("hidden@example.test", Encoding.UTF8.GetString(source.ToBytes(options)));
    }

    [Theory]
    [InlineData("Original")]
    [InlineData("=?utf-8?B?UGxhbnM=?=")]
    public void The_conversation_topic_survives_a_new_subject(string topic) {
        EmailDocument source = Load(document => {
            document.MessageMetadata.ConversationTopic = document.MessageMetadata.NormalizedSubject = topic;
            document.MessageMetadata.ConversationIndex = null;
            document.Subject = "Renamed";
        });

        EmailDocument written = EmailDocument.Load(new MemoryStream(ToEml(source)));

        Assert.Equal(topic, Assert.Single(written.Headers, header => header.Name == "Thread-Topic").Value);
    }

    [Fact]
    public void Long_conversations_keep_their_whole_index() {
        EmailDocument source = EmailDocument.Load(NativePath("rtf.msg"));
        byte[] index = Enumerable.Range(0, 1022).Select(value => (byte)value).ToArray();
        source.MessageMetadata.ConversationIndex = index;

        byte[] eml = ToEml(source);

        Assert.All(Encoding.UTF8.GetString(eml).Split('\n'), line => Assert.True(line.Length <= 998));
        string written = Assert.Single(EmailDocument.Load(new MemoryStream(eml)).Headers, header => header.Name == "Thread-Index").Value;
        Assert.Equal(index, Convert.FromBase64String(written));
    }

    private static EmailDocument Load(Action<EmailDocument> change) {
        EmailDocument document = EmailDocument.Load(NativePath("rtf.msg"));
        change(document);
        return document;
    }

    private static void AssertBlocked(EmailDocument source, string name) {
        OfficeConversionException blocked = Assert.Throws<OfficeConversionException>(() => ToEml(source));
        Assert.Contains(blocked.Report.Diagnostics, diagnostic =>
            diagnostic.Code == EmailDiagnosticCodes.SourceMetadataNotRepresentedInEml && diagnostic.Message.Contains(name));
    }

    private static byte[] ToEml(EmailDocument document) => document.ToBytes(new EmailSaveOptions { Format = EmailFileFormat.Eml });

    private static string NativePath(string name) =>
        Path.Combine(EmailTestRepository.FindRoot(), "Sources", "OfficeIMO.Email.Tests", "Corpora", "native-outlook-windows", name);
}
