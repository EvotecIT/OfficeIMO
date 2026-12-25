using System.Text;

namespace OfficeIMO.Email.Tests;

public sealed class EmailDefaultConversionTests {
    private const string Headers = "From: Ada <ada@example.test>\r\nTo: ben@example.test\r\nSubject: Plans\r\n" +
        "Date: Thu, 24 Dec 2026 10:00:00 +0100\r\nMessage-ID: <1@example.test>\r\nMIME-Version: 1.0\r\n";
    private const string Signed = Headers + "Content-Type: multipart/signed; protocol=\"application/pkcs7-signature\"; micalg=sha-256; boundary=s\r\n\r\n" +
        "--s\r\nContent-Type: text/plain\r\n\r\nBody\r\n--s\r\nContent-Type: application/pkcs7-signature; name=smime.p7s\r\n" +
        "Content-Transfer-Encoding: base64\r\nContent-Disposition: attachment; filename=smime.p7s\r\n\r\nMAA=\r\n--s--\r\n";
    private const string Encrypted = Headers + "Content-Type: application/pkcs7-mime; smime-type=enveloped-data; name=smime.p7m\r\n" +
        "Content-Transfer-Encoding: base64\r\nContent-Disposition: attachment; filename=smime.p7m\r\n\r\nMAA=\r\n";
    private const string Dkim = "DKIM-Signature: v=1; a=rsa-sha256; d=example.test; s=a; h=from; bh=AAAA; b=BBBB\r\n" + Headers +
        "Content-Type: text/plain\r\n\r\nBody\r\n";

    [Theory]
    [InlineData(Signed)]
    [InlineData(Encrypted)]
    public void A_protected_message_opened_from_a_file_saves_again_with_its_original_bytes(string source) {
        InDirectory(directory => {
            string path = Write(directory, "source.eml", source);
            using EmailDocument document = EmailDocument.Load(path);

            document.Save(Path.Combine(directory, "first.eml"));
            document.Save(Path.Combine(directory, "second.eml"));

            Assert.Equal(source, File.ReadAllText(Path.Combine(directory, "first.eml")));
            Assert.Equal(source, File.ReadAllText(Path.Combine(directory, "second.eml")));
        });
    }

    [Fact]
    public void A_subject_edit_of_a_file_keeps_the_other_source_bytes() {
        InDirectory(directory => {
            string source = Headers + "X-Folded: a\r\n\tb\r\nContent-Type: text/plain\r\n\r\nBody\r\n";
            using EmailDocument document = EmailDocument.Load(Write(directory, "source.eml", source), new EmailLoadOptions { PreserveRawSource = true });
            document.Subject = "New plans";

            EmailSaveReport report = document.Save(Path.Combine(directory, "edited.eml"), new EmailSaveOptions { PreserveRawSource = true });

            Assert.Equal(EmailArtifactSourceSelection.PreservedSourceWithSubjectEdit, report.SourceSelection);
            Assert.Equal(source.Replace("Subject: Plans", "Subject: New plans"), File.ReadAllText(Path.Combine(directory, "edited.eml")));
        });
    }

    [Fact]
    public void Bcc_recipients_left_out_of_an_eml_file_are_reported_without_a_loss() {
        EmailDocument document = Message();
        document.AddRecipient(new EmailRecipient(EmailRecipientKind.Bcc, new EmailAddress("hidden@example.test")));
        using var output = new MemoryStream();

        EmailSaveReport report = document.Save(output);

        Assert.DoesNotContain("hidden@example.test", Encoding.UTF8.GetString(output.ToArray()));
        Assert.False(report.HasLoss);
        EmailDiagnostic omitted = Assert.Single(report.NativeDiagnostics, item => item.Code == EmailArtifactDiagnosticCodes.BccRecipientsOmitted);
        Assert.Contains(nameof(EmailSaveOptions.IncludeBccHeader), omitted.Message);

        EmailSaveReport included = document.Save(new MemoryStream(), new EmailSaveOptions { IncludeBccHeader = true });
        Assert.DoesNotContain(included.NativeDiagnostics, item => item.Code == EmailArtifactDiagnosticCodes.BccRecipientsOmitted);
    }

    [Theory]
    [InlineData(EmailFileFormat.Eml, true)]
    [InlineData(EmailFileFormat.Emlx, false)]
    [InlineData(EmailFileFormat.OutlookMsg, false)]
    public void A_follow_up_flag_is_reported_when_the_format_has_no_place_for_it(EmailFileFormat format, bool lost) {
        EmailDocument document = Message();
        document.MessageMetadata.FollowUp.Status = OutlookFollowUpStatus.Flagged;

        EmailSaveReport report = document.Save(new MemoryStream(), new EmailSaveOptions { Format = format });

        Assert.Equal(lost, report.NativeDiagnostics.Any(item => item.Code == EmailArtifactDiagnosticCodes.SourceMetadataNotRepresentedInEml &&
            item.Severity == OfficeDiagnosticSeverity.Warning && item.Message.Contains("PidTagFlagStatus")));
    }

    [Theory]
    [InlineData(0x0006F001, true)]
    [InlineData(0x00068007, false)]
    public void Tnef_converts_to_eml_unless_an_attribute_has_no_counterpart(int tag, bool blocked) {
        EmailDocument source = Message();
        source.Format = EmailFileFormat.Tnef;
        source.AddTnefAttribute(new TnefAttribute(TnefAttributeLevel.Message, (uint)tag, new byte[] { 1, 2, 3, 4 }));
        EmailDocument tnef = EmailDocument.Load(source.ToBytes(new EmailSaveOptions { Format = EmailFileFormat.Tnef }));
        Assert.Contains(tnef.TnefAttributes, attribute => attribute.Tag == (uint)tag);

        EmailConversionReport report = tnef.AnalyzeConversion();

        Assert.Equal(blocked, !report.CanWrite);
        if (!blocked) Assert.Equal("Body", EmailDocument.Load(tnef.ToBytes()).Body.Text!.Trim());
    }

    [Theory]
    [InlineData(0x0004800D, "1,0", false)]
    [InlineData(0x0004800D, "3,0", true)]
    [InlineData(0x00030006, "234,7,12,0,24,0,9,0,30,0,0,0,4,0", false)]
    [InlineData(0x00030006, "234,7,12,0,24,0,10,0,30,0,0,0,4,0", true)]
    [InlineData(0x00060001, "Ada|SMTP:ada@example.test", false)]
    [InlineData(0x00060001, "Ada|SMTP:other@example.test", true)]
    [InlineData(0x00060001, "Ada|EX:/o=Org/cn=ada", false)]
    [InlineData(0x00060000, "Ben|SMTP:ada@example.test", true)]
    [InlineData(0x00008000, "Ada|SMTP:ada@example.test", false)]
    [InlineData(0x00008000, "Ada|SMTP:other@example.test", true)]
    public void A_tnef_attribute_is_covered_only_by_the_same_value(int tag, string value, bool lost) {
        EmailDocument source = Message();
        source.MessageMetadata.Importance = EmailMessageImportance.High;
        source.AddMapiProperty(new MapiProperty(0x0060, MapiPropertyType.Time, new DateTimeOffset(2026, 12, 24, 9, 30, 0, 250, TimeSpan.Zero)));
        string[] identity = value.Split('|');
        byte[] data;
        if (identity.Length == 1) {
            data = value.Split(',').Select(byte.Parse).ToArray();
        } else {
            byte[] name = Encoding.ASCII.GetBytes(identity[0] + "\0"), address = Encoding.ASCII.GetBytes(identity[1] + "\0");
            byte[] nameLength = { (byte)name.Length, 0 }, addressLength = { (byte)address.Length, 0 };
            data = tag == 0x00008000
                ? new byte[] { 4, 0, 0, 0 }.Concat(nameLength).Concat(addressLength).Concat(name).Concat(address).ToArray()
                : nameLength.Concat(name).Concat(addressLength).Concat(address).ToArray();
        }
        source.AddTnefAttribute(new TnefAttribute(TnefAttributeLevel.Message, (uint)tag, data));
        EmailDocument tnef = EmailDocument.Load(source.ToBytes(new EmailSaveOptions { Format = EmailFileFormat.Tnef }));

        EmailConversionReport report = new EmailDocumentWriter().AnalyzeConversion(tnef, EmailFileFormat.OutlookMsg);

        Assert.Equal(lost, report.NativeDiagnostics.Any(item => item.Code == "EMAIL_TNEF_ATTRIBUTES_NOT_REPRESENTED_IN_MSG"));
    }

    [Theory]
    [InlineData(EmailFileFormat.OutlookMsg)]
    [InlineData(EmailFileFormat.Tnef)]
    public void Transport_signatures_do_not_stop_a_conversion_to_an_Outlook_format(EmailFileFormat format) {
        EmailDocument document = EmailDocument.Load(Encoding.ASCII.GetBytes(Dkim));
        using var output = new MemoryStream();

        EmailSaveReport report = document.Save(output, new EmailSaveOptions { Format = format });

        Assert.False(report.HasLoss);
        Assert.Contains(report.NativeDiagnostics, item => item.Code == "EMAIL_TRANSPORT_SIGNATURE_INVALIDATED" &&
            item.Severity == OfficeDiagnosticSeverity.Information);
        Assert.Equal("Body", EmailDocument.Load(output.ToArray()).Body.Text!.Trim());
    }

    [Fact]
    public void The_exception_names_the_option_that_lets_a_signed_message_through() {
        EmailDocument document = EmailDocument.Load(Encoding.ASCII.GetBytes(Dkim));
        document.Subject = "Changed";

        OfficeConversionException blocked = Assert.Throws<OfficeConversionException>(() => document.ToBytes());

        Assert.Contains(nameof(EmailSaveOptions.SignatureMutationPolicy), blocked.Message);
    }

    [Fact]
    public void A_calendar_file_is_not_an_email() {
        AssertRefused("BEGIN:VCALENDAR\r\nVERSION:2.0\r\nEND:VCALENDAR\r\n", nameof(IcsDocument));
    }

    [Fact]
    public void A_contact_file_is_not_an_email() {
        AssertRefused("BEGIN:VCARD\r\nVERSION:3.0\r\nFN:Ada\r\nEND:VCARD\r\n", nameof(VCardDocument));
    }

    [Fact]
    public void A_mail_store_is_not_an_email() {
        AssertRefused("PK\u0003\u0004\u0014\0\0\0\b\0", nameof(OfficeIMO.Email.Store.EmailStoreSession));
    }

    [Theory]
    [InlineData("contact.msg")]
    [InlineData("task.msg")]
    [InlineData("appointment.msg")]
    public void Outlook_items_convert_to_eml_when_the_calendar_or_vcard_part_holds_their_data(string name) {
        EmailDocument source = EmailDocument.Load(Path.Combine(EmailTestRepository.FindRoot(), "Sources", "OfficeIMO.Email.Tests",
            "Corpora", "native-outlook-windows", name));

        EmailDocument written = EmailDocument.Load(source.ToBytes());

        Assert.Equal(source.OutlookItemKind, written.OutlookItemKind);
        Assert.Equal(source.Appointment?.Start, written.Appointment?.Start);
        Assert.Equal(source.Appointment?.Location, written.Appointment?.Location);
        Assert.Equal(source.Task?.Due, written.Task?.Due);
        Assert.Equal(source.Contact?.Email1.Address, written.Contact?.Email1.Address);
    }

    [Fact]
    public void An_appointment_value_that_the_calendar_part_does_not_hold_blocks_the_conversion() {
        EmailDocument source = EmailDocument.Load(Path.Combine(EmailTestRepository.FindRoot(), "Sources", "OfficeIMO.Email.Tests",
            "Corpora", "native-outlook-windows", "appointment.msg"));
        // PidLidAppointmentColor
        var color = new MapiNamedProperty(MapiPropertySets.Appointment, 0x8214);
        source.MapiPropertyList.RemoveAll(property => color.Equals(property.Name));
        source.AddMapiProperty(new MapiProperty(0x8FF0, MapiPropertyType.Integer32, 3, name: color));

        OfficeConversionException blocked = Assert.Throws<OfficeConversionException>(() => source.ToBytes());

        Assert.Contains(blocked.Report.Diagnostics, item => item.Message.Contains("0x8214"));
    }

    [Fact]
    public void An_organizer_without_an_address_blocks_the_calendar_part_unless_it_is_the_placeholder_of_Outlook() {
        EmailDocument source = Appointment();
        source.From = new EmailAddress("Unknown", "Unknown") { AddressType = "UNKNOWN" };
        Assert.NotEmpty(EmailPortableContentExport.ToCalendar(source).ToBytes());

        source.From = new EmailAddress("Alice", "Alice") { AddressType = "UNKNOWN" };

        Assert.Throws<OfficeConversionException>(() => EmailPortableContentExport.ToCalendar(source));
    }

    [Fact]
    public void Analysis_leaves_a_mailbox_that_is_both_a_To_and_a_Cc_recipient_alone() {
        EmailDocument source = Appointment();
        source.AddRecipient(new EmailRecipient(EmailRecipientKind.To, new EmailAddress("ben@example.test")));
        source.AddRecipient(new EmailRecipient(EmailRecipientKind.Cc, new EmailAddress("ben@example.test", "Ben")));
        // A property without a place in EML makes the analysis read the calendar part back.
        source.AddMapiProperty(new MapiProperty(0x7A03, MapiPropertyType.Unicode, "value"));

        source.AnalyzeConversion();
        EmailDocument written = EmailDocument.Load(source.ToBytes(new EmailSaveOptions { LossPolicy = OfficeLossPolicy.Report }));

        Assert.Equal(new[] { EmailRecipientKind.To, EmailRecipientKind.Cc }, source.Recipients.Select(recipient => recipient.Kind));
        Assert.Null(source.Recipients[0].Address.DisplayName);
        Assert.Equal(new[] { EmailRecipientKind.To, EmailRecipientKind.Cc }, written.Recipients.Select(recipient => recipient.Kind));
    }

    [Theory]
    [InlineData(true, 0, true)]
    [InlineData(false, 12, true)]
    [InlineData(false, 0, false)]
    public void An_all_day_appointment_whose_date_depends_on_its_time_zone_is_not_written_as_a_date(bool legacy, int hour, bool blocked) {
        var appointment = new OutlookAppointment {
            IsAllDay = true, Start = new DateTimeOffset(2026, 7, 14, hour, 0, 0, TimeSpan.Zero), End = new DateTimeOffset(2026, 7, 15, hour, 0, 0, TimeSpan.Zero)
        };
        if (legacy) {
            appointment.LegacyTimeZone = new OutlookTimeZoneStructure { Rule = new OutlookTimeZoneRule { BiasMinutes = -720 } };
            appointment.TimeZoneStructure = OutlookTimeZoneBinary.EncodeStructure(appointment.LegacyTimeZone);
        } else {
            appointment.StartTimeZone = new OutlookTimeZoneDefinition { KeyName = "New Zealand Standard Time" };
        }
        EmailDocument source = EmailDocument.Create().OutlookItemKind(OutlookItemKind.Appointment).Subject("Holiday").Appointment(appointment);

        Exception? stopped = Record.Exception(() => EmailPortableContentExport.ToCalendar(source));

        Assert.Equal(blocked ? typeof(OfficeConversionException) : null, stopped?.GetType());
    }

    [Fact]
    public void The_place_of_an_HTML_body_is_read_from_the_property_that_earlier_builds_used() {
        EmailDocument source = Message();
        source.Body.Html = "<img src=\"logo.png\">";
        source.Body.HtmlContentLocation = "https://example.test/a/";
        var msg = new EmailSaveOptions { Format = EmailFileFormat.OutlookMsg };
        // The identifier is in the property table and in the name of the value stream.
        string file = Encoding.GetEncoding(28591).GetString(source.ToBytes(msg)).Replace("\u001F\0\u0014\u0010", "\u001F\0\u0014\u0030")
            .Replace("1\0" + "0\0" + "1\0" + "4\0" + "0\0" + "0\0" + "1\0F", "3\0" + "0\0" + "1\0" + "4\0" + "0\0" + "0\0" + "1\0F");
        EmailDocument read = EmailDocument.Load(Encoding.GetEncoding(28591).GetBytes(file));
        Assert.Contains(read.MapiProperties, property => property.PropertyId == 0x3014);

        Assert.Equal("https://example.test/a/", read.Body.HtmlContentLocation);
        read.Body.HtmlContentLocation = "https://example.test/b/";
        EmailDocument again = EmailDocument.Load(read.ToBytes(msg));

        Assert.Equal("https://example.test/b/", again.Body.HtmlContentLocation);
        Assert.DoesNotContain(again.MapiProperties, property => property.PropertyId == 0x3014);
    }

    private static EmailDocument Appointment() => EmailDocument.Create().OutlookItemKind(OutlookItemKind.Appointment)
        .Subject("Plans").Appointment(new OutlookAppointment {
            Start = new DateTimeOffset(2026, 12, 24, 9, 0, 0, TimeSpan.Zero), End = new DateTimeOffset(2026, 12, 24, 10, 0, 0, TimeSpan.Zero)
        });

    [Fact]
    public void Saving_to_a_stream_keeps_a_large_message_whole() {
        EmailDocument document = Message();
        byte[] content = Enumerable.Range(0, EmailSaveBuffer.MaximumMemoryBytes + 12345).Select(index => (byte)(index * 31)).ToArray();
        document.AddAttachment(new EmailAttachment { FileName = "large.bin", Content = content });
        using var output = new MemoryStream();

        document.Save(output);

        Assert.Equal(document.ToBytes(), output.ToArray());
        Assert.Equal(content, Assert.Single(EmailDocument.Load(output.ToArray()).Attachments).Content);
    }

    private static EmailDocument Message() => EmailDocument.Load(Encoding.ASCII.GetBytes(Headers + "Content-Type: text/plain\r\n\r\nBody\r\n"));

    private static void AssertRefused(string content, string expectedType) {
        OfficeInvalidFileException refused = Assert.Throws<OfficeInvalidFileException>(() => EmailDocument.Load(Encoding.UTF8.GetBytes(content)));
        Assert.Contains(expectedType, refused.Message);
    }

    private static string Write(string directory, string name, string content) {
        string path = Path.Combine(directory, name);
        File.WriteAllText(path, content);
        return path;
    }

    private static void InDirectory(Action<string> action) {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-email-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            action(directory);
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }
}
