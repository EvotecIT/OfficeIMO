using OfficeIMO.Email;
using Xunit;

namespace OfficeIMO.Email.Tests;

public sealed class EmailSemanticProjectionLossTests {
    [Fact]
    public void BlocksEventWithoutStartBeforeStoreConversion() {
        byte[] eml = Encoding.ASCII.GetBytes(
            "Content-Type: text/calendar; charset=utf-8\r\n\r\nBEGIN:VCALENDAR\r\n" +
            "VERSION:2.0\r\nBEGIN:VEVENT\r\nUID:undated@example.com\r\n" +
            "SUMMARY:Undated\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n");

        AssertStoreProjectionBlocked(eml);
    }

    [Theory]
    [InlineData("BEGIN:VCALENDAR\r\nVERSION:2.0\r\nBEGIN:VEVENT\r\nUID:broken@example.com\r\nEND:VTODO\r\nEND:VCALENDAR\r\n")]
    [InlineData("BEGIN:VCALENDAR\r\nVERSION:2.0\r\nBEGIN:VJOURNAL\r\nUID:journal@example.com\r\nEND:VJOURNAL\r\nEND:VCALENDAR\r\n")]
    public void BlocksCalendarBodiesThatCannotBeProjectedIntoAStore(string calendar) {
        byte[] eml = Encoding.ASCII.GetBytes(
            "Content-Type: text/calendar; charset=utf-8\r\n\r\n" + calendar);

        AssertStoreProjectionBlocked(eml);
    }

    [Fact]
    public void BlocksNonCanonicalCalendarProducerBeforeStoreConversion() {
        byte[] eml = Encoding.ASCII.GetBytes(
            "Content-Type: text/calendar; charset=utf-8\r\n\r\nBEGIN:VCALENDAR\r\n" +
            "PRODID:-//Example Corp//Calendar 1.0//EN\r\nVERSION:2.0\r\nBEGIN:VEVENT\r\n" +
            "UID:producer@example.com\r\nDTSTART:20260801T100000Z\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n");

        AssertStoreProjectionBlocked(eml);
    }

    [Fact]
    public void BlocksUnpreservedCalendarPartHeadersBeforeStoreConversion() {
        byte[] eml = Encoding.ASCII.GetBytes(
            "MIME-Version: 1.0\r\nContent-Type: multipart/mixed; boundary=x\r\n\r\n" +
            "--x\r\nContent-Type: text/calendar; charset=utf-8\r\n" +
            "Content-Class: urn:content-classes:calendarmessage\r\n\r\n" +
            "BEGIN:VCALENDAR\r\nPRODID:-//Evotec//OfficeIMO.Email//EN\r\nVERSION:2.0\r\n" +
            "BEGIN:VEVENT\r\nUID:content-class@example.com\r\nDTSTART:20260801T100000Z\r\n" +
            "END:VEVENT\r\nEND:VCALENDAR\r\n--x--\r\n");

        AssertStoreProjectionBlocked(eml);
    }

    [Fact]
    public void BlocksCalendarRequestStatusBeforeStoreConversion() {
        byte[] eml = Encoding.ASCII.GetBytes(
            "Content-Type: text/calendar; charset=utf-8\r\n\r\nBEGIN:VCALENDAR\r\nVERSION:2.0\r\n" +
            "METHOD:REPLY\r\nBEGIN:VEVENT\r\nUID:request-status@example.com\r\n" +
            "DTSTART:20260801T100000Z\r\nREQUEST-STATUS:2.0;Success\r\n" +
            "END:VEVENT\r\nEND:VCALENDAR\r\n");

        AssertStoreProjectionBlocked(eml);
    }

    [Fact]
    public void BlocksRequestCalendarWithOnlyTransportRecipientsBeforeStoreConversion() {
        byte[] eml = Encoding.ASCII.GetBytes(
            "To: Reader <reader@example.com>\r\nContent-Type: text/calendar; charset=utf-8\r\n\r\n" +
            "BEGIN:VCALENDAR\r\nVERSION:2.0\r\nMETHOD:REQUEST\r\nBEGIN:VEVENT\r\n" +
            "UID:transport-only-recipient@example.com\r\nDTSTART:20260801T100000Z\r\n" +
            "END:VEVENT\r\nEND:VCALENDAR\r\n");

        AssertStoreProjectionBlocked(eml);
    }

    [Fact]
    public void BlocksGroupedCalendarPropertiesBeforeStoreConversion() {
        byte[] eml = Encoding.ASCII.GetBytes(
            "Content-Type: text/calendar; charset=utf-8\r\n\r\nBEGIN:VCALENDAR\r\nVERSION:2.0\r\n" +
            "METHOD:REQUEST\r\nBEGIN:VEVENT\r\nUID:grouped-property@example.com\r\n" +
            "DTSTART:20260801T100000Z\r\ngrp.ATTENDEE:mailto:reader@example.com\r\n" +
            "END:VEVENT\r\nEND:VCALENDAR\r\n");

        AssertStoreProjectionBlocked(eml);
    }

    [Theory]
    [InlineData("text/calendar", "BEGIN:VCALENDAR\r\nVERSION:2.0\r\nBEGIN:VEVENT\r\nUID:charset@example.com\r\nDTSTART:20260801T100000Z\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n")]
    [InlineData("text/vcard", "BEGIN:VCARD\r\nVERSION:3.0\r\nFN:Ada Lovelace\r\nEND:VCARD\r\n")]
    public void BlocksSemanticCharsetFallbackBeforeStoreConversion(string contentType, string content) {
        byte[] eml = Encoding.ASCII.GetBytes(
            "Content-Type: " + contentType + "; charset=x-officeimo-unsupported\r\n\r\n" + content);
        EmailReadResult result = new EmailDocumentReader().ReadDocument(eml);

        EmailConversionReport report = new EmailDocumentWriter().AnalyzeConversion(
            result.Document, EmailFileFormat.OutlookMsg);

        Assert.Contains(result.Diagnostics,
            diagnostic => diagnostic.Code == "EMAIL_MIME_CHARSET_UNSUPPORTED");
        AssertProjectionBlocked(report);
    }

    [Theory]
    [InlineData("SUMMARY:First\r\nSUMMARY:Second")]
    [InlineData("UID:first@example.com\r\nUID:second@example.com")]
    [InlineData("DTSTART:20260801T100000Z\r\nDTSTART:20260801T110000Z")]
    public void BlocksDuplicateCalendarSingletonsBeforeStoreConversion(string duplicateProperties) {
        byte[] eml = Encoding.ASCII.GetBytes(
            "Content-Type: text/calendar; charset=utf-8\r\n\r\nBEGIN:VCALENDAR\r\nVERSION:2.0\r\n" +
            "BEGIN:VEVENT\r\n" + duplicateProperties + "\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n");

        AssertStoreProjectionBlocked(eml);
    }

    [Theory]
    [InlineData("FN:First\r\nFN:Second")]
    [InlineData("N:First;Ada;;;\r\nN:Second;Ada;;;")]
    [InlineData("TITLE:Engineer\r\nTITLE:Architect")]
    public void BlocksDuplicateVCardSingletonsBeforeStoreConversion(string duplicateProperties) {
        byte[] eml = Encoding.ASCII.GetBytes(
            "Content-Type: text/vcard; charset=utf-8\r\n\r\nBEGIN:VCARD\r\nVERSION:3.0\r\n" +
            duplicateProperties + "\r\nEND:VCARD\r\n");

        AssertStoreProjectionBlocked(eml);
    }

    [Fact]
    public void PreservesMissingMimeCalendarMethodWhenReusingUnchangedContent() {
        byte[] eml = Encoding.ASCII.GetBytes(
            "Content-Type: text/calendar; charset=utf-8\r\n\r\nBEGIN:VCALENDAR\r\nVERSION:2.0\r\n" +
            "BEGIN:VEVENT\r\nUID:methodless-rewrite@example.com\r\nDTSTART:20260801T100000Z\r\n" +
            "ATTENDEE:mailto:reader@example.com\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n");
        EmailDocument document = new EmailDocumentReader().ReadDocument(eml).Document;

        string rewritten = Encoding.ASCII.GetString(
            new EmailDocumentWriter().ToBytes(document, EmailFileFormat.Eml));

        Assert.Contains("Content-Type: text/calendar", rewritten, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("method=", rewritten, StringComparison.OrdinalIgnoreCase);
    }

    [Theory]
    [InlineData("SUMMARY;LANGUAGE=fr:Reunion")]
    [InlineData("DESCRIPTION;ALTREP=\"cid:description\":Notes")]
    public void BlocksParameterizedCalendarTextBeforeStoreConversion(string property) {
        byte[] eml = Encoding.ASCII.GetBytes(
            "Content-Type: text/calendar; charset=utf-8\r\n\r\nBEGIN:VCALENDAR\r\nVERSION:2.0\r\n" +
            "BEGIN:VEVENT\r\nUID:parameterized-text@example.com\r\nDTSTART:20260801T100000Z\r\n" +
            property + "\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n");

        AssertStoreProjectionBlocked(eml);
    }

    [Fact]
    public void BlocksCalendarRelationshipsBeforeStoreConversion() {
        byte[] eml = Encoding.ASCII.GetBytes(
            "Content-Type: text/calendar; charset=utf-8\r\n\r\nBEGIN:VCALENDAR\r\nVERSION:2.0\r\n" +
            "BEGIN:VEVENT\r\nUID:related@example.com\r\nDTSTART:20260801T100000Z\r\n" +
            "RELATED-TO;RELTYPE=PARENT:parent@example.com\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n");

        AssertStoreProjectionBlocked(eml);
    }

    [Theory]
    [InlineData("AGENT:BEGIN:VCARD\\nFN:Assistant\\nEND:VCARD", "AGENT")]
    [InlineData("SORT-STRING:Lovelace, Ada", "SORT-STRING")]
    [InlineData("MAILER:OfficeIMO.Email", "MAILER")]
    [InlineData("X-SOCIALPROFILE;TYPE=example:https://social.example/ada", "X-SOCIALPROFILE")]
    [InlineData("item1.X-ABDATE:2001-02-03\r\nitem1.X-ABLABEL:Graduation", "X-ABDATE")]
    [InlineData("PHOTO;VALUE=uri:cid:ada@example.com", "PHOTO")]
    [InlineData("NAME:Alternate name", "NAME")]
    [InlineData("NOTE;X-SCOPE=team:Notes", "NOTE;X-SCOPE")]
    [InlineData("TEL:1\r\nTEL:2\r\nTEL;TYPE=OTHER:3", "TEL")]
    public void BlocksVcardDataWithoutAnOutlookFieldAndNamesIt(string property, string name) {
        byte[] eml = Encoding.ASCII.GetBytes(
            "Content-Type: text/vcard; charset=utf-8\r\n\r\nBEGIN:VCARD\r\nVERSION:3.0\r\n" +
            "FN:Ada Lovelace\r\n" + property + "\r\nEND:VCARD\r\n");

        EmailConversionReport report = new EmailDocumentWriter().AnalyzeConversion(
            new EmailDocumentReader().ReadDocument(eml).Document, EmailFileFormat.OutlookMsg);

        AssertProjectionBlocked(report);
        Assert.Contains(report.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_SEMANTIC_PROJECTION_INCOMPLETE" &&
            diagnostic.Message.Contains(" " + name));
    }

    [Theory]
    [InlineData("UID:contact-123", "UID")]
    [InlineData("item1.TEL:+48 1\r\nitem1.X-ABLABEL:Boat", "X-ABLABEL")]
    [InlineData("TITLE;LANGUAGE=fr:Ing\\, nieur", "TITLE;LANGUAGE")]
    [InlineData("NOTE;ALTID=1:Notes", "NOTE;ALTID")]
    [InlineData("EMAIL;TYPE=HOME,PREF:ada@example.com", "EMAIL;TYPE")]
    [InlineData("EMAIL;TYPE=WORK:ada@example.com\r\nEMAIL;TYPE=WORK:lovelace@example.com", "EMAIL;TYPE")]
    [InlineData("TEL;TYPE=HOME,PREF:+48-123-456-789", "TEL;TYPE")]
    [InlineData("URL;TYPE=OTHER:https://example.com", "URL;TYPE")]
    [InlineData("ADR;TYPE=HOME,POSTAL:;;123 Main;Town;;;", "ADR;TYPE")]
    [InlineData("PRODID:-//Example Corp//Contacts 1.0//EN\r\nREV:20260715T080000Z", null)]
    [InlineData("item1.EMAIL:ada@example.com\r\nTEL;TYPE=VOICE:+48-123-456-789", null)]
    public void ReportsVcardLabelsAndIdentifiersWithoutBlockingAnOutlookFormat(string property, string? name) {
        byte[] eml = Encoding.ASCII.GetBytes(
            "Content-Type: text/x-vcard; charset=utf-8; profile=vcard\r\n\r\nBEGIN:VCARD\r\nVERSION:3.0\r\nFN:Ada Lovelace\r\n" + property + "\r\nEND:VCARD\r\n");

        EmailConversionReport report = new EmailDocumentWriter().AnalyzeConversion(
            new EmailDocumentReader().ReadDocument(eml).Document, EmailFileFormat.OutlookMsg);

        Assert.True(report.CanWrite);
        Assert.False(report.HasLoss);
        Assert.Equal(name == null, report.Diagnostics.Count == 0);
        if (name != null) Assert.Contains(" " + name, Assert.Single(report.Diagnostics).Message);
    }

    [Theory]
    [InlineData("METHOD:PUBLISH\r\n", "ORGANIZER:mailto:alice@example.com?subject=Meeting")]
    [InlineData("METHOD:REQUEST\r\n", "ATTENDEE:mailto:alice@example.com?subject=Meeting")]
    public void BlocksCalendarMailtoUrisWithHeaderFieldsBeforeStoreConversion(
        string method, string addressProperty) {
        byte[] eml = Encoding.ASCII.GetBytes(
            "Content-Type: text/calendar; charset=utf-8\r\n\r\nBEGIN:VCALENDAR\r\nVERSION:2.0\r\n" +
            method + "BEGIN:VEVENT\r\nUID:mailto-header@example.com\r\nDTSTART:20260801T100000Z\r\n" +
            addressProperty + "\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n");

        AssertStoreProjectionBlocked(eml);
    }

    [Theory]
    [InlineData("")]
    [InlineData("SUMMARY:Calendar subject\r\n")]
    public void BlocksTransportSubjectPromotionOrReplacementBeforeStoreConversion(string summary) {
        byte[] eml = Encoding.ASCII.GetBytes(
            "Subject: Transport subject\r\nContent-Type: text/calendar; charset=utf-8\r\n\r\n" +
            "BEGIN:VCALENDAR\r\nVERSION:2.0\r\nMETHOD:PUBLISH\r\nBEGIN:VEVENT\r\n" +
            "UID:subject-provenance@example.com\r\nDTSTART:20260801T100000Z\r\n" + summary +
            "END:VEVENT\r\nEND:VCALENDAR\r\n");

        AssertStoreProjectionBlocked(eml);
    }

    [Fact]
    public void BlocksTransportFromPromotionIntoCalendarOrganizer() {
        byte[] eml = Encoding.ASCII.GetBytes(
            "From: Owner <owner@example.com>\r\nContent-Type: text/calendar; charset=utf-8\r\n\r\n" +
            "BEGIN:VCALENDAR\r\nVERSION:2.0\r\nMETHOD:PUBLISH\r\nBEGIN:VEVENT\r\n" +
            "UID:organizer-provenance@example.com\r\nDTSTART:20260801T100000Z\r\n" +
            "END:VEVENT\r\nEND:VCALENDAR\r\n");

        AssertStoreProjectionBlocked(eml);
    }

    [Fact]
    public void BlocksUnknownCalendarExtensionsBeforeStoreConversion() {
        byte[] eml = Encoding.ASCII.GetBytes(
            "Content-Type: text/calendar; charset=utf-8\r\n\r\nBEGIN:VCALENDAR\r\nVERSION:2.0\r\n" +
            "METHOD:PUBLISH\r\nBEGIN:VEVENT\r\nUID:vendor-extension@example.com\r\n" +
            "DTSTART:20260801T100000Z\r\nX-APPLE-STRUCTURED-LOCATION:geo:52.2,21.0\r\n" +
            "END:VEVENT\r\nEND:VCALENDAR\r\n");

        AssertStoreProjectionBlocked(eml);
    }

    [Fact]
    public void BlocksDuplicateCalendarAttendeesBeforeStoreConversion() {
        byte[] eml = Encoding.ASCII.GetBytes(
            "Content-Type: text/calendar; charset=utf-8\r\n\r\nBEGIN:VCALENDAR\r\nVERSION:2.0\r\n" +
            "METHOD:REQUEST\r\nBEGIN:VEVENT\r\nUID:duplicate-attendee@example.com\r\n" +
            "DTSTART:20260801T100000Z\r\nATTENDEE;ROLE=REQ-PARTICIPANT:mailto:alice@example.com\r\n" +
            "ATTENDEE;ROLE=OPT-PARTICIPANT:mailto:alice@example.com\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n");

        AssertStoreProjectionBlocked(eml);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void BlocksNonSmtpCalendarRecipientsAndOmitsInvalidMailtoValues(bool task) {
        var document = EmailDocument.Create()
            .Format(EmailFileFormat.OutlookMsg)
            .OutlookItemKind(task ? OutlookItemKind.Task : OutlookItemKind.Appointment)
            .Subject("Portable attendee")
            .Task(task ? new OutlookTask() : null)
            .Appointment(task ? null : new OutlookAppointment {
                Start = new DateTimeOffset(2026, 8, 1, 10, 0, 0, TimeSpan.Zero)
            });
        document.AddRecipient(new EmailRecipient(EmailRecipientKind.To,
            new EmailAddress("/o=Example/ou=Exchange/cn=Recipients/cn=Reader", "Reader") { AddressType = "EX" }));

        EmailConversionReport report = new EmailDocumentWriter().AnalyzeConversion(
            document, EmailFileFormat.Eml);
        byte[] warned = new EmailDocumentWriter(new EmailSaveOptions { LossPolicy = OfficeLossPolicy.Report })
            .ToBytes(document, EmailFileFormat.Eml);
        EmailAttachment calendar = Assert.Single(new EmailDocumentReader().ReadDocument(warned).Document.Attachments,
            attachment => string.Equals(attachment.ContentType, "text/calendar", StringComparison.OrdinalIgnoreCase));
        string calendarText = Encoding.UTF8.GetString(Assert.IsType<byte[]>(calendar.Content));

        Assert.False(report.CanWrite);
        Assert.Contains(report.Diagnostics,
            diagnostic => diagnostic.Code == "EMAIL_ICALENDAR_ATTENDEE_ADDRESS_REQUIRED");
        Assert.DoesNotContain("/o=Example", calendarText, StringComparison.OrdinalIgnoreCase);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void BlocksNonSmtpCalendarOrganizersAndOmitsInvalidMailtoValues(bool task) {
        const string organizerAddress = "owner@example.com";
        var document = EmailDocument.Create()
            .Format(EmailFileFormat.OutlookMsg)
            .OutlookItemKind(task ? OutlookItemKind.Task : OutlookItemKind.Appointment)
            .Subject("Portable organizer")
            .From(new EmailAddress(organizerAddress, "Owner") { AddressType = "EX" })
            .Task(task ? new OutlookTask { Owner = organizerAddress } : null)
            .Appointment(task ? null : new OutlookAppointment {
                Start = new DateTimeOffset(2026, 8, 1, 10, 0, 0, TimeSpan.Zero)
            });

        EmailConversionReport report = new EmailDocumentWriter().AnalyzeConversion(
            document, EmailFileFormat.Eml);
        byte[] warned = new EmailDocumentWriter(new EmailSaveOptions { LossPolicy = OfficeLossPolicy.Report })
            .ToBytes(document, EmailFileFormat.Eml);
        EmailAttachment calendar = Assert.Single(new EmailDocumentReader().ReadDocument(warned).Document.Attachments,
            attachment => string.Equals(attachment.ContentType, "text/calendar", StringComparison.OrdinalIgnoreCase));
        string calendarText = Encoding.UTF8.GetString(Assert.IsType<byte[]>(calendar.Content));

        Assert.False(report.CanWrite);
        Assert.Contains(report.Diagnostics,
            diagnostic => diagnostic.Code == "EMAIL_ICALENDAR_ORGANIZER_ADDRESS_REQUIRED");
        Assert.DoesNotContain("\r\nORGANIZER", calendarText, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void BlocksMimeBodyPromotionIntoCalendarDescription() {
        byte[] eml = Encoding.ASCII.GetBytes(
            "MIME-Version: 1.0\r\nContent-Type: multipart/alternative; boundary=x\r\n\r\n" +
            "--x\r\nContent-Type: text/plain; charset=utf-8\r\n\r\nWrapper text\r\n" +
            "--x\r\nContent-Type: text/calendar; charset=utf-8\r\n\r\n" +
            "BEGIN:VCALENDAR\r\nVERSION:2.0\r\nBEGIN:VEVENT\r\nUID:no-description@example.com\r\n" +
            "DTSTART:20260801T100000Z\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n--x--\r\n");
        EmailDocument document = new EmailDocumentReader().ReadDocument(eml).Document;

        EmailConversionReport report = new EmailDocumentWriter().AnalyzeConversion(
            document, EmailFileFormat.OutlookMsg);

        Assert.Equal("Wrapper text", document.Body.Text!.Trim());
        AssertProjectionBlocked(report);
    }

    [Fact]
    public void BlocksMimeBodyPromotionIntoVcardNote() {
        byte[] eml = Encoding.ASCII.GetBytes(
            "MIME-Version: 1.0\r\nContent-Type: multipart/alternative; boundary=x\r\n\r\n" +
            "--x\r\nContent-Type: text/plain; charset=utf-8\r\n\r\nWrapper text\r\n" +
            "--x\r\nContent-Type: text/vcard; charset=utf-8\r\n\r\n" +
            "BEGIN:VCARD\r\nVERSION:3.0\r\nFN:Ada Lovelace\r\nEND:VCARD\r\n--x--\r\n");
        EmailDocument document = new EmailDocumentReader().ReadDocument(eml).Document;

        EmailConversionReport report = new EmailDocumentWriter().AnalyzeConversion(
            document, EmailFileFormat.OutlookMsg);

        Assert.Equal("Wrapper text", document.Body.Text!.Trim());
        AssertProjectionBlocked(report);
    }

    [Fact]
    public void BlocksDistributionListConversionToIndividualVcard() {
        var document = EmailDocument.Create()
            .Format(EmailFileFormat.OutlookMsg)
            .OutlookItemKind(OutlookItemKind.Contact)
            .MessageClass("IPM.DistList")
            .Contact(new OutlookContact { DisplayName = "Engineering" });

        EmailConversionReport report = new EmailDocumentWriter().AnalyzeConversion(
            document, EmailFileFormat.Eml);

        Assert.False(report.CanWrite);
        Assert.Contains(report.Diagnostics,
            diagnostic => diagnostic.Code == "EMAIL_VCARD_DISTRIBUTION_LIST_UNSUPPORTED");
    }

    private static void AssertStoreProjectionBlocked(byte[] eml) {
        EmailDocument document = new EmailDocumentReader().ReadDocument(eml).Document;
        EmailConversionReport report = new EmailDocumentWriter().AnalyzeConversion(
            document, EmailFileFormat.OutlookMsg);
        AssertProjectionBlocked(report);
    }

    private static void AssertProjectionBlocked(EmailConversionReport report) {
        Assert.False(report.CanWrite);
        Assert.Contains(report.Diagnostics,
            diagnostic => diagnostic.Code == "EMAIL_STORE_SEMANTIC_PROJECTION_INCOMPLETE");
    }
}
