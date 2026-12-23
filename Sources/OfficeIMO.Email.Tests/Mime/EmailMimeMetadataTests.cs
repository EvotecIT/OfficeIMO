using MimeKit;
using OfficeIMO.Email;
using Xunit;

namespace OfficeIMO.Email.Tests;

public sealed class EmailMimeMetadataTests {
    [Theory]
    [InlineData(EmailFileFormat.OutlookMsg)]
    [InlineData(EmailFileFormat.Tnef)]
    public void PreservesReceiptDestinationsThroughStoreFormats(EmailFileFormat storeFormat) {
        byte[] eml = Encoding.ASCII.GetBytes(
            "From: Sender <sender@example.com>\r\n" +
            "Disposition-Notification-To: Read Desk <read-receipts@example.com>\r\n" +
            "Return-Receipt-To: Delivery Desk <delivery-receipts@example.com>\r\n" +
            "Content-Type: text/plain; charset=utf-8\r\n\r\nBody\r\n");
        var reader = new EmailDocumentReader();
        var writer = new EmailDocumentWriter(new EmailSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        EmailDocument source = reader.ReadDocument(eml).Document;

        EmailDocument stored = reader.ReadDocument(writer.ToBytes(source, storeFormat)).Document;
        byte[] roundTrip = writer.ToBytes(stored, EmailFileFormat.Eml);
        using var stream = new MemoryStream(roundTrip);
        MimeMessage message = MimeMessage.Load(stream);

        Assert.Equal("Read Desk <read-receipts@example.com>",
            stored.MessageMetadata.ReadReceiptDestination);
        Assert.Equal("Delivery Desk <delivery-receipts@example.com>",
            stored.MessageMetadata.DeliveryReceiptDestination);
        Assert.Contains("read-receipts@example.com",
            message.Headers["Disposition-Notification-To"], StringComparison.OrdinalIgnoreCase);
        Assert.Contains("delivery-receipts@example.com",
            message.Headers["Return-Receipt-To"], StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("sender@example.com",
            message.Headers["Disposition-Notification-To"], StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("sender@example.com",
            message.Headers["Return-Receipt-To"], StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void RoundTripsPortableMessageMetadataThroughStandardMimeHeaders() {
        var source = EmailDocument.Create()
            .Format(EmailFileFormat.OutlookMsg)
            .Subject("Metadata")
            .From(new EmailAddress("sender@example.com"));
        source.MessageMetadata.Importance = EmailMessageImportance.High;
        source.MessageMetadata.Priority = EmailMessagePriority.Urgent;
        source.MessageMetadata.Sensitivity = 2;
        source.MessageMetadata.ReadReceiptRequested = true;
        source.MessageMetadata.ReadReceiptDestination = "read-receipts@example.com";
        source.MessageMetadata.DeliveryReceiptRequested = true;
        source.MessageMetadata.DeliveryReceiptDestination = "delivery-receipts@example.com";
        source.MessageMetadata.IsDraft = true;
        source.MessageMetadata.IsRead = true;
        source.MessageMetadata.Categories.Add("Blue");
        source.MessageMetadata.Categories.Add("Project X");
        source.MessageMetadata.Categories.Add("Project, X");

        EmailDocument result = new EmailDocumentReader().ReadDocument(
            new EmailDocumentWriter().ToBytes(source, EmailFileFormat.Eml)).Document;

        Assert.Equal(EmailMessageImportance.High, result.MessageMetadata.Importance);
        Assert.Equal(EmailMessagePriority.Urgent, result.MessageMetadata.Priority);
        Assert.Equal(2, result.MessageMetadata.Sensitivity);
        Assert.True(result.MessageMetadata.ReadReceiptRequested);
        Assert.Equal("read-receipts@example.com", result.MessageMetadata.ReadReceiptDestination);
        Assert.True(result.MessageMetadata.DeliveryReceiptRequested);
        Assert.Equal("delivery-receipts@example.com", result.MessageMetadata.DeliveryReceiptDestination);
        Assert.True(result.MessageMetadata.IsDraft);
        Assert.True(result.MessageMetadata.IsRead);
        Assert.Equal(new[] { "Blue", "Project X", "Project, X" }, result.MessageMetadata.Categories);
    }

    [Fact]
    public void ReportsOpaqueMapiMetadataDuringEmlConversionWithoutBlockingCommonContent() {
        var source = EmailDocument.Create().Format(EmailFileFormat.OutlookMsg).Subject("Mapi");
        source.AddMapiProperty(new MapiProperty(0x66aa, MapiPropertyType.Binary, new byte[] { 1 }));

        EmailConversionReport report = new EmailDocumentWriter(new EmailSaveOptions {
            LossPolicy = OfficeLossPolicy.Report
        }).AnalyzeConversion(source, EmailFileFormat.Eml);

        Assert.True(report.CanWrite);
        Assert.True(report.HasLoss);
        Assert.Contains(report.Diagnostics,
            diagnostic => diagnostic.Code == "EMAIL_SOURCE_METADATA_NOT_REPRESENTED_IN_EML");
    }

    [Fact]
    public void FormatsReceiptDestinationsAsMailboxHeaders() {
        var source = EmailDocument.Create().Format(EmailFileFormat.OutlookMsg).Subject("Receipts");
        source.MessageMetadata.ReadReceiptRequested = true;
        source.MessageMetadata.ReadReceiptDestination = "Żaneta <read@example.com>";
        source.MessageMetadata.DeliveryReceiptRequested = true;
        source.MessageMetadata.DeliveryReceiptDestination = "Łukasz <delivery@example.com>";

        byte[] output = new EmailDocumentWriter().ToBytes(source, EmailFileFormat.Eml);
        using var stream = new MemoryStream(output);
        MimeMessage message = MimeMessage.Load(stream);
        string? readHeader = message.Headers["Disposition-Notification-To"];
        string? deliveryHeader = message.Headers["Return-Receipt-To"];
        Assert.NotNull(readHeader);
        Assert.NotNull(deliveryHeader);
        MailboxAddress read = Assert.IsType<MailboxAddress>(Assert.Single(
            InternetAddressList.Parse(readHeader!)));
        MailboxAddress delivery = Assert.IsType<MailboxAddress>(Assert.Single(
            InternetAddressList.Parse(deliveryHeader!)));

        Assert.Equal("Żaneta", read.Name);
        Assert.Equal("read@example.com", read.Address);
        Assert.Equal("Łukasz", delivery.Name);
        Assert.Equal("delivery@example.com", delivery.Address);
    }

    [Fact]
    public void DoesNotRetainRawMetadataHeadersThatCannotBeProjected() {
        byte[] eml = Encoding.ASCII.GetBytes(
            "Importance: critical\r\nPriority: immediate\r\nX-Unsent: maybe\r\n" +
            "Content-Type: text/plain; charset=utf-8\r\n\r\nBody\r\n");
        EmailDocument document = new EmailDocumentReader().ReadDocument(eml).Document;

        byte[] output = new EmailDocumentWriter().ToBytes(document, EmailFileFormat.Eml);
        using var stream = new MemoryStream(output);
        MimeMessage message = MimeMessage.Load(stream);

        Assert.Null(message.Headers["Importance"]);
        Assert.Null(message.Headers["Priority"]);
        Assert.Null(message.Headers["X-Unsent"]);
    }

    [Fact]
    public void ClearingTypedMetadataDoesNotResurrectRetainedRawHeaders() {
        byte[] eml = Encoding.ASCII.GetBytes(
            "Importance: high\r\nPriority: urgent\r\nX-Unsent: 1\r\n" +
            "Keywords: Secret Project\r\nContent-Type: text/plain; charset=utf-8\r\n\r\nBody\r\n");
        EmailDocument document = new EmailDocumentReader().ReadDocument(eml).Document;
        document.MessageMetadata.Importance = null;
        document.MessageMetadata.Priority = null;
        document.MessageMetadata.IsDraft = false;
        document.MessageMetadata.Categories.Clear();

        using var stream = new MemoryStream(new EmailDocumentWriter().ToBytes(document, EmailFileFormat.Eml));
        MimeMessage message = MimeMessage.Load(stream);

        Assert.Null(message.Headers["Importance"]);
        Assert.Null(message.Headers["X-Priority"]);
        Assert.Null(message.Headers["Priority"]);
        Assert.Null(message.Headers["X-Unsent"]);
        Assert.Null(message.Headers["Keywords"]);
    }

    [Theory]
    [InlineData("Keywords: ", "{0}\r\nbody\r\n")]
    [InlineData("CATEGORIES:", "Content-Type: text/calendar; charset=utf-8\r\n\r\nBEGIN:VCALENDAR\r\nVERSION:2.0\r\n" +
        "BEGIN:VEVENT\r\nUID:categories@example.com\r\nDTSTART:20260801T100000Z\r\n{0}END:VEVENT\r\nEND:VCALENDAR\r\n")]
    [InlineData("CATEGORIES:", "Content-Type: text/vcard; charset=utf-8\r\n\r\nBEGIN:VCARD\r\nVERSION:3.0\r\n" +
        "FN:Ada Lovelace\r\n{0}END:VCARD\r\n")]
    public async Task ReadsALongCategoryListWithoutStalling(string field, string template) {
        const int count = 200_000;
        var categories = new StringBuilder();
        for (int index = 0; index < count; index++) {
            // A content line has a length limit, so the list spans several fields.
            categories.Append(index % 10_000 == 0 ? field : ",")
                .Append("category").Append(index.ToString(System.Globalization.CultureInfo.InvariantCulture));
            if (index % 10_000 == 9_999) categories.Append(",category0\r\n");
        }
        byte[] eml = Encoding.ASCII.GetBytes(string.Format(System.Globalization.CultureInfo.InvariantCulture,
            template, categories));
        var reader = new EmailDocumentReader(new EmailLoadOptions { MaxHeaderBytes = 8 * 1024 * 1024 });

        Task<EmailReadResult> reading = Task.Run(() => reader.ReadDocument(eml));

        // The work must grow with the number of categories, not with its square, which would take minutes.
        Assert.Same(reading, await Task.WhenAny(reading, Task.Delay(TimeSpan.FromSeconds(30))));
        OutlookCategoryCollection read = (await reading).Document.MessageMetadata.Categories;
        Assert.Equal(count, read.Count);
        Assert.Equal("category0", read[0]);
        Assert.Equal("category199999", read[count - 1]);
    }
}
