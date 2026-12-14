using OfficeIMO.Email;
using OfficeIMO.Email.Store;
using Xunit;

namespace OfficeIMO.Email.Tests;

/// <summary>Writers configured through their constructor hand the report of <c>ToBytes</c> to <c>OnReport</c>.</summary>
public sealed class EmailWriterReportTests {
    public static TheoryData<string> Formats => new() { "EML", "MBOX", "EMLX" };

    [Theory]
    [MemberData(nameof(Formats))]
    public void ToBytesDeliversTheWriterReportOnce(string format) {
        var reports = new List<OfficeConversionReport>();
        var document = new EmailDocument { From = new EmailAddress("author@example.test"), Subject = "Report" };
        var mailbox = new EmailMailbox();
        mailbox.Messages.Add(new EmailMailboxEntry(document));

        byte[] bytes = format switch {
            "EML" => new EmailDocumentWriter(new EmailSaveOptions { OnReport = reports.Add }).ToBytes(document),
            "MBOX" => new EmailMailboxWriter(new EmailMailboxSaveOptions { OnReport = reports.Add }).ToBytes(mailbox),
            _ => new EmailStoreEmlxWriter(new EmailStoreEmlxWriterOptions { OnReport = reports.Add }).ToBytes(document)
        };

        Assert.NotEmpty(bytes);
        Assert.Equal(format, Assert.Single(reports).Target);
    }
}
