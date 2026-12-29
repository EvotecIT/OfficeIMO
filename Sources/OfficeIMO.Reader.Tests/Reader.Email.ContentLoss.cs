using System.IO.Compression;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using OfficeIMO.Reader;
using OfficeIMO.Reader.Archives;
using OfficeIMO.Reader.Csv;
using OfficeIMO.Reader.Email;
using OfficeIMO.Security;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ReaderEmailContentLossTests {
    [Fact]
    public void ArchiveAttachmentWithTooManyEntriesCostsOnlyThatAttachment() {
        using var archive = new MemoryStream();
        using (var zip = new ZipArchive(archive, ZipArchiveMode.Create, leaveOpen: true)) {
            for (int index = 0; index < 3; index++) zip.CreateEntry("part" + index + ".txt");
        }
        byte[] message = Message("multipart/mixed; boundary=X", "7bit",
            "--X\r\nContent-Type: text/plain\r\n\r\nReadable body\r\n" +
            Attachment("X", "application/zip", "large.zip", archive.ToArray()) +
            Attachment("X", "text/csv", "orders.csv", Encoding.ASCII.GetBytes("name,amount\r\nAnn,42\r\n")) + "--X--\r\n");
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddEmailHandlers().AddCsvHandler()
            .AddArchiveHandler(new ReaderArchiveOptions { MaxEntryCount = 2 }).Build();

        OfficeDocumentReadResult result = reader.ReadDocument(message, "message.eml");

        string text = result.GetText();
        Assert.Contains("Readable body", text);
        Assert.Contains("Ann", text);
        OfficeDocumentDiagnostic failure = Assert.Single(result.Diagnostics, item => item.Code == "EMAIL_ATTACHMENT_READER_FAILED");
        Assert.Equal("message.eml!/large.zip", failure.Location!.Path);
        Assert.Contains("MaxEntryCount", failure.Message);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void OpaqueSignedMessageIsReadWithoutClaimingAVerifiedSignature(bool signedTwice) {
        using X509Certificate2 certificate = CreateCertificate();
        byte[] content = Encoding.ASCII.GetBytes("Content-Type: multipart/mixed; boundary=Y\r\n\r\n" +
            "--Y\r\nContent-Type: text/plain\r\n\r\nSigned body\r\n" +
            Attachment("Y", "text/csv", "orders.csv", Encoding.ASCII.GetBytes("name,amount\r\nAnn,42\r\n")) + "--Y--\r\n");
        byte[] signed = OfficeSecurityProvider.Default.SignCmsEncapsulated(content, certificate);
        if (signedTwice) signed = OfficeSecurityProvider.Default.SignCmsEncapsulated(Message(SignedType, "base64", Base64(signed)), certificate);
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddEmailHandlers().AddCsvHandler().Build();

        OfficeDocumentReadResult result = reader.ReadDocument(Message(SignedType, "base64", Base64(signed)), "signed.eml");

        string text = result.GetText();
        Assert.Contains("Signed body", text);
        Assert.Contains("Ann", text);
        Assert.DoesNotContain("no renderable body", text);
        Assert.Contains(result.Diagnostics, item => item.Code == "EMAIL_SIGNED_CONTENT_UNVERIFIED" && item.Message.Contains("not verified"));
    }

    [Fact]
    public void MailboxTextKeepsEveryBodyAfterItsOwnHeading() {
        string mailbox = string.Concat(new[] { "One", "Two", "Three" }.Select(name =>
            "From sender@example.test Mon Jan  1 00:00:00 2024\nSubject: Heading " + name + "\n\nBody " + name + "\n\n"));
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddEmailHandlers().Build();

        string text = reader.ReadDocument(Encoding.ASCII.GetBytes(mailbox), "archive.mbox").GetText();

        int[] positions = new[] { "Heading One", "Body One", "Heading Two", "Body Two", "Heading Three", "Body Three" }
            .Select(part => text.IndexOf(part, StringComparison.Ordinal)).ToArray();
        Assert.DoesNotContain(-1, positions);
        Assert.Equal(positions.OrderBy(static position => position), positions);
    }

    private const string SignedType = "application/pkcs7-mime; smime-type=signed-data; name=smime.p7m";

    private static byte[] Message(string contentType, string transferEncoding, string body) => Encoding.ASCII.GetBytes(
        "From: sender@example.test\r\nTo: recipient@example.test\r\nSubject: Orders\r\nMIME-Version: 1.0\r\nContent-Type: " +
        contentType + "\r\nContent-Transfer-Encoding: " + transferEncoding + "\r\n\r\n" + body);

    private static string Attachment(string boundary, string contentType, string name, byte[] content) =>
        "--" + boundary + "\r\nContent-Type: " + contentType + "; name=" + name + "\r\nContent-Disposition: attachment; filename=" + name +
        "\r\nContent-Transfer-Encoding: base64\r\n\r\n" + Base64(content) + "\r\n";

    private static string Base64(byte[] content) => Convert.ToBase64String(content, Base64FormattingOptions.InsertLineBreaks);

    private static X509Certificate2 CreateCertificate() {
        using RSA rsa = RSA.Create(2048);
        var request = new CertificateRequest("CN=Example Signer", rsa, HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1);
        return request.CreateSelfSigned(DateTimeOffset.UtcNow.AddMinutes(-5), DateTimeOffset.UtcNow.AddDays(1));
    }
}
