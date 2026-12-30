using System.IO.Compression;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using OfficeIMO.Email;
using OfficeIMO.Email.Store;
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
        // Callers that read only chunks learn it from the message and its body.
        Assert.All(result.Chunks.Take(2), static chunk => Assert.Contains(chunk.Warnings!, warning => warning.Contains("not verified")));
    }

    [Theory]
    [InlineData("message.eml", true)]
    [InlineData("message.eml", false)]
    [InlineData("forwarded.eml", true)]
    [InlineData("twice.eml", true)]
    [InlineData("twice.eml", false)]
    [InlineData("archive.mbox", true)]
    [InlineData("archive.mbox", false)]
    [InlineData("message.emlx", true)]
    [InlineData("message.emlx", false)]
    public async Task SignedContentFollowsTheAttachmentPolicyOfTheRead(string name, bool retain) {
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddEmailHandlers(new ReaderEmailHandlersOptions {
            Artifacts = new ReaderEmailOptions { IncludeAttachmentContent = retain },
            Stores = new ReaderEmailStoreOptions { StreamAttachmentContent = !retain }
        }).AddCsvHandler().Build();
        byte[] source = SignedSource(name);

        foreach (OfficeDocumentReadResult result in new[] { reader.ReadDocument(source, name), await reader.ReadDocumentAsync(new MemoryStream(source), name) }) {
            Assert.Contains("Signed body", result.GetText());
            OfficeDocumentAsset orders = Assert.Single(result.Assets, item => item.FileName == "orders.csv");
            Assert.Equal(retain, orders.PayloadBytes != null);
            // The signed content holds a message with its own attachment.
            OfficeDocumentAsset nested = Assert.Single(result.Assets, item => item.FileName == "nested.csv");
            Assert.Equal(retain, nested.PayloadBytes != null);
            Assert.Equal(retain || name == "message.emlx", result.GetText().Contains("Eve"));
        }
    }

    [Fact]
    public void ForwardedSignedMessageReportsContentThatTheReadLeftOut() {
        // The signature with everything in it is an attachment of the forwarded message, which this read does not load.
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
            .AddEmailHandlers(new ReaderEmailHandlersOptions { Artifacts = new ReaderEmailOptions { IncludeAttachmentContent = false } }).Build();

        OfficeDocumentReadResult result = reader.ReadDocument(SignedSource("forwarded.eml"), "forwarded.eml");

        Assert.Contains("See below", result.GetText());
        Assert.Contains(result.Diagnostics, item => item.Code == "EMAIL_SMIME_PAYLOAD_UNAVAILABLE" && item.Message.Contains("not loaded"));
    }

    [Theory]
    [InlineData("forwarded.eml")]
    [InlineData("plain-forwarded.eml")]
    public void SignedContentCountsTheMessagesAroundItTowardsTheNestingLimit(string name) {
        // The forwarded message is one level deep, so the message attached to it is over the limit, with a signature or without.
        // It is read as a file of its own then, within the depth that the Reader allows.
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddEmailHandlers(new ReaderEmailHandlersOptions {
            Artifacts = new ReaderEmailOptions { MessageOptions = new EmailLoadOptions { MaxNestedMessageDepth = 1 } }
        }).Build();

        OfficeDocumentReadResult result = reader.ReadDocument(SignedSource(name), name);

        Assert.Contains("Signed body", result.GetText());
        Assert.Contains("Inner body", result.GetText());
        Assert.Contains(result.Diagnostics, item => item.Message.Contains("nested-message limit"));
    }

    [Theory]
    [InlineData("message.eml")]
    [InlineData("forwarded.eml")]
    [InlineData("archive.mbox")]
    [InlineData("message.emlx")]
    public void SignedContentStaysWithinTheLimitsOfTheRead(string name) {
        // The files have one attachment or two, the message inside the signature has more.
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddEmailHandlers(new ReaderEmailHandlersOptions {
            Artifacts = new ReaderEmailOptions {
                MessageOptions = new EmailLoadOptions { MaxAttachments = 2 },
                MailboxOptions = new EmailMailboxLoadOptions { LoadOptions = new EmailLoadOptions { MaxAttachments = 2 } }
            },
            Stores = new ReaderEmailStoreOptions { StoreOptions = new EmailStoreReaderOptions { MaxAttachments = 2 } }
        }).Build();

        OfficeDocumentReadResult result = reader.ReadDocument(SignedSource(name), name);

        Assert.DoesNotContain(result.Assets, item => item.FileName == "orders.csv");
        Assert.Contains(result.Diagnostics, item => item.Code == "EMAIL_SMIME_CONTENT_PARSE_FAILED" && item.Message.Contains("MaxAttachments"));
        Assert.Contains(result.Chunks, chunk => chunk.Warnings?.Any(warning => warning.Contains("EMAIL_SMIME_CONTENT_PARSE_FAILED")) == true);
    }

    [Theory]
    [InlineData("message.emlx", EmailStoreItemReadParts.All, "Signed body, orders.csv, Ann, Inner body, Eve")]
    [InlineData("message.emlx", EmailStoreItemReadParts.AttachmentContent | EmailStoreItemReadParts.EmbeddedItems, "orders.csv, Ann, Eve")]
    [InlineData("message.emlx", EmailStoreItemReadParts.Bodies, "")]
    [InlineData("message.emlx", EmailStoreItemReadParts.Metadata, "")]
    [InlineData("plain.emlx", EmailStoreItemReadParts.AttachmentContent, "orders.csv, Ann")]
    [InlineData("archive.pst", EmailStoreItemReadParts.All, "Signed body, orders.csv, Ann, Inner body, Eve")]
    [InlineData("archive.pst", EmailStoreItemReadParts.AttachmentContent | EmailStoreItemReadParts.EmbeddedItems, "orders.csv, Ann, Eve")]
    [InlineData("archive.pst", EmailStoreItemReadParts.Metadata, "")]
    public void StoreItemsHoldOnlyTheSelectedPartsOfASignedMessage(string name, EmailStoreItemReadParts parts, string expected) {
        string folder = Path.Combine(Path.GetTempPath(), "officeimo-signed-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(folder);
        try {
            string path = Path.Combine(folder, name);
            if (name == "archive.pst") {
                using EmailStorePstWriter writer = EmailStorePstWriter.Create(path, new EmailStorePstWriterOptions { LossPolicy = OfficeLossPolicy.Report });
                EmailDocument signed = EmailDocument.Load(new MemoryStream(SignedSource("message.eml")));
                signed.MessageClass = "IPM.Note.SMIME";
                writer.AddItem(writer.RootFolderId, signed);
                writer.Complete();
            } else {
                File.WriteAllBytes(path, SignedSource(name));
            }
            var options = new ReaderEmailStoreOptions { ItemReadOptions = new EmailStoreItemReadOptions { Parts = parts } };
            OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddEmailStoreHandler(options).AddCsvHandler().Build();

            ReaderEmailStoreItemResult item = Assert.Single(reader.ReadEmailStoreItems(path, emailStoreOptions: options));
            ReaderEmailStoreItemResult byId = reader.ReadEmailStoreItem(path, item.Reference.Id.Value, emailStoreOptions: options);
            OfficeDocumentReadResult whole = reader.ReadDocument(path);

            foreach (IEnumerable<ReaderChunk> chunks in new[] { item.Chunks, byId.Chunks, whole.Chunks }) {
                string text = string.Join("\n", chunks.Select(static chunk => chunk.Text));
                Assert.Contains("Orders", text);
                Assert.Equal(expected, string.Join(", ", new[] { "Signed body", "orders.csv", "Ann", "Inner body", "Eve" }.Where(text.Contains)));
            }
        } finally {
            Directory.Delete(folder, recursive: true);
        }
    }

    private static byte[] SignedSource(string name) {
        using X509Certificate2 certificate = CreateCertificate();
        byte[] content = Encoding.ASCII.GetBytes("Content-Type: multipart/mixed; boundary=Y\r\n\r\n" +
            "--Y\r\nContent-Type: text/plain\r\n\r\nSigned body\r\n" +
            Attachment("Y", "text/csv", "orders.csv", Encoding.ASCII.GetBytes("name,amount\r\nAnn,42\r\n")) +
            Attachment("Y", "application/octet-stream", "first.dat", new byte[] { 1, 2, 3 }) +
            Attachment("Y", "application/octet-stream", "second.dat", new byte[] { 4, 5, 6 }) +
            "--Y\r\nContent-Type: message/rfc822\r\n\r\nSubject: Inner\r\nMIME-Version: 1.0\r\nContent-Type: multipart/mixed; boundary=Z\r\n\r\n" +
            "--Z\r\nContent-Type: text/plain\r\n\r\nInner body\r\n" +
            Attachment("Z", "text/csv", "nested.csv", Encoding.ASCII.GetBytes("name,amount\r\nEve,7\r\n")) + "--Z--\r\n--Y--\r\n");
        byte[] message = Message(SignedType, "base64", Base64(OfficeSecurityProvider.Default.SignCmsEncapsulated(content, certificate)));
        if (name.StartsWith("plain", StringComparison.Ordinal)) {
            // The same content without a signature.
            message = Encoding.ASCII.GetBytes("Subject: Orders\r\nMIME-Version: 1.0\r\n" + Encoding.ASCII.GetString(content));
            name = name == "plain.emlx" ? "message.emlx" : "forwarded.eml";
        }
        return name switch {
            "twice.eml" => Message(SignedType, "base64", Base64(OfficeSecurityProvider.Default.SignCmsEncapsulated(message, certificate))),
            "forwarded.eml" => Message("multipart/mixed; boundary=X", "7bit", "--X\r\nContent-Type: text/plain\r\n\r\nSee below\r\n" +
                "--X\r\nContent-Type: message/rfc822\r\n\r\n" + Encoding.ASCII.GetString(message) + "\r\n--X--\r\n"),
            "archive.mbox" => Encoding.ASCII.GetBytes("From sender@example.test Mon Jan  1 00:00:00 2024\r\n" + Encoding.ASCII.GetString(message) + "\r\n"),
            "message.emlx" => Encoding.ASCII.GetBytes(message.Length + "\n" + Encoding.ASCII.GetString(message) +
                "<?xml version=\"1.0\"?><plist version=\"1.0\"><dict/></plist>"),
            _ => message
        };
    }

    [Fact]
    public void AttachedFileKeepsTheReadingOrderOfItsHandler() {
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddEmailHandlers().AddHandler(new ReaderHandlerRegistration {
            Id = "test.reversed",
            Kind = ReaderInputKind.Unknown,
            Extensions = new[] { ".reversed" },
            ReadStream = static (_, name, _, _) => new[] { "Second", "First" }.Select((text, index) => new ReaderChunk {
                Id = text, Kind = ReaderInputKind.Unknown, Text = text,
                Location = new ReaderLocation { Path = name, LogicalOrder = 1 - index, SourceBlockIndex = 1 - index }
            })
        }).Build();
        byte[] message = Message("multipart/mixed; boundary=X", "7bit",
            Attachment("X", "application/octet-stream", "part.reversed", new byte[] { 1 }) + "--X--\r\n");

        foreach (string text in new[] { reader.ReadDocument(new byte[] { 1 }, "part.reversed").GetText(), reader.ReadDocument(message, "message.eml").GetText() }) {
            Assert.InRange(text.IndexOf("First", StringComparison.Ordinal), 0, text.IndexOf("Second", StringComparison.Ordinal));
        }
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
