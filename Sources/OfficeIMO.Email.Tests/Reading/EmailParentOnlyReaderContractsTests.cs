using OfficeIMO.Email.Store;
using OfficeIMO.Reader;
using OfficeIMO.Reader.Email;

namespace OfficeIMO.Email.Tests;

public sealed class EmailParentOnlyReaderContractsTests {
    private static byte[] AppleMailEnvelope() {
        const string message = "Subject: parent\r\nMIME-Version: 1.0\r\nContent-Type: multipart/mixed; boundary=outer\r\n\r\n" +
            "--outer\r\nContent-Type: multipart/mixed; boundary=inner\r\n\r\n" +
            "--inner\r\nContent-Type: text/plain\r\n\r\nbody\r\n--inner--\r\n" +
            "--outer\r\nContent-Type: message/rfc822\r\nContent-Disposition: attachment; filename=child.eml\r\n\r\n" +
            "Subject: child\r\n\r\nchild text\r\n--outer--\r\n";
        return Encoding.ASCII.GetBytes(message.Length.ToString(System.Globalization.CultureInfo.InvariantCulture) + "\n" + message);
    }

    [Theory]
    [InlineData(nameof(EmailLoadOptions.MaxHeaderBytes))]
    [InlineData(nameof(EmailLoadOptions.MaxHeaderCount))]
    [InlineData(nameof(EmailLoadOptions.MaxPartCount))]
    [InlineData(nameof(EmailLoadOptions.MaxMimeDepth))]
    public void EmlxRespectsMessageLimits(string limit) {
        var options = new EmailLoadOptions { SourceName = "parent.emlx" };
        switch (limit) {
            case nameof(EmailLoadOptions.MaxHeaderBytes): options.MaxHeaderBytes = 8; break;
            case nameof(EmailLoadOptions.MaxHeaderCount): options.MaxHeaderCount = 1; break;
            case nameof(EmailLoadOptions.MaxPartCount): options.MaxPartCount = 1; break;
            case nameof(EmailLoadOptions.MaxMimeDepth): options.MaxMimeDepth = 1; break;
        }
        var error = Assert.Throws<OfficeLimitExceededException>(() => EmailDocument.Load(AppleMailEnvelope(), options));
        Assert.Equal(limit, error.LimitName);
    }

    [Fact]
    public void EmlxPreservesTheEnvelopeIncludingItsMetadata() {
        byte[] trailer = Encoding.ASCII.GetBytes("\n<?xml version=\"1.0\"?><plist version=\"1.0\"><dict><key>flags</key><integer>1</integer></dict></plist>");
        byte[] bytes = AppleMailEnvelope().Concat(trailer).ToArray();
        OfficeConversionReport? report = null;
        using var loaded = EmailDocument.Load(bytes, new EmailLoadOptions {
            SourceName = "parent.emlx", PreserveRawSource = true, OnReport = value => report = value
        });
        Assert.Equal(bytes, loaded.RawSource);
        Assert.NotSame(bytes, loaded.RawSource);
        Assert.DoesNotContain(Assert.IsType<EmailLoadReport>(report).NativeDiagnostics,
            diagnostic => diagnostic.Code == "EMAIL_STREAMING_RAW_SOURCE_NOT_RETAINED");
    }

    [Fact]
    public void EmlxTemporaryAttachmentsBelongToTheLoadedDocument() {
        using var source = EmailDocument.Create();
        source.Body.Text = "body";
        byte[] payload = { 1, 2, 3 };
        source.AddAttachment(new EmailAttachment { FileName = "payload.bin", ContentType = "application/octet-stream", Content = payload });
        byte[] envelope = source.ToBytes(new EmailSaveOptions { Format = EmailFileFormat.Emlx });
        using var loaded = EmailDocument.Load(envelope, new EmailLoadOptions {
            SourceName = "message.emlx", ContentStorage = EmailReadContentStorage.TemporaryFiles
        });
        EmailAttachment attachment = Assert.Single(loaded.Attachments);
        Assert.Null(attachment.Content);
        Assert.NotNull(attachment.ContentSource);
        using (Stream stream = attachment.OpenContentStream()) {
            using var copy = new MemoryStream();
            stream.CopyTo(copy);
            Assert.Equal(payload, copy.ToArray());
        }
        loaded.Dispose();
        Assert.Throws<ObjectDisposedException>(() => attachment.OpenContentStream());
    }

    [Fact]
    public async Task EmlxHonorsEmbeddedMessagePolicyForTheWholeLoad() {
        byte[] envelope = AppleMailEnvelope();
        using var full = EmailDocument.Load(envelope, new EmailLoadOptions { SourceName = "parent.emlx" });
        Assert.Equal("child", Assert.Single(full.Attachments).EmbeddedDocument!.Subject);
        using var stream = new MemoryStream(envelope);
        int reports = 0;
        using var parent = await EmailDocument.LoadAsync(stream, new EmailLoadOptions {
            SourceName = "parent.emlx", IncludeEmbeddedMessages = false, OnReport = _ => reports++
        });
        Assert.Equal("parent", parent.Subject);
        Assert.Null(Assert.Single(parent.Attachments).EmbeddedDocument);
        Assert.Equal(1, reports);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task MailboxSpecificMessageLimitSurvivesDirectMessageDefaults(bool asynchronous) {
        byte[] mailbox = Encoding.ASCII.GetBytes("From sender@example.test Wed Sep 30 12:00:00 2026\nSubject: bounded\n\n" + new string('x', 100));
        var reader = new OfficeDocumentReaderBuilder().AddEmailHandler(new ReaderEmailOptions {
            MailboxOptions = new EmailMailboxLoadOptions { MessageOptions = new EmailLoadOptions { MaxInputBytes = 32 } }
        }).Build();
        using var source = new MemoryStream(mailbox);
        OfficeLimitExceededException exception = asynchronous
            ? await Assert.ThrowsAsync<OfficeLimitExceededException>(() => reader.ReadDocumentAsync(source, "mail.mbox"))
            : Assert.Throws<OfficeLimitExceededException>(() => reader.ReadDocument(source, "mail.mbox"));
        Assert.Equal(nameof(EmailLoadOptions.MaxInputBytes), exception.LimitName);
    }

    [Theory]
    [InlineData("emlx")]
    [InlineData("mbox")]
    public async Task ParentOnlyPolicyExcludesOpaqueMailArtifactsAcrossProjectionRoutes(string extension) {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-parent-artifact-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try {
            var child = EmailDocument.Create();
            child.Body.Text = "opaque child scope marker";
            byte[] childPayload = child.ToBytes();
            byte[] artifact = Encoding.ASCII.GetBytes(extension == "emlx" ? childPayload.Length + "\n"
                : "From sender@example.test Wed Sep 30 12:00:00 2026\n").Concat(childPayload).ToArray();
            var parent = EmailDocument.Create();
            parent.Body.Text = "parent scope marker";
            parent.AddAttachment(new EmailAttachment {
                FileName = "child." + extension, ContentType = "application/octet-stream", Content = artifact
            });
            byte[] payload = parent.ToBytes();
            var defaultReader = new OfficeDocumentReaderBuilder().AddEmailHandler().AddEmailStoreHandler().Build();
            using (var source = new MemoryStream(payload)) {
                Assert.Contains(defaultReader.ReadDocument(source, "parent.eml").Chunks,
                    chunk => chunk.Text.Contains("opaque child scope marker"));
            }
            var policy = new ReaderEmailStoreOptions { ItemReadOptions = new EmailStoreItemReadOptions {
                Parts = EmailStoreItemReadParts.All & ~EmailStoreItemReadParts.EmbeddedItems
            } };
            // The nested store handler keeps its defaults; exclusion belongs to the parent projection.
            var reader = new OfficeDocumentReaderBuilder().AddEmailHandler(new ReaderEmailOptions {
                MessageOptions = new EmailLoadOptions { IncludeEmbeddedMessages = false }
            }).AddEmailStoreHandler().Build();
            using (var source = new MemoryStream(payload)) AssertParentOnly(reader.ReadDocument(source, "parent.eml").Chunks);
            using (var source = new MemoryStream(payload)) AssertParentOnly((await reader.ReadDocumentAsync(source, "parent.eml")).Chunks);
            File.WriteAllBytes(Path.Combine(root, "parent.eml"), payload);
            AssertParentOnly(Assert.Single(EmailStoreItemReader.Read(reader, root, emailStoreOptions: policy)).Chunks);
            var aggregateReader = new OfficeDocumentReaderBuilder().AddEmailHandler().AddEmailStoreHandler(policy).Build();
            byte[] emlx = Encoding.ASCII.GetBytes(payload.Length + "\n").Concat(payload).ToArray();
            using var aggregateSource = new MemoryStream(emlx);
            AssertParentOnly(aggregateReader.ReadDocument(aggregateSource, "parent.emlx").Chunks);
        } finally { Directory.Delete(root, recursive: true); }
    }

    private static void AssertParentOnly(IReadOnlyList<ReaderChunk> chunks) {
        Assert.Contains(chunks, chunk => chunk.Text.Contains("parent scope marker"));
        Assert.DoesNotContain(chunks, chunk => chunk.Text.Contains("opaque child scope marker"));
        Assert.Contains(chunks, chunk => chunk.Text.Contains("child."));
        Assert.Contains(chunks, chunk => chunk.Location.SourceBlockKind == "email-attachment");
    }
}
