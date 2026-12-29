using OfficeIMO.Email;
using OfficeIMO.Reader;
using OfficeIMO.Reader.All;
using OfficeIMO.Reader.Email;
using OfficeIMO.Reader.Html;
using OfficeIMO.Reader.Json;
using OfficeIMO.Reader.Xml;
using System.Text;
using Xunit;

namespace OfficeIMO.Tests;

[Collection("ReaderRegistryNonParallel")]
public sealed class ReaderEmailAttachmentOutcomeTests {
    [Fact]
    public void UnsupportedPayloadIsNotOpenedAndUnavailablePayloadHasItsOwnOutcome() {
        var source = new RefusingContentSource();
        var document = EmailDocument.Create();
        document.AddAttachment(new EmailAttachment { FileName = "opaque.unsupported", ContentSource = source });
        document.AddAttachment(new EmailAttachment { FileName = "unavailable.txt" });
        using var input = new MemoryStream();
        var result = EmailReaderProjection.ProjectEmailDocumentsToStreamResult(new[] { document }, new string?[] { "source.eml" },
            Array.Empty<EmailDiagnostic>(), EmailFileFormat.Eml, "source.eml", input, new ReaderOptions(), CancellationToken.None);
        Assert.Equal(0, source.OpenCount);
        Assert.Contains(result.Diagnostics, value => value.Code == "EMAIL_ATTACHMENT_READER_UNSUPPORTED" && value.Location?.Path == "source.eml!/opaque.unsupported");
        Assert.Contains(result.Diagnostics, value => value.Code == "EMAIL_ATTACHMENT_READER_CONTENT_UNAVAILABLE");
        Assert.Equal("2", result.Metadata.Single(value => value.Name == "AttachmentExtractionSkipped").Value);
        Assert.Equal("0", result.Metadata.Single(value => value.Name == "AttachmentExtractionAttempted").Value);
    }

    [Fact]
    public void UnnamedAttachmentThatFailsWhileBeingReadDoesNotHideTheMessage() {
        var document = EmailDocument.Create();
        document.Body.Text = "Readable body";
        document.AddAttachment(new EmailAttachment { FileName = "damaged", ContentSource = new FailingContentSource() });
        using var input = new MemoryStream();
        var result = EmailReaderProjection.ProjectEmailDocumentsToStreamResult(new[] { document }, new string?[] { "source.eml" },
            Array.Empty<EmailDiagnostic>(), EmailFileFormat.Eml, "source.eml", input, new ReaderOptions(), CancellationToken.None);
        Assert.Contains(result.Chunks, chunk => chunk.Text.Contains("Readable body"));
        Assert.Contains(result.Diagnostics, value => value.Code == "EMAIL_ATTACHMENT_READER_FAILED" && value.Location?.Path == "source.eml!/damaged");
        Assert.Equal("1", result.Metadata.Single(value => value.Name == "AttachmentExtractionFailed").Value);
    }

    [Theory]
    [InlineData(null, "EMAIL_ATTACHMENT_READER_SUCCEEDED")]
    [InlineData(8L, "EMAIL_ATTACHMENT_READER_FAILED")]
    public void UnnamedForwardOnlyAttachmentIsRecognizedWithinTheReadLimits(long? limit, string outcome) {
        // Outlook data files stream their attachments this way. The projection runs inside a handler, where the others are available.
        var reader = new OfficeDocumentReaderBuilder().AddJsonHandler().AddHandler(new ReaderHandlerRegistration {
            Id = "forward-only-test", Kind = ReaderInputKind.Unknown, Extensions = new[] { ".store" },
            ReadDocumentStream = (stream, name, options, token) => {
                var document = EmailDocument.Create();
                document.Body.Text = "Readable body";
                document.AddAttachment(new EmailAttachment { FileName = "export", ContentSource = new ForwardOnlyContentSource("{\"region\":\"North\"}") });
                return EmailReaderProjection.ProjectEmailDocumentsToStreamResult(new[] { document }, new string?[] { "item" },
                    Array.Empty<EmailDiagnostic>(), EmailFileFormat.OutlookMsg, name!, stream, options, token);
            }
        }).Build();
        var result = reader.ReadDocument(new byte[] { 1 }, "mail.store", new ReaderOptions { MaxInputBytes = limit });
        Assert.Contains(result.Chunks, chunk => chunk.Text.Contains("Readable body"));
        Assert.Contains(result.Diagnostics, value => value.Code == outcome);
        Assert.Equal(limit == null, result.Chunks.Any(chunk => chunk.Text.Contains("North")));
    }

    [Theory]
    [InlineData("page", "application/octet-stream")]
    [InlineData("page.bin", "application/octet-stream")]
    [InlineData("page.xml", "text/html")]
    public void HtmlAttachmentIsStillReadAsHtmlWithoutItsConcealedText(string name, string contentType) {
        var message = EmailDocument.Create();
        message.Body.Text = "Readable body";
        message.AddAttachment(new EmailAttachment { FileName = name, ContentType = contentType,
            Content = Encoding.UTF8.GetBytes("<html><body><p>Visible page</p><p>Second line</p><div style='display:none'>Hidden page</div></body></html>") });
        var reader = new OfficeDocumentReaderBuilder().AddHtmlHandler().AddXmlHandler().AddEmailHandler(new ReaderEmailOptions {
            ConcealedTextPolicy = EmailConcealedTextPolicy.ExcludeRemovable
        }).Build();
        var result = reader.ReadDocument(message.ToBytes(), "message.eml");
        Assert.Contains(result.Diagnostics, value => value.Code == "EMAIL_ATTACHMENT_READER_SUCCEEDED");
        Assert.Contains(result.Chunks, chunk => chunk.Text.Contains("Visible page") && chunk.Location.Path == "message.eml!/" + name);
        Assert.DoesNotContain(result.Chunks, chunk => chunk.Text.Contains("Hidden page") || chunk.Text.Contains("<p>"));
    }

    [Theory]
    [InlineData("data.csv", "text/html", ReaderDetectionMode.ContentWhenUnknown)]
    [InlineData("z.zip", "text/html", ReaderDetectionMode.ContentWhenUnknown)]
    [InlineData("z.html", "application/octet-stream", ReaderDetectionMode.PreferContent)]
    public void AttachmentOnlyLabelledAsHtmlKeepsItsFormat(string name, string contentType, ReaderDetectionMode mode) {
        byte[] content = Encoding.UTF8.GetBytes("name,val\nAnn,INSIDE");
        if (name[0] == 'z') {
            using var zip = new MemoryStream();
            using (var archive = new System.IO.Compression.ZipArchive(zip, System.IO.Compression.ZipArchiveMode.Create, leaveOpen: true)) {
                using Stream entry = archive.CreateEntry("data.csv").Open();
                entry.Write(content, 0, content.Length);
            }
            content = zip.ToArray();
        }
        foreach (EmailConcealedTextPolicy policy in new[] { EmailConcealedTextPolicy.Preserve, EmailConcealedTextPolicy.ExcludeRemovable }) {
            var result = ReadAttachment(name, contentType, content, policy, mode);
            Assert.Contains(result.Chunks.SelectMany(chunk => chunk.Tables ?? Array.Empty<ReaderTable>()), table => table.Rows.Any(row => row.SequenceEqual(new[] { "Ann", "INSIDE" })));
        }
    }

    [Theory]
    [InlineData("page.txt", "application/octet-stream", ReaderDetectionMode.PreferContent)]
    [InlineData("page.csv", "text/html", ReaderDetectionMode.ContentWhenUnknown)]
    [InlineData("page.doc", "text/html", ReaderDetectionMode.ContentWhenUnknown)]
    public void HtmlUnderAnotherExtensionStillLosesItsConcealedText(string name, string contentType, ReaderDetectionMode mode) {
        var result = ReadAttachment(name, contentType, Encoding.UTF8.GetBytes("<html><body><p>Visible page</p><div style='display:none'>Hidden page</div></body></html>"),
            EmailConcealedTextPolicy.ExcludeRemovable, mode);
        Assert.Contains(result.Chunks, chunk => chunk.Text.Contains("Visible page"));
        Assert.DoesNotContain(result.Chunks, chunk => chunk.Text.Contains("Hidden page"));
    }

    private static OfficeDocumentReadResult ReadAttachment(string name, string contentType, byte[] content, EmailConcealedTextPolicy policy, ReaderDetectionMode mode) {
        var message = EmailDocument.Create();
        message.Body.Text = "Readable body";
        message.AddAttachment(new EmailAttachment { FileName = name, ContentType = contentType, Content = content });
        var reader = new OfficeDocumentReaderBuilder().AddAllOfficeIMOHandlers()
            .AddEmailHandler(new ReaderEmailOptions { ConcealedTextPolicy = policy }, replaceExisting: true).Build();
        return reader.ReadDocument(message.ToBytes(), "message.eml", new ReaderOptions { DetectionMode = mode });
    }

    private sealed class ForwardOnlyContentSource : IEmailContentSource {
        private readonly byte[] _content;
        internal ForwardOnlyContentSource(string text) => _content = Encoding.UTF8.GetBytes(text);
        public long? Length => _content.Length;
        public Stream OpenRead() => new ForwardOnlyStream(_content);
        public Task<Stream> OpenReadAsync(CancellationToken cancellationToken = default) => Task.FromResult(OpenRead());

        private sealed class ForwardOnlyStream : MemoryStream {
            internal ForwardOnlyStream(byte[] content) : base(content, writable: false) { }
            public override bool CanSeek => false;
            public override long Length => throw new NotSupportedException();
            public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
            public override long Seek(long offset, SeekOrigin loc) => throw new NotSupportedException();
        }
    }

    private sealed class FailingContentSource : IEmailContentSource {
        public long? Length => 4;
        public Stream OpenRead() => new FailingStream();
        public Task<Stream> OpenReadAsync(CancellationToken cancellationToken = default) => Task.FromResult(OpenRead());

        private sealed class FailingStream : MemoryStream {
            internal FailingStream() : base(new byte[4], writable: false) { }
            public override int Read(byte[] buffer, int offset, int count) => throw new IOException("Damaged storage");
#if !NETFRAMEWORK
            public override int Read(Span<byte> buffer) => throw new IOException("Damaged storage");
#endif
        }
    }

    [Fact]
    public void HandlerOutcomesReachDocumentCountsChunksAndSelectiveStoreItemDiagnostics() {
        var reader = new OfficeDocumentReaderBuilder().AddEmailHandlers().AddHandler(new ReaderHandlerRegistration {
            Id = "attachment-outcome-test", Kind = ReaderInputKind.Text, Extensions = new[] { ".outcome" },
            ReadStream = (stream, name, options, token) => {
                if (name == "failed.outcome") throw new InvalidDataException("Sensitive decoder details");
                if (name == "empty.outcome") return Array.Empty<ReaderChunk>();
                return new[] { new ReaderChunk { Text = "Extracted body", Location = new ReaderLocation { SourceBlockKind = "text" } } };
            }
        }).Build();
        var document = EmailDocument.Create().Subject("Outcome evidence");
        foreach (string name in new[] { "succeeded", "failed", "empty" })
            document.AddAttachment(new EmailAttachment { FileName = name + ".outcome", Content = new byte[] { 1 }, ContentType = "application/octet-stream" });
        byte[] bytes = document.ToBytes();
        using var input = new MemoryStream(bytes);
        var result = reader.ReadDocument(input, "source.eml");
        Assert.Equal("3", result.Metadata.Single(value => value.Name == "AttachmentExtractionAttempted").Value);
        foreach (string outcome in new[] { "Succeeded", "Failed", "Empty" })
            Assert.Equal("1", result.Metadata.Single(value => value.Name == "AttachmentExtraction" + outcome).Value);
        Assert.Contains(result.Diagnostics, value => value.Code == "EMAIL_ATTACHMENT_READER_FAILED" && value.Location?.Path == "source.eml!/failed.outcome");
        Assert.Contains(result.Chunks, chunk => chunk.Warnings?.Any(value => value.StartsWith("EMAIL_ATTACHMENT_READER_EMPTY")) == true);
        Assert.DoesNotContain(result.Diagnostics, value => value.Message.Contains("Sensitive decoder details"));
        string root = Path.Combine(Path.GetTempPath(), "officeimo-reader-outcomes-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try {
            File.WriteAllBytes(Path.Combine(root, "source.eml"), bytes);
            using var session = OfficeIMO.Email.Store.EmailStore.Open(root);
            OfficeIMO.Email.Store.EmailStoreItemId id = Assert.Single(session.EnumerateItems()).Id;
            var item = reader.ReadEmailStoreItem(root, id.Value);
            Assert.Contains(item.ItemDiagnostics, value => value.Code == "EMAIL_ATTACHMENT_READER_FAILED" && value.Location!.EndsWith("!/failed.outcome"));
            Assert.Contains(item.ItemDiagnostics, value => value.Code == "EMAIL_ATTACHMENT_READER_EMPTY");
            Assert.Contains(item.ItemDiagnostics, value => value.Code == "EMAIL_ATTACHMENT_READER_SUCCEEDED");
        } finally { Directory.Delete(root, recursive: true); }
    }

    [Fact]
    public void ExtensionlessAttachmentUsesItsDeclaredMediaTypeAndKeepsItsOriginalName() {
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddEmailHandlers().AddJsonHandler().Build();
        byte[] source = Encoding.UTF8.GetBytes(string.Join("\r\n", new[] {
            "MIME-Version: 1.0", "Subject: Data export", "Content-Type: multipart/mixed; boundary=example",
            "", "--example", "Content-Type: text/plain", "", "Data is attached.", "--example",
            "Content-Type: application/json; charset=utf-8",
            "Content-Disposition: attachment; filename=export",
            "", "{\"region\":\"North\",\"total\":900}", "--example--", ""
        }));

        OfficeDocumentReadResult result = reader.ReadDocument(source, "source.eml");

        OfficeDocumentNestedResult attachment = Assert.Single(result.NestedDocuments);
        Assert.Equal("source.eml!/export", attachment.Path);
        Assert.Equal(ReaderInputKind.Json, attachment.Document.Kind);
        Assert.Contains("North", attachment.Document.GetText());
    }

    [Fact]
    public void AttachmentHandlerCancellationPropagates() {
        var reader = new OfficeDocumentReaderBuilder().AddEmailHandlers().AddHandler(new ReaderHandlerRegistration {
            Id = "attachment-cancellation-test", Kind = ReaderInputKind.Text, Extensions = new[] { ".cancel" },
            ReadStream = (stream, name, options, token) => throw new OperationCanceledException()
        }).Build();
        var document = EmailDocument.Create();
        document.AddAttachment(new EmailAttachment { FileName = "attachment.cancel", Content = new byte[] { 1 } });
        using var input = new MemoryStream(document.ToBytes());
        Assert.Throws<OperationCanceledException>(() => reader.ReadDocument(input, "source.eml"));
    }

    private sealed class RefusingContentSource : IEmailContentSource {
        internal int OpenCount { get; private set; }
        public long? Length => 10;
        public Stream OpenRead() { OpenCount++; throw new IOException("Payload must remain deferred"); }
        public Task<Stream> OpenReadAsync(CancellationToken cancellationToken = default) => Task.FromResult(OpenRead());
    }
}
