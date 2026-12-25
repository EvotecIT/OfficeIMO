using OfficeIMO.Email;
using System.Globalization;
using Xunit;

namespace OfficeIMO.Email.Store.Tests;

public sealed class MboxStoreReaderTests {
    [Fact]
    public void SessionDetectsEnumeratesSearchesAndReadsMbox() {
        byte[] bytes = CreateMailboxBytes();
        using var stream = new MemoryStream(bytes);
        using EmailStoreSession session = EmailStoreSession.Open(stream, "archive.mbox");

        EmailStoreItemReference[] references = session.EnumerateItems().ToArray();
        EmailStoreSearchResult result = Assert.Single(session.Search(new EmailStoreQuery(subjectContains: "Second")).Results);
        EmailStoreItem first = session.ReadItem(references[0]);

        Assert.Equal(EmailStoreFormat.Mbox, EmailStoreReader.DetectFormat(stream, "renamed.bin"));
        Assert.Equal(EmailStoreFormat.Mbox, session.Format);
        Assert.Equal("archive", session.DisplayName);
        Assert.Equal(bytes.LongLength, session.SourceLength);
        Assert.Equal(2, references.Length);
        Assert.Equal("Second message", result.Summary.Subject);
        Assert.Equal("first@example.com", first.Document.Properties["Mbox:EnvelopeSender"]);
        Assert.Equal(EmailStoreFormat.Mbox.ToString(), first.Document.Properties["EmailStore:Format"]);
    }

    [Fact]
    public void BomPrefixedMboxIsDetectedWithoutAFileExtension() {
        byte[] mailbox = CreateMailboxBytes();
        byte[] preamble = Encoding.UTF8.GetPreamble();
        var bytes = new byte[preamble.Length + mailbox.Length];
        Buffer.BlockCopy(preamble, 0, bytes, 0, preamble.Length);
        Buffer.BlockCopy(mailbox, 0, bytes, preamble.Length, mailbox.Length);
        using var stream = new MemoryStream(bytes);

        Assert.Equal(EmailStoreFormat.Mbox, EmailStoreReader.DetectFormat(stream, "renamed.bin"));
        using EmailStoreSession session = EmailStoreSession.Open(stream, "renamed.bin");
        Assert.Equal(2, session.EnumerateItems().Count());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void StatedMboxcl2KeepsSeparatorLinesInsideMessages(bool streamAttachments) {
        const string body = "quoted\n\nFrom x@example.com Fri Jul 10 12:00:00 2026\nSubject: Quoted\n\nend\n";
        byte[] bytes = Encoding.ASCII.GetBytes("From a@example.com Fri Jul 10 12:00:00 2026\nSubject: First\nContent-Length: " + body.Length +
            "\n\n" + body + "\nFrom b@example.com Fri Jul 10 13:00:00 2026\nSubject: Second\nContent-Length: 5\n\nlast\n");
        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(bytes), "archive.mbox",
            new EmailStoreReaderOptions { MboxVariant = MboxVariant.Mboxcl2 });

        EmailStoreItem[] items = session.EnumerateItems().Select(reference => session.ReadItem(reference,
            new EmailStoreItemReadOptions { PreferStreamingAttachmentContent = streamAttachments })).ToArray();

        Assert.Equal(new[] { "First", "Second" }, items.Select(item => item.Document.Subject));
        Assert.Contains("Subject: Quoted", items[0].Document.Body.Text, StringComparison.Ordinal);
        Assert.DoesNotContain(session.Diagnostics, diagnostic => diagnostic.Severity != OfficeDiagnosticSeverity.Information);
    }

    [Fact]
    public void PerMessageLimitReportsTheStoreMaxMessageBytesOption() {
        using var stream = new MemoryStream(CreateMailboxBytes());
        var options = new EmailStoreReaderOptions {
            MaxInputBytes = stream.Length + 1,
            MaxMessageBytes = 64
        };

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            EmailStoreSession.Open(stream, "archive.mbox", options));

        Assert.Equal(nameof(EmailStoreReaderOptions.MaxMessageBytes), exception.LimitName);
    }

    [Fact]
    public void OpeningMboxStreamsWithoutRequestingTheWholeAggregate() {
        byte[] bytes = CreateLargeMailboxBytes();
        // Indexing and source identity scans remain bounded independently of the aggregate size.
        Assert.True(bytes.Length > 64 * 1024);
        using var stream = new MaximumReadSizeStream(bytes, 64 * 1024);

        using EmailStoreSession session = EmailStoreSession.Open(stream, "large.mbox");

        Assert.Equal(2, session.Folders.Single().ItemCount);
        Assert.Equal(2, session.EnumerateItems().Count());
    }

    [Fact]
    public void MboxCountsTheAttachmentsOfOneItemWhenOpenedAndOfAllItemsWhenReadAtOnce() {
        using var stream = new MemoryStream(CreateMailboxWithAttachments());
        var options = new EmailStoreReaderOptions {
            MaxAttachmentBytes = 10,
            MaxTotalAttachmentBytes = 10
        };

        using EmailStoreSession session = EmailStoreSession.Open(stream, "attachments.mbox", options);
        Assert.All(session.EnumerateItems(), reference =>
            Assert.Equal(6, Assert.Single(session.ReadItem(reference).Document.Attachments).Content!.Length));
        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => session.ReadAll());

        Assert.Equal(nameof(EmailStoreReaderOptions.MaxTotalAttachmentBytes), exception.LimitName);
        Assert.Equal(12, exception.Actual);
    }

    [Fact]
    public void SelectiveMboxReadsOnlyDecodeRequestedAttachmentContent() {
        using var stream = new MemoryStream(CreateMailboxWithAttachments());
        using EmailStoreSession session = EmailStoreSession.Open(stream, "attachments.mbox");
        EmailStoreItemReference reference = session.EnumerateItems().First();
        var metadataOnly = new EmailStoreItemReadOptions { Parts = EmailStoreItemReadParts.AttachmentMetadata };

        EmailStoreItem metadataItem = session.ReadItem(reference, metadataOnly);
        EmailStoreItem contentItem = session.ReadItem(reference,
            new EmailStoreItemReadOptions { Parts = EmailStoreItemReadParts.AttachmentContent });

        Assert.Equal(EmailStoreItemReadParts.All & ~(EmailStoreItemReadParts.AttachmentContent | EmailStoreItemReadParts.EmbeddedItems),
            metadataItem.LoadedParts);
        Assert.Null(Assert.Single(metadataItem.Document.Attachments).Content);
        Assert.False(metadataItem.LoadedParts.HasFlag(EmailStoreItemReadParts.AttachmentContent));
        Assert.Equal(EmailStoreItemReadParts.All & ~EmailStoreItemReadParts.EmbeddedItems, contentItem.LoadedParts);
        Assert.True(contentItem.LoadedParts.HasFlag(EmailStoreItemReadParts.AttachmentContent));
        Assert.Equal("123456", Encoding.ASCII.GetString(
            Assert.Single(contentItem.Document.Attachments).Content!));
    }

    [Fact]
    public void SelectedMboxReadsDoNotDelegateThroughSingleByteBufferReads() {
        using var stream = new RejectSingleByteBufferReadStream(CreateMailboxBytes());
        using EmailStoreSession session = EmailStoreSession.Open(stream, "archive.mbox");
        EmailStoreItemReference reference = session.EnumerateItems().First();

        EmailStoreItem item = session.ReadItem(reference);

        Assert.Equal("First message", item.Document.Subject);
    }

    [Fact]
    public void RepeatedMboxReadsDoNotDuplicateIndexedDiagnostics() {
        byte[] bytes = Encoding.ASCII.GetBytes(
            "From sender@example.com Fri Jul 10 12:00:00 2026\nplain body\n");
        using var stream = new MemoryStream(bytes);
        using EmailStoreSession session = EmailStoreSession.Open(stream, "diagnostics.mbox");
        EmailStoreItemReference reference = Assert.Single(session.EnumerateItems());
        int indexedCount = session.Diagnostics.Count;

        session.ReadItem(reference);
        session.ReadItem(reference);

        Assert.True(indexedCount > 0);
        Assert.Equal(indexedCount, session.Diagnostics.Count);
    }

    [Fact]
    public void BulkMboxReadHashesTheArchiveOnlyAtItsBoundaries() {
        byte[] pair = CreateMailboxBytes();
        byte[] archive = new byte[pair.Length * 10];
        for (int index = 0; index < 10; index++) Buffer.BlockCopy(pair, 0, archive, index * pair.Length, pair.Length);
        using var stream = new CountingReadStream(archive);
        using EmailStoreSession session = EmailStoreSession.Open(stream, "bulk.mbox");
        stream.BytesRead = 0;

        EmailStoreReadResult result = session.ReadAll();

        Assert.Equal(20, Assert.Single(result.Store.Folders).Items.Count);
        Assert.True(stream.BytesRead < archive.Length * 8L,
            $"Bulk read consumed {stream.BytesRead} bytes from a {archive.Length}-byte archive.");
    }

    [Fact]
    public void MboxStoreCanExportThroughTheSharedSessionBoundary() {
        string destination = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".mbox");
        try {
            using var stream = new MemoryStream(CreateMailboxBytes());
            using EmailStoreSession session = EmailStoreSession.Open(stream, "source.mbox");

            EmailStoreMboxExportReport report = session.SaveAsMbox(destination);
            EmailMailbox mailbox = EmailMailbox.Load(destination);

            Assert.False(report.WasTruncated);
            Assert.Equal(2, report.Entries.Count);
            Assert.Equal(new[] { "First message", "Second message" },
                mailbox.Messages.Select(entry => entry.Document.Subject));
            Assert.Equal(new[] { "first@example.com", "second@example.com" },
                mailbox.Messages.Select(entry => entry.EnvelopeSender));
            Assert.Equal(new[] {
                new DateTimeOffset(2026, 7, 17, 9, 0, 0, TimeSpan.Zero),
                new DateTimeOffset(2026, 7, 17, 10, 0, 0, TimeSpan.Zero)
            }, mailbox.Messages.Select(entry => entry.EnvelopeDate!.Value));
        } finally {
            if (File.Exists(destination)) File.Delete(destination);
        }
    }

    [Fact]
    public void MboxStoreExportPreservesAnUnparseableRawEnvelopeLine() {
        const string rawFromLine = "From vendor@example.test Vendor-Date-Token";
        byte[] source = Encoding.ASCII.GetBytes(rawFromLine +
            "\nDate: Fri, 17 Jul 2026 09:00:00 +0000\nSubject: Vendor envelope\n\nBody\n");
        string destination = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".mbox");
        try {
            using var stream = new MemoryStream(source);
            using EmailStoreSession session = EmailStoreSession.Open(stream, "source.mbox");

            EmailStoreMboxExportReport report = session.SaveAsMbox(destination);
            EmailMailboxEntry exported = Assert.Single(EmailMailbox.Load(destination).Messages);

            Assert.Equal(1, report.SucceededCount);
            Assert.StartsWith(rawFromLine + "\n", File.ReadAllText(destination),
                StringComparison.Ordinal);
            Assert.Equal(rawFromLine, exported.RawFromLine);
            Assert.Null(exported.EnvelopeDate);
        } finally {
            if (File.Exists(destination)) File.Delete(destination);
        }
    }

    [Fact]
    public void MboxStoreCannotExportOverItsOwnFileBackedSource() {
        string source = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".mbox");
        byte[] original = CreateMailboxBytes();
        try {
            File.WriteAllBytes(source, original);
            using EmailStoreSession session = EmailStoreSession.Open(source);

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
                session.SaveAsMbox(source,
                    new EmailStoreMboxExportOptions()));

            Assert.Contains("source store", exception.Message, StringComparison.OrdinalIgnoreCase);
            Assert.Equal(original, File.ReadAllBytes(source));
        } finally {
            if (File.Exists(source)) File.Delete(source);
        }
    }

    [Fact]
    public void MboxExportContinuesAfterAMessageExceedsTheWriterLimit() {
        string destination = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".mbox");
        try {
            var sourceMailbox = EmailMailbox.Create();
            sourceMailbox.AddMessage(new EmailMailboxEntry(EmailDocument.Create()
                .Subject("Oversized")
                .Body(mailBody => { mailBody.Text = new string('x', 65_536); })));
            sourceMailbox.AddMessage(new EmailMailboxEntry(EmailDocument.Create()
                .Subject("Valid")
                .Body(mailBody => { mailBody.Text = "Small body"; })));
            using var stream = new MemoryStream(sourceMailbox.ToBytes());
            using EmailStoreSession session = EmailStoreSession.Open(stream, "source.mbox");

            EmailStoreMboxExportReport report = session.SaveAsMbox(destination,
                new EmailStoreMboxExportOptions { LossPolicy = OfficeLossPolicy.Report, MessageOptions = { MaxOutputBytes = 4_096 } });

            Assert.Equal(2, report.Entries.Count);
            Assert.Equal(1, report.SucceededCount);
            Assert.Contains(report.Entries, entry => entry.Diagnostics.Any(diagnostic =>
                diagnostic.Code == "EMAIL_STORE_EXPORT_ITEM_LIMIT" &&
                diagnostic.Message.Contains(nameof(EmailSaveOptions.MaxOutputBytes),
                    StringComparison.Ordinal)));
            Assert.Equal("Valid", Assert.Single(EmailMailbox.Load(destination).Messages).Document.Subject);
        } finally {
            if (File.Exists(destination)) File.Delete(destination);
        }
    }

    private static byte[] CreateMailboxBytes() {
        var mailbox = EmailMailbox.Create();
        mailbox.AddMessage(new EmailMailboxEntry(EmailDocument.Create()
            .Subject("First message")
            .From(new EmailAddress("sender@example.com"))) {
            EnvelopeSender = "first@example.com",
            EnvelopeDate = new DateTimeOffset(2026, 7, 17, 9, 0, 0, TimeSpan.Zero)
        });
        mailbox.AddMessage(new EmailMailboxEntry(EmailDocument.Create()
            .Subject("Second message")
            .From(new EmailAddress("sender@example.com"))) {
            EnvelopeSender = "second@example.com",
            EnvelopeDate = new DateTimeOffset(2026, 7, 17, 10, 0, 0, TimeSpan.Zero)
        });
        return mailbox.ToBytes();
    }

    private static byte[] CreateLargeMailboxBytes() {
        var mailbox = EmailMailbox.Create();
        for (int index = 0; index < 2; index++) {
            var document = EmailDocument.Create()
                .Subject("Large " + index.ToString(CultureInfo.InvariantCulture));
            document.Body.Text = new string((char)('a' + index), 100_000);
            mailbox.AddMessage(new EmailMailboxEntry(document));
        }
        return mailbox.ToBytes();
    }

    private static byte[] CreateMailboxWithAttachments() {
        string message =
            "Subject: Attachment\r\nMIME-Version: 1.0\r\n" +
            "Content-Type: multipart/mixed; boundary=store-boundary\r\n\r\n" +
            "--store-boundary\r\nContent-Type: text/plain\r\n\r\nBody\r\n" +
            "--store-boundary\r\nContent-Type: application/octet-stream\r\n" +
            "Content-Disposition: attachment; filename=payload.bin\r\n" +
            "Content-Transfer-Encoding: base64\r\n\r\nMTIzNDU2\r\n" +
            "--store-boundary--\r\n";
        string mailbox =
            "From first@example.test Fri Jul 17 09:00:00 2026\r\n" + message +
            "From second@example.test Fri Jul 17 10:00:00 2026\r\n" + message;
        return Encoding.ASCII.GetBytes(mailbox);
    }

    private sealed class MaximumReadSizeStream : MemoryStream {
        private readonly int _maximumReadSize;

        internal MaximumReadSizeStream(byte[] bytes, int maximumReadSize) : base(bytes, writable: false) {
            _maximumReadSize = maximumReadSize;
        }

        public override int Read(byte[] buffer, int offset, int count) {
            if (count > _maximumReadSize) {
                throw new InvalidOperationException("The mbox reader requested an aggregate-sized buffer.");
            }
            return base.Read(buffer, offset, count);
        }
    }

    private sealed class CountingReadStream : MemoryStream {
        internal CountingReadStream(byte[] bytes) : base(bytes, writable: false) { }
        internal long BytesRead { get; set; }

        public override int Read(byte[] buffer, int offset, int count) {
            int read = base.Read(buffer, offset, count);
            BytesRead += read;
            return read;
        }

        public override int ReadByte() {
            int value = base.ReadByte();
            if (value >= 0) BytesRead++;
            return value;
        }
    }

    private sealed class RejectSingleByteBufferReadStream : MemoryStream {
        internal RejectSingleByteBufferReadStream(byte[] bytes) : base(bytes, writable: false) { }

        public override int Read(byte[] buffer, int offset, int count) {
            if (count == 1) {
                throw new InvalidOperationException(
                    "Selected mbox reads must use the source stream's ReadByte implementation.");
            }
            return base.Read(buffer, offset, count);
        }
    }
}
