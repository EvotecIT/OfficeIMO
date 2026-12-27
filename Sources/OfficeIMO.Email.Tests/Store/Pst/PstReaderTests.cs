using System.Globalization;
using OfficeIMO.Email;

namespace OfficeIMO.Email.Store.Tests;

public sealed class PstReaderTests {
    [Fact]
    public void DetectsPstAndOstFromTheNdbClientSignatureWithoutConsumingTheStream() {
        using var pst = new MemoryStream(PstTestFileBuilder.Create());
        using var ost = new MemoryStream(PstTestFileBuilder.Create(ost: true));
        pst.Position = 7;
        ost.Position = 9;

        Assert.Equal(EmailStoreFormat.Pst, EmailStore.DetectFormat(pst, "wrong.ost"));
        Assert.Equal(EmailStoreFormat.Ost, EmailStore.DetectFormat(ost, "wrong.pst"));
        Assert.Equal(7, pst.Position);
        Assert.Equal(9, ost.Position);
    }

    [Fact]
    public void ReadsUnicodePstHierarchyAndProjectsMessagesThroughOfficeImoEmail() {
        using var stream = new MemoryStream(PstTestFileBuilder.Create());

        EmailStoreReadResult result = EmailStore.ReadAll(stream, "mailbox.pst");

        Assert.False(result.HasErrors);
        Assert.Equal(EmailStoreFormat.Pst, result.Store.Format);
        Assert.Equal("Test Store", result.Store.DisplayName);
        Assert.Equal(2, result.Store.Folders.Count);
        EmailStoreFolder root = Assert.Single(result.Store.Folders, folder => folder.ParentId == null);
        Assert.Equal("Root", root.Name);
        Assert.Equal(EmailStoreSpecialFolderKind.Root, root.SpecialFolderKind);
        Assert.Equal(EmailStoreFolderClassificationSource.SourceIdentifier, root.ClassificationSource);
        EmailStoreFolder inbox = Assert.Single(result.Store.Folders, folder => folder.Name == "Inbox");
        Assert.Equal(root.Id, inbox.ParentId);
        Assert.Equal(EmailStoreSpecialFolderKind.Inbox, inbox.SpecialFolderKind);
        Assert.Equal(EmailStoreFolderClassificationSource.DisplayName, inbox.ClassificationSource);
        Assert.False(inbox.IsSearchFolder);
        EmailStoreItem message = Assert.Single(inbox.Items);
        Assert.Equal("Synthetic PST message", message.Document.Subject);
        Assert.Equal("Body from the PST property context", message.Document.Body.Text);
        Assert.Equal("IPM.Note", message.Document.MessageClass);
        Assert.Equal("Pst", message.Document.Properties["EmailStore:Format"]);
    }

    [Fact]
    public void SummaryProjectionCountsFilteredPstPropertyRecordsAgainstTheScanLimit() {
        using var stream = new MemoryStream(PstTestFileBuilder.Create());
        using EmailStore session = EmailStore.Open(
            stream,
            "mailbox.pst",
            new EmailStoreReaderOptions { MaxPropertiesPerItem = 2 });

        EmailStoreItemReference reference = Assert.Single(session.EnumerateItems());
        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(
            () => session.ReadSummary(reference));

        Assert.Equal(nameof(EmailStoreReaderOptions.MaxPropertiesPerItem), exception.LimitName);
        Assert.Equal(3, exception.Actual);
        Assert.Equal(2, exception.Limit);
    }

    [Fact]
    public void ReadsAnsiPstHierarchyAndProjectsMessagesThroughOfficeImoEmail() {
        using var stream = new MemoryStream(PstTestFileBuilder.Create(ansi: true));

        EmailStoreReadResult result = EmailStore.ReadAll(stream, "mailbox.pst");

        Assert.False(result.HasErrors);
        Assert.Equal("Test Store", result.Store.DisplayName);
        EmailStoreFolder inbox = Assert.Single(result.Store.Folders, folder => folder.Name == "Inbox");
        EmailStoreItem message = Assert.Single(inbox.Items);
        Assert.Equal("Synthetic PST message", message.Document.Subject);
        Assert.Equal("Body from the PST property context", message.Document.Body.Text);
    }

    [Theory]
    [InlineData(932, 65001)]
    [InlineData(null, 932)]
    public void ReadsAnsiSubjectAfterTheBinaryPrefixLengthUsingTheMessageCodePageWhenPresent(
        int? messageCodePage, int internetCodePage) {
        string prefix = new string('A', 126) + ": ";
        // CP932 decodes the length byte 0x81 and the first 'A' (0x41) together if given the whole property.
        byte[] storedSubject = new byte[] { 0x01, 0x81 }.Concat(Encoding.ASCII.GetBytes(prefix))
            .Concat(new byte[] { 0x93, 0xFA, 0x96, 0x7B, 0x00 }).ToArray();
        using var stream = new MemoryStream(PstTestFileBuilder.Create(
            ansi: true, ansiSubject: (storedSubject, internetCodePage, messageCodePage)));
        using EmailStore session = EmailStore.Open(stream, "mailbox.pst");
        EmailStoreItemReference reference = Assert.Single(session.EnumerateItems());

        string expected = prefix + "日本";
        Assert.Equal(expected, session.ReadSummary(reference).Subject);
        EmailDocument document = session.ReadItem(reference).Document;
        Assert.Equal(expected, document.Subject);
        Assert.Equal(storedSubject, document.MapiProperties.GetMapiProperty(MapiKnownProperties.PidTag.Subject)?.RawData);
    }

    [Fact]
    public void ReadsCyclicEncodedPstDataBlocks() {
        using var stream = new MemoryStream(PstTestFileBuilder.Create(cryptMethod: 2));

        EmailStoreReadResult result = EmailStore.ReadAll(stream, "mailbox.pst");

        Assert.False(result.HasErrors);
        EmailStoreItem message = Assert.Single(
            Assert.Single(result.Store.Folders, folder => folder.Name == "Inbox").Items);
        Assert.Equal("Synthetic PST message", message.Document.Subject);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ReadsModernFourKilobyteOstBlocks(bool compressed) {
        using var stream = new MemoryStream(PstTestFileBuilder.Create(
            ost: true, fourK: true, compressBlocks: compressed));

        EmailStoreReadResult result = EmailStore.ReadAll(stream, "mailbox.ost");

        Assert.False(result.HasErrors);
        Assert.Equal(EmailStoreFormat.Ost, result.Store.Format);
        EmailStoreItem message = Assert.Single(
            Assert.Single(result.Store.Folders, folder => folder.Name == "Inbox").Items);
        Assert.Equal("Synthetic PST message", message.Document.Subject);
        Assert.Equal("Body from the PST property context", message.Document.Body.Text);
    }

    [Fact]
    public void ProjectsEmbeddedPstMessagesFromAttachmentSubnodes() {
        using var stream = new MemoryStream(PstTestFileBuilder.Create(includeEmbeddedMessage: true));

        EmailStoreReadResult result = EmailStore.ReadAll(stream, "mailbox.pst");

        Assert.False(result.HasErrors);
        EmailStoreItem message = Assert.Single(
            Assert.Single(result.Store.Folders, folder => folder.Name == "Inbox").Items);
        EmailAttachment attachment = Assert.Single(message.Document.Attachments);
        Assert.Equal(5, attachment.MapiAttachMethod);
        Assert.Equal("forwarded.msg", attachment.FileName);
        Assert.Null(attachment.Content);
        Assert.True(attachment.Length > 0);
        Assert.NotNull(attachment.EmbeddedDocument);
        Assert.Equal("Embedded PST message", attachment.EmbeddedDocument!.Subject);
        Assert.Equal("Body from the embedded PST item", attachment.EmbeddedDocument.Body.Text);
    }

    [Fact]
    public void EmbeddedPstObjectAttachmentsHonorAttachmentByteLimit() {
        using var stream = new MemoryStream(PstTestFileBuilder.Create(
            includeEmbeddedMessage: true));
        var options = new EmailStoreReaderOptions {
            MaxAttachmentBytes = 16,
            MaxTotalAttachmentBytes = 1024
        };

        Assert.Throws<OfficeLimitExceededException>(() =>
            EmailStore.ReadAll(stream, "mailbox.pst", options));
    }

    [Fact]
    public void ExhaustedEmbeddedPstObjectBudgetReportsTheAttachmentLimit() {
        var budget = new PstDecodedObjectBudget(16);
        budget.Add(16);

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            PstStoreReader.GetEmbeddedMessageMaximumDecodedBytes(128, budget, 16));

        Assert.Equal(nameof(EmailStoreReaderOptions.MaxAttachmentBytes), exception.LimitName);
        Assert.Equal(17, exception.Actual);
        Assert.Equal(16, exception.Limit);
    }

    [Fact]
    public void EmbeddedPstObjectMetadataDoesNotReserveUndecodedPayloadBytes() {
        using var stream = new MemoryStream(PstTestFileBuilder.Create(includeEmbeddedMessage: true));
        var options = new EmailStoreReaderOptions {
            MaxAttachmentBytes = 16,
            MaxTotalAttachmentBytes = 16
        };
        using EmailStore session = EmailStore.Open(stream, "mailbox.pst", options);
        EmailStoreItemReference reference = Assert.Single(session.EnumerateItems());

        EmailStoreItem item = session.ReadItem(reference,
            new EmailStoreItemReadOptions { Parts = EmailStoreItemReadParts.AttachmentMetadata });

        EmailAttachment attachment = Assert.Single(item.Document.Attachments);
        Assert.Equal(5, attachment.MapiAttachMethod);
        Assert.Null(attachment.EmbeddedDocument);
    }

    [Fact]
    public void StoreProjectionOptionsPreserveSelectiveDecodedPropertyLimit() {
        var storeOptions = new EmailStoreReaderOptions { MaxDecodedPropertyBytes = 4_096 };

        EmailLoadOptions projectionOptions = EmailStoreMessageReader.CreateOptions(
            storeOptions,
            includeAttachmentContent: false,
            maxDecodedPropertyBytes: 128);

        Assert.Equal(128, projectionOptions.MaxDecodedPropertyBytes);
    }

    [Fact]
    public void PreservesEmbeddedAttachmentMetadataWhenDepthLimitIsZero() {
        using var stream = new MemoryStream(PstTestFileBuilder.Create(includeEmbeddedMessage: true));
        var options = new EmailStoreReaderOptions { MaxNestedMessageDepth = 0 };

        EmailStoreReadResult result = EmailStore.ReadAll(stream, "mailbox.pst", options);

        EmailAttachment attachment = Assert.Single(
            Assert.Single(result.Store.Folders, folder => folder.Name == "Inbox").Items.Single().Document.Attachments);
        Assert.Null(attachment.EmbeddedDocument);
        Assert.Contains(result.Diagnostics,
            diagnostic => diagnostic.Code == "EMAIL_STORE_PST_EMBEDDED_DEPTH_LIMIT");
    }

    [Fact]
    public void AttachmentsThatShareBlocksCountAgainstOneItem() {
        // Eight attachments with one long name in one block. Each fits the limit, all of them don't.
        EmailStoreReaderOptions options = new() { MaxDecodedPropertyBytes = 16 * 1024 };
        Assert.Equal(2, Read(attachments: 2, subnodes: 1, nameLength: 3000).Document.Attachments.Count);
        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(
            () => Read(attachments: 8, subnodes: 1, nameLength: 3000));
        Assert.Equal(nameof(EmailStoreReaderOptions.MaxDecodedPropertyBytes), exception.LimitName);

        // Attachments that list the same subnodes, more than a file of this size can hold.
        Assert.Throws<InvalidDataException>(() => Read(attachments: 150, subnodes: 150, nameLength: 1));

        EmailStoreItem Read(int attachments, int subnodes, int nameLength) {
            using var stream = new MemoryStream(PstTestFileBuilder.Create(attachmentContent: new byte[] { 1 },
                string8AttachmentFileName: Encoding.ASCII.GetBytes(new string('n', nameLength)),
                attachmentCount: attachments, attachmentSubnodeCount: subnodes));
            using EmailStore session = EmailStore.Open(stream, "mailbox.pst", options);
            return session.ReadItem(Assert.Single(session.EnumerateItems()));
        }
    }

    [Fact]
    public void SelectiveReadsSkipBodiesRecipientsAndAttachments() {
        using var stream = new MemoryStream(PstTestFileBuilder.Create(
            attachmentContent: Encoding.UTF8.GetBytes("private payload")));
        using EmailStore session = EmailStore.Open(stream, "mailbox.pst");
        EmailStoreItemReference reference = Assert.Single(session.EnumerateItems());

        EmailStoreItem item = session.ReadItem(reference,
            new EmailStoreItemReadOptions { Parts = EmailStoreItemReadParts.Metadata });

        Assert.Equal(EmailStoreItemReadParts.Metadata, item.LoadedParts);
        Assert.Equal("Synthetic PST message", item.Document.Subject);
        Assert.Null(item.Document.Body.Text);
        Assert.Empty(item.Document.Recipients);
        Assert.Empty(item.Document.Attachments);
    }

    [Fact]
    public void RecipientValuesCountOnceAgainstTheLimitOfAnItem() {
        const int count = 1000;
        string path = Path.Combine(Path.GetTempPath(), "officeimo-pst-recipients-" + Guid.NewGuid().ToString("N") + ".pst");
        try {
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path)) {
                var message = new EmailDocument { Subject = "Many recipients" };
                for (int index = 0; index < count; index++) {
                    message.AddRecipient(EmailRecipientKind.To, new EmailAddress("person" + index.ToString(CultureInfo.InvariantCulture) + "@example.com", new string('n', 1400)));
                }
                writer.AddItem(writer.AddFolder("Inbox"), message);
                writer.Complete();
            }

            using EmailStore session = EmailStore.Open(path, new EmailStoreReaderOptions { MaxDecodedPropertyBytes = new FileInfo(path).Length });
            Assert.Equal(count, session.ReadItem(Assert.Single(session.EnumerateItems())).Document.Recipients.Count);
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void PreservesFolderClassificationWhenASessionMaterializesTheStore() {
        using var stream = new MemoryStream(PstTestFileBuilder.Create());
        using EmailStore session = EmailStore.Open(stream, "mailbox.pst");

        EmailStoreReadResult result = session.ReadAll();

        EmailStoreFolder root = Assert.Single(result.Store.Folders,
            folder => folder.SpecialFolderKind == EmailStoreSpecialFolderKind.Root);
        Assert.Equal(EmailStoreFolderClassificationSource.SourceIdentifier,
            root.ClassificationSource);
        EmailStoreFolder inbox = Assert.Single(result.Store.Folders,
            folder => folder.SpecialFolderKind == EmailStoreSpecialFolderKind.Inbox);
        Assert.Equal(EmailStoreFolderClassificationSource.DisplayName,
            inbox.ClassificationSource);
    }

    [Fact]
    public void StreamsPstAttachmentContentWhileSessionIsOpen() {
        byte[] expected = Enumerable.Range(0, 60_000).Select(index => (byte)(index % 251)).ToArray();
        var options = new EmailStoreReaderOptions { RetainAttachmentContent = false };
        using var stream = new MemoryStream(PstTestFileBuilder.Create(attachmentContent: expected));
        EmailAttachment attachment;
        using (EmailStore session = EmailStore.Open(stream, "mailbox.pst", options)) {
            EmailStoreItemReference reference = Assert.Single(session.EnumerateItems());
            EmailStoreItem item = session.ReadItem(reference, new EmailStoreItemReadOptions {
                Parts = EmailStoreItemReadParts.Metadata |
                EmailStoreItemReadParts.AttachmentMetadata |
                EmailStoreItemReadParts.AttachmentContent
            });

            attachment = Assert.Single(item.Document.Attachments);
            Assert.Null(attachment.Content);
            Assert.NotNull(attachment.ContentSource);
            Assert.Equal(expected.LongLength, attachment.Length);
            Assert.True(item.ContentAvailability.AvailableParts.HasFlag(
                EmailStoreItemReadParts.AttachmentContent));
            Assert.Equal(EmailStoreItemReadParts.None,
                item.ContentAvailability.UnavailableParts & EmailStoreItemReadParts.AttachmentContent);
            using Stream payload = attachment.OpenContentStream();
            using var copy = new MemoryStream();
            payload.CopyTo(copy);
            Assert.Equal(expected, copy.ToArray());
        }

        Assert.Throws<ObjectDisposedException>(() => attachment.OpenContentStream());
    }

    [Fact]
    public void StreamingAttachmentEnforcesActualAggregateBytesWhenDeclaredSizeUnderreports() {
        byte[] content = Enumerable.Range(0, 60_000).Select(index => (byte)(index % 251)).ToArray();
        var options = new EmailStoreReaderOptions {
            MaxAttachmentBytes = 100_000,
            MaxTotalAttachmentBytes = 50_000,
            RetainAttachmentContent = false
        };
        using var stream = new MemoryStream(PstTestFileBuilder.Create(
            attachmentContent: content, attachmentDeclaredLength: 1));
        using EmailStore session = EmailStore.Open(stream, "mailbox.pst", options);
        EmailStoreItemReference reference = Assert.Single(session.EnumerateItems());
        EmailStoreItem item = session.ReadItem(reference, new EmailStoreItemReadOptions {
            Parts = EmailStoreItemReadParts.Metadata |
            EmailStoreItemReadParts.AttachmentMetadata |
            EmailStoreItemReadParts.AttachmentContent,
            PreferStreamingAttachmentContent = true
        });
        EmailAttachment attachment = Assert.Single(item.Document.Attachments);

        using Stream payload = attachment.OpenContentStream();
        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(
            () => payload.CopyTo(Stream.Null));

        Assert.Equal(nameof(EmailStoreReaderOptions.MaxTotalAttachmentBytes), exception.LimitName);
        Assert.True(exception.Actual > exception.Limit);
    }

    [Fact]
    public void ReopeningStreamingAttachmentDoesNotChargeItsActualBytesTwice() {
        byte[] content = Enumerable.Range(0, 60_000).Select(index => (byte)(index % 251)).ToArray();
        var options = new EmailStoreReaderOptions {
            MaxAttachmentBytes = 100_000,
            MaxTotalAttachmentBytes = 70_000,
            RetainAttachmentContent = false
        };
        using var stream = new MemoryStream(PstTestFileBuilder.Create(
            attachmentContent: content, attachmentDeclaredLength: 1));
        using EmailStore session = EmailStore.Open(stream, "mailbox.pst", options);
        EmailStoreItemReference reference = Assert.Single(session.EnumerateItems());
        EmailStoreItem item = session.ReadItem(reference, new EmailStoreItemReadOptions {
            Parts = EmailStoreItemReadParts.Metadata |
            EmailStoreItemReadParts.AttachmentMetadata |
            EmailStoreItemReadParts.AttachmentContent,
            PreferStreamingAttachmentContent = true
        });
        EmailAttachment attachment = Assert.Single(item.Document.Attachments);

        for (int index = 0; index < 2; index++) {
            using Stream payload = attachment.OpenContentStream();
            using var copy = new MemoryStream();
            payload.CopyTo(copy);
            Assert.Equal(content, copy.ToArray());
        }
    }

    [Fact]
    public void AttachmentBudgetLimitsEachMessageIndependently() {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-pst-budget-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string path = Path.Combine(directory, "mailbox.pst");
            byte[] content = { 1, 2, 3, 4 };
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path)) {
                EmailStoreFolderId folder = writer.AddFolder("Inbox");
                writer.AddItem(folder, Message("First", 1, content));
                writer.AddItem(folder, Message("Over limit", 2, content));
                writer.AddItem(folder, Message("Last", 1, content));
                writer.Complete();
            }

            var limits = new EmailStoreReaderOptions { MaxTotalAttachmentBytes = 6 };
            var readOptions = new EmailStoreItemReadOptions { PreferStreamingAttachmentContent = true };
            using EmailStore session = EmailStore.Open(path, limits);
            EmailStoreItem[] messages = session.EnumerateItems()
                .Select(reference => session.ReadItem(reference, readOptions)).ToArray();
            Assert.Equal(new[] { "First", "Over limit", "Last" }, messages.Select(item => item.Document.Subject));

            Assert.Equal(content, ReadPayload(Assert.Single(messages[0].Document.Attachments)));
            Assert.Equal(content, ReadPayload(messages[1].Document.Attachments[0]));
            OfficeLimitExceededException limit = Assert.Throws<OfficeLimitExceededException>(
                () => ReadPayload(messages[1].Document.Attachments[1]));
            Assert.Equal(nameof(EmailStoreReaderOptions.MaxTotalAttachmentBytes), limit.LimitName);
            Assert.Equal(content, ReadPayload(Assert.Single(messages[2].Document.Attachments)));
        } finally {
            Directory.Delete(directory, recursive: true);
        }

        static EmailDocument Message(string subject, int attachmentCount, byte[] content) {
            var message = EmailDocument.Create().Subject(subject);
            for (int index = 0; index < attachmentCount; index++) {
                message.AddAttachment(new EmailAttachment { FileName = $"attachment-{index}.bin", Content = content });
            }
            return message;
        }

        static byte[] ReadPayload(EmailAttachment attachment) {
            using Stream payload = attachment.OpenContentStream();
            using var copy = new MemoryStream();
            payload.CopyTo(copy);
            return copy.ToArray();
        }
    }

    [Fact]
    public void RetainedAttachmentEnforcesActualAggregateBytesWhenDeclaredSizeUnderreports() {
        byte[] content = Enumerable.Range(0, 60_000).Select(index => (byte)(index % 251)).ToArray();
        var options = new EmailStoreReaderOptions {
            MaxAttachmentBytes = 100_000,
            MaxTotalAttachmentBytes = 50_000
        };
        using var stream = new MemoryStream(PstTestFileBuilder.Create(
            attachmentContent: content, attachmentDeclaredLength: 1));
        using EmailStore session = EmailStore.Open(stream, "mailbox.pst", options);
        EmailStoreItemReference reference = Assert.Single(session.EnumerateItems());

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(
            () => session.ReadItem(reference));

        Assert.Equal(nameof(EmailStoreReaderOptions.MaxTotalAttachmentBytes), exception.LimitName);
        Assert.Equal(content.LongLength, exception.Actual);
    }

    [Fact]
    public void Materialized_reader_does_not_return_expired_attachment_sources() {
        var options = new EmailStoreReaderOptions { RetainAttachmentContent = false };
        using var stream = new MemoryStream(PstTestFileBuilder.Create(
            attachmentContent: new byte[] { 1, 2, 3, 4 }));

        EmailStoreReadResult result = EmailStore.ReadAll(stream, "mailbox.pst", options);
        EmailStoreItem item = Assert.Single(result.Store.Folders.SelectMany(folder => folder.Items));
        EmailAttachment attachment = Assert.Single(item.Document.Attachments);

        Assert.Null(attachment.Content);
        Assert.Null(attachment.ContentSource);
        Assert.False(item.LoadedParts.HasFlag(EmailStoreItemReadParts.AttachmentContent));
    }

    [Fact]
    public void EnforcesInputAndSeekabilityContracts() {
        byte[] bytes = PstTestFileBuilder.Create();
        var options = new EmailStoreReaderOptions { MaxInputBytes = bytes.Length - 1L };
        using var stream = new MemoryStream(bytes);

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(
            () => EmailStore.ReadAll(stream, "mailbox.pst", options));

        Assert.Equal(nameof(EmailStoreReaderOptions.MaxInputBytes), exception.LimitName);
        using var nonSeekable = new NonSeekableStream(bytes);
        Assert.Throws<ArgumentException>(() => EmailStore.ReadAll(nonSeekable, "mailbox.pst"));
    }

    private sealed class NonSeekableStream : MemoryStream {
        internal NonSeekableStream(byte[] bytes) : base(bytes) { }
        public override bool CanSeek => false;
    }
}
