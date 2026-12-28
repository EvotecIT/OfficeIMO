using OfficeIMO.Email;
using Xunit;

namespace OfficeIMO.Email.Store.Tests;

public sealed class EmlxStoreWriterTests {
    [Fact]
    public void DocumentSavesAndLoadsEmlxByExtension() {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-emlx-" + Guid.NewGuid().ToString("N") + ".emlx");
        try {
            var document = EmailDocument.Create().Subject("Saved as EMLX");
            document.Body.Text = "EMLX body";

            EmailSaveReport saved = document.Save(path);
            using EmailDocument loaded = EmailDocument.Load(path);

            Assert.Equal(EmailFileFormat.Emlx, saved.TargetFormat);
            Assert.Equal(EmailFileFormat.Emlx, loaded.Format);
            Assert.Equal("Saved as EMLX", loaded.Subject);
            Assert.Equal("EMLX body", loaded.Body.Text?.Trim());
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void Writer_reports_the_outer_emlx_artifact_contract() {
        var document = EmailDocument.Create().Subject("EMLX result");
        using var output = new MemoryStream();

        EmailSaveReport result = new EmailStoreEmlxWriter().Write(document, output);

        Assert.Equal(EmailFileFormat.Unknown, result.SourceFormat);
        Assert.Equal(EmailFileFormat.Emlx, result.TargetFormat);
        Assert.Equal(EmailArtifactSourceSelection.Regenerated, result.SourceSelection);
        Assert.Equal(EmailAttachmentContentLifetime.OperationScoped,
            result.AttachmentContentLifetime);
        Assert.Equal(output.Length, result.BytesWritten);
    }

    [Theory]
    [InlineData("")]
    [InlineData("X-Status: F\r\n")]
    public void AFileWithoutMetadataReportsTheFlagsItLoses(string header) {
        EmailDocument document = EmailDocument.Load(System.Text.Encoding.ASCII.GetBytes(header + "Subject: Flagged\r\n\r\nBody\r\n"));
        document.MessageMetadata.FollowUp.Status = OutlookFollowUpStatus.Flagged;
        using var output = new MemoryStream();

        EmailSaveReport report = document.Save(output, new EmailSaveOptions { Format = EmailFileFormat.Emlx, IncludeEmlxMetadata = false });

        output.Position = 0;
        using EmailStore store = EmailStore.Open(output, "saved.emlx");
        EmailDocument saved = store.ReadItem(Assert.Single(store.EnumerateItems())).Document;
        Assert.DoesNotContain(saved.Properties, item => item.Key.EndsWith("Flagged", StringComparison.Ordinal) && item.Value is true);
        Assert.Single(report.Diagnostics, item => item.LossKind == OfficeConversionLossKind.Omission && item.Message.Contains("Flagged", StringComparison.Ordinal));

        var refusing = new EmailSaveOptions { Format = EmailFileFormat.Emlx, IncludeEmlxMetadata = false, LossPolicy = OfficeLossPolicy.Fail };
        Assert.Throws<OfficeConversionException>(() => document.Save(new MemoryStream(), refusing));
        document.Save(new MemoryStream(), new EmailSaveOptions { Format = EmailFileFormat.Emlx, LossPolicy = OfficeLossPolicy.Fail });
    }

    [Fact]
    public void Blocked_inner_eml_write_reports_a_blocked_emlx_operation() {
        var document = EmailDocument.Create()
            .Subject("Blocked journal")
            .OutlookItemKind(OutlookItemKind.Journal);
        using var output = new MemoryStream();

        EmailSaveReport result = new EmailStoreEmlxWriter().Write(document, output);

        Assert.Equal(EmailFileFormat.Emlx, result.TargetFormat);
        Assert.Equal(EmailArtifactSourceSelection.None, result.SourceSelection);
        Assert.Equal(EmailConversionLossDisposition.Blocked, result.LossDisposition);
        Assert.Empty(output.ToArray());
    }

    [Fact]
    public void WriteThenReadPreservesMessageAndAppleMetadata() {
        var document = EmailDocument.Create()
            .Subject("EMLX write test")
            .MessageId("emlx-write@example.com")
            .Date(new DateTimeOffset(2026, 7, 17, 8, 30, 0, TimeSpan.Zero))
            .ReceivedDate(new DateTimeOffset(2026, 7, 17, 8, 31, 0, TimeSpan.Zero));
        document.Body.Text = "EMLX body";
        document.MessageMetadata.IsRead = true;
        document.MessageMetadata.IsDraft = true;
        document.Properties["Emlx:Flag:Flagged"] = true;
        document.Properties["Emlx:Flag:PriorityLevel"] = 73;
        var retainedDate = new DateTimeOffset(2026, 7, 17, 8, 32, 1, TimeSpan.Zero);
        byte[] retainedData = { 1, 2, 3, 4 };
        document.Properties["Emlx:Metadata:conversation-id"] = 123456789L;
        document.Properties["Emlx:Metadata:remote-id"] = "remote-42";
        document.Properties["Emlx:Metadata:attributes"] = new object?[] { "important", true, 7L };
        document.Properties["Emlx:Metadata:server"] = new Dictionary<string, object?> {
            ["source"] = "imap.example.com",
            ["uid"] = 42L
        };
        document.Properties["Emlx:Metadata:last-synced"] = retainedDate;
        document.Properties["Emlx:Metadata:opaque"] = retainedData;
        document.Properties["Emlx:Metadata:subject"] = "stale subject";

        byte[] bytes = new EmailStoreEmlxWriter().ToBytes(document);
        using var stream = new MemoryStream(bytes);
        EmailStoreReadResult result = EmailStore.ReadAll(stream, "written.emlx");
        EmailDocument loaded = result.Store.Folders.Single().Items.Single().Document;

        Assert.Equal(EmailStoreFormat.Emlx, result.Store.Format);
        Assert.Equal("EMLX write test", loaded.Subject);
        Assert.Equal("emlx-write@example.com", loaded.MessageId);
        Assert.Equal(document.ReceivedDate, loaded.ReceivedDate);
        Assert.True(loaded.MessageMetadata.IsRead);
        Assert.True(loaded.MessageMetadata.IsDraft);
        Assert.Equal(true, loaded.Properties["Emlx:Flag:Flagged"]);
        Assert.Equal(73, loaded.Properties["Emlx:Flag:PriorityLevel"]);
        Assert.Equal(123456789L, loaded.Properties["Emlx:Metadata:conversation-id"]);
        Assert.Equal("remote-42", loaded.Properties["Emlx:Metadata:remote-id"]);
        Assert.Equal(new object?[] { "important", true, 7L },
            Assert.IsType<object?[]>(loaded.Properties["Emlx:Metadata:attributes"]));
        IReadOnlyDictionary<string, object?> server = Assert.IsAssignableFrom<
            IReadOnlyDictionary<string, object?>>(loaded.Properties["Emlx:Metadata:server"]);
        Assert.Equal("imap.example.com", server["source"]);
        Assert.Equal(42L, server["uid"]);
        Assert.Equal(retainedDate, loaded.Properties["Emlx:Metadata:last-synced"]);
        Assert.Equal(retainedData, Assert.IsType<byte[]>(loaded.Properties["Emlx:Metadata:opaque"]));
        Assert.Equal("EMLX write test", loaded.Properties["Emlx:Metadata:subject"]);
    }

    [Fact]
    public void RewriteUsesPreservedAttachmentCountWhenAttachmentsAreNotMaterialized() {
        var document = EmailDocument.Create().Subject("Partial EMLX");
        document.Properties["Emlx:Flag:AttachmentCount"] = 37;
        document.Properties["Emlx:IsPartial"] = true;

        byte[] bytes = new EmailStoreEmlxWriter(new EmailStoreEmlxWriterOptions {
            LossPolicy = OfficeLossPolicy.Report
        }).ToBytes(document);
        using var stream = new MemoryStream(bytes);
        EmailDocument loaded = EmailStore.ReadAll(stream, "partial.emlx")
            .Store.Folders.Single().Items.Single().Document;

        Assert.Empty(loaded.Attachments);
        Assert.Equal(37, loaded.Properties["Emlx:Flag:AttachmentCount"]);
    }

    [Fact]
    public void RewriteUsesMaterializedAttachmentCountAfterDocumentEdits() {
        var document = EmailDocument.Create().Subject("Edited EMLX");
        document.Properties["Emlx:Flag:AttachmentCount"] = 37;
        document.AddAttachment(new EmailAttachment {
            FileName = "current.bin",
            ContentType = "application/octet-stream",
            Content = new byte[] { 1, 2, 3 },
            Length = 3
        });

        byte[] bytes = new EmailStoreEmlxWriter().ToBytes(document);
        using var stream = new MemoryStream(bytes);
        EmailDocument loaded = EmailStore.ReadAll(stream, "edited.emlx")
            .Store.Folders.Single().Items.Single().Document;

        Assert.Single(loaded.Attachments);
        Assert.Equal(1, loaded.Properties["Emlx:Flag:AttachmentCount"]);
    }

    [Fact]
    public void WriterEnforcesCompleteArtifactLimit() {
        var document = EmailDocument.Create().Subject("Bounded EMLX");
        document.Body.Text = new string('x', 2048);
        var writer = new EmailStoreEmlxWriter(new EmailStoreEmlxWriterOptions { IncludeMetadata = false, MaxOutputBytes = 128 });

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            writer.ToBytes(document));

        Assert.Equal(nameof(EmailStoreEmlxWriterOptions.MaxOutputBytes), exception.LimitName);
    }

    [Fact]
    public void WriterBoundsMetadataBeforeMaterializingTheMessage() {
        var document = EmailDocument.Create().Subject(new string('x', 2048));
        var writer = new EmailStoreEmlxWriter(new EmailStoreEmlxWriterOptions { MaxOutputBytes = 128 });

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            writer.ToBytes(document));

        Assert.Equal(nameof(EmailStoreEmlxWriterOptions.MaxOutputBytes), exception.LimitName);
        Assert.True(exception.Actual > exception.Limit);
    }

    [Fact]
    public void WriterNormalizesXmlForbiddenMetadataTextToInvalidDataException() {
        var document = EmailDocument.Create().Subject("invalid\u0001subject");

        InvalidDataException exception = Assert.Throws<InvalidDataException>(() =>
            new EmailStoreEmlxWriter().ToBytes(document));

        Assert.Contains("XML cannot represent", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void DefaultWriterMetadataDepthRoundTripsAtTheDefaultReaderLimit() {
        var document = EmailDocument.Create().Subject("Bounded metadata");
        document.Properties["Emlx:Metadata:nested"] = CreateNestedMetadata(dictionaryDepth: 31);

        byte[] bytes = new EmailStoreEmlxWriter().ToBytes(document);
        using var stream = new MemoryStream(bytes);
        EmailDocument reopened = EmailStore.ReadAll(stream, "bounded.emlx")
            .Store.Folders.Single().Items.Single().Document;

        Assert.True(reopened.Properties.ContainsKey("Emlx:Metadata:nested"));
    }

    [Fact]
    public void DefaultWriterRejectsMetadataBeyondTheDefaultReaderLimit() {
        var document = EmailDocument.Create().Subject("Too-deep metadata");
        document.Properties["Emlx:Metadata:nested"] = CreateNestedMetadata(dictionaryDepth: 32);

        InvalidDataException exception = Assert.Throws<InvalidDataException>(() =>
            new EmailStoreEmlxWriter().ToBytes(document));

        Assert.Contains("nesting depth", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void DefaultWriterMetadataPropertyLimitMatchesTheDefaultReaderLimit() {
        Assert.Equal(EmailStoreReaderOptions.Defaults.MaxPropertiesPerItem,
            new EmailStoreEmlxWriterOptions().MaxMetadataProperties);
    }

    [Fact]
    public void WriterMetadataPropertyLimitMatchesReaderCountingAtTheBoundary() {
        var document = EmailDocument.Create();
        document.Properties["Emlx:Metadata:items"] = new object?[] { "one", "two", "three" };
        var boundaryWriter = new EmailStoreEmlxWriter(new EmailStoreEmlxWriterOptions { MaxMetadataProperties = 5 });

        byte[] bytes = boundaryWriter.ToBytes(document);
        using (var stream = new MemoryStream(bytes)) {
            EmailStoreReadResult result = EmailStore.ReadAll(stream, "bounded-properties.emlx", new EmailStoreReaderOptions {
                MaxPropertiesPerItem = 5
            });
            Assert.Single(result.Store.Folders.Single().Items);
        }

        var overflowingWriter = new EmailStoreEmlxWriter(new EmailStoreEmlxWriterOptions { MaxMetadataProperties = 4 });
        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            overflowingWriter.ToBytes(document));
        Assert.Equal(nameof(EmailStoreEmlxWriterOptions.MaxMetadataProperties), exception.LimitName);
        Assert.Equal(5, exception.Actual);
        Assert.Equal(4, exception.Limit);
    }

    private static object CreateNestedMetadata(int dictionaryDepth) {
        object value = "leaf";
        for (int index = 0; index < dictionaryDepth; index++) {
            value = new Dictionary<string, object?> { ["next"] = value };
        }
        return value;
    }
}
