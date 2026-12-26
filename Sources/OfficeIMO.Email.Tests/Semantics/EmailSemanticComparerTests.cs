using Xunit;

namespace OfficeIMO.Email.Tests;

public sealed class EmailSemanticComparerTests {
    [Fact]
    public void DeduplicationMatchesAMessageWithItsCopyInAnotherFormat() {
        EmailDocument eml = EmailDocument.Load(Encoding.ASCII.GetBytes(
            "From: Ada <ada@example.test>\r\nCc: cy@example.test\r\nTo: ben@example.test\r\nSubject: Plans\r\n" +
            "Date: Thu, 24 Dec 2026 10:00:00 +0100\r\nMessage-ID: <1@example.test>\r\nMIME-Version: 1.0\r\n" +
            "Content-Type: multipart/mixed; boundary=m\r\n\r\n--m\r\nContent-Type: multipart/related; boundary=r\r\n\r\n" +
            "--r\r\nContent-Type: text/html; charset=iso-8859-2\r\nContent-Location: https://example.test/a/\r\n\r\n<img src=\"logo.png\"><img src=\"cid:a@example.test\">\r\n" +
            "--r\r\nContent-Type: image/png\r\nContent-ID: <a@example.test>\r\nContent-Disposition: inline; filename=a.png\r\n\r\nx\r\n--r--\r\n" +
            "--m\r\nContent-Type: message/rfc822\r\n\r\nFrom: cy@example.test\r\nSubject: Inner\r\nContent-Type: text/plain; charset=utf-8\r\n\r\nInner\r\n--m--\r\n"));
        EmailDocument msg = EmailDocument.Load(eml.ToBytes(new EmailSaveOptions { Format = EmailFileFormat.OutlookMsg }));
        var options = new EmailSemanticComparisonOptions { Profile = EmailSemanticComparisonProfile.Deduplication };

        Assert.Empty(EmailSemanticComparer.Compare(eml, msg, options).Differences);
        // PidTagBodyContentLocation
        Assert.Equal("https://example.test/a/", Assert.Single(msg.MapiProperties, property => property.PropertyId == 0x1014).Value);
        msg.Body.HtmlContentLocation = "https://example.test/b/";
        Assert.False(EmailSemanticComparer.Compare(eml, msg, options).IsMatch);
        msg.Body.HtmlContentLocation = eml.Body.HtmlContentLocation;
        msg.Body.Html += "changed";
        Assert.False(EmailSemanticComparer.Compare(eml, msg, options).IsMatch);
    }

    [Fact]
    public void IdenticalPortableDocumentsProduceStableFingerprint() {
        EmailDocument source = CreateDocument(Encoding.UTF8.GetBytes("attachment payload"));
        EmailDocument destination = CreateDocument(Encoding.UTF8.GetBytes("attachment payload"));

        EmailSemanticComparisonReport report = EmailSemanticComparer.Compare(source, destination);

        Assert.True(report.IsMatch);
        Assert.Empty(report.Differences);
        Assert.Equal("SHA-256", report.Source.Algorithm);
        Assert.Equal(report.Source.HexDigest, report.Destination.HexDigest);
        Assert.Equal(1, report.Source.RecipientCount);
        Assert.Equal(1, report.Source.AttachmentCount);
        Assert.Equal(18, report.Source.AttachmentBytesHashed);
        Assert.True(report.Source.EntryCount > 10);
    }

    [Fact]
    public void DifferencesExposePathsAndLengthsWithoutValues() {
        EmailDocument source = CreateDocument(Encoding.UTF8.GetBytes("private source bytes"));
        EmailDocument destination = CreateDocument(Encoding.UTF8.GetBytes("different"));
        destination.Subject = "private destination subject";

        EmailSemanticComparisonReport report = EmailSemanticComparer.Compare(source, destination);

        Assert.False(report.IsMatch);
        Assert.Contains(report.Differences, difference =>
            difference.Path.Contains("attachments/00000000/content", StringComparison.Ordinal));
        Assert.DoesNotContain(report.Differences, difference =>
            difference.Path.Contains("private source bytes", StringComparison.Ordinal) ||
            difference.Path.Contains("private destination subject", StringComparison.Ordinal));
    }

    [Fact]
    public void Difference_paths_digest_arbitrary_named_property_names() {
        const string privatePropertyName = "private-property-name-do-not-disclose";
        EmailDocument source = CreateDocument(Array.Empty<byte>());
        EmailDocument destination = CreateDocument(Array.Empty<byte>());
        source.AddMapiProperty(new MapiProperty(0x8001, MapiPropertyType.Unicode, "source",
            name: new MapiNamedProperty(Guid.NewGuid(), privatePropertyName)));

        EmailSemanticComparisonReport report = EmailSemanticComparer.Compare(source, destination);

        Assert.False(report.IsMatch);
        Assert.DoesNotContain(report.Differences, difference =>
            difference.Path.Contains(privatePropertyName, StringComparison.Ordinal));
        Assert.Contains(report.Differences, difference =>
            difference.Path.Contains("name-digest-", StringComparison.Ordinal));
    }

    [Fact]
    public void MigrationProfileNormalizesStoreIdentityWhileStrictProfileDetectsIt() {
        EmailDocument source = CreateDocument(Array.Empty<byte>());
        EmailDocument destination = CreateDocument(Array.Empty<byte>());
        source.Format = EmailFileFormat.OutlookMsg;
        destination.Format = EmailFileFormat.Tnef;
        source.AddMapiProperty(new MapiProperty(0x0FFF, MapiPropertyType.Binary, new byte[] { 1, 2, 3 }));
        destination.AddMapiProperty(new MapiProperty(0x0FFF, MapiPropertyType.Binary, new byte[] { 9, 8, 7 }));

        EmailSemanticComparisonReport migration = EmailSemanticComparer.Compare(source, destination);
        EmailSemanticComparisonReport strict = EmailSemanticComparer.Compare(source, destination,
            new EmailSemanticComparisonOptions { Profile = EmailSemanticComparisonProfile.Strict });

        Assert.True(migration.IsMatch);
        Assert.False(strict.IsMatch);
        Assert.Contains(strict.Differences, difference => difference.Path.EndsWith("/strict/format", StringComparison.Ordinal) ||
            difference.Path.Contains("p-0FFF", StringComparison.Ordinal));
    }

    [Fact]
    public void StrictProfileDetectsUnknownMapiLossAtMessageRecipientAndAttachmentScopes() {
        EmailDocument source = CreateDocument(Array.Empty<byte>());
        EmailDocument destination = CreateDocument(Array.Empty<byte>());
        source.AddMapiProperty(new MapiProperty(0x7A01, MapiPropertyType.Binary, new byte[] { 1 }));
        source.Recipients[0].MapiProperties.Add(new MapiProperty(0x7A02, MapiPropertyType.Integer32, 42));
        source.Attachments[0].AddMapiProperty(new MapiProperty(0x7A03, MapiPropertyType.Unicode, "unknown"));

        EmailSemanticComparisonReport report = EmailSemanticComparer.Compare(source, destination,
            new EmailSemanticComparisonOptions { Profile = EmailSemanticComparisonProfile.Strict });

        Assert.False(report.IsMatch);
        Assert.Contains(report.Differences, difference => difference.Path.Contains("p-7A01", StringComparison.Ordinal));
        Assert.Contains(report.Differences, difference => difference.Path.Contains("recipients/", StringComparison.Ordinal) && difference.Path.Contains("p-7A02", StringComparison.Ordinal));
        Assert.Contains(report.Differences, difference => difference.Path.Contains("attachments/", StringComparison.Ordinal) && difference.Path.Contains("p-7A03", StringComparison.Ordinal));
    }

    [Fact]
    public void Fingerprints_tell_apart_zero_and_negative_zero() {
        EmailDocument source = CreateDocument(Array.Empty<byte>());
        EmailDocument destination = CreateDocument(Array.Empty<byte>());
        source.AddMapiProperty(new MapiProperty(0x7A04, MapiPropertyType.Floating64, 0.0));
        destination.AddMapiProperty(new MapiProperty(0x7A04, MapiPropertyType.Floating64, -0.0));

        EmailSemanticComparisonReport report = EmailSemanticComparer.Compare(source, destination);

        Assert.False(report.IsMatch);
        Assert.NotEqual(report.Source.HexDigest, report.Destination.HexDigest);
    }

    [Fact]
    public void KeyedFingerprintsAreStableAndDistinctFromUnkeyedDigests() {
        EmailDocument document = CreateDocument(Encoding.UTF8.GetBytes("secret"));
        byte[] key = Enumerable.Range(1, 32).Select(value => checked((byte)value)).ToArray();
        var options = new EmailSemanticComparisonOptions { DigestKey = key };

        EmailSemanticFingerprint first = EmailSemanticComparer.CreateFingerprint(document, options);
        EmailSemanticFingerprint second = EmailSemanticComparer.CreateFingerprint(document, options);
        EmailSemanticFingerprint unkeyed = EmailSemanticComparer.CreateFingerprint(document);

        Assert.Equal("HMAC-SHA-256", first.Algorithm);
        Assert.Equal(first.HexDigest, second.HexDigest);
        Assert.NotEqual(first.HexDigest, unkeyed.HexDigest);
    }

    [Fact]
    public async Task AsyncComparisonStreamsReopenableAttachmentSources() {
        byte[] payload = Enumerable.Range(0, 100_000).Select(value => unchecked((byte)value)).ToArray();
        var sourceContent = new CountingContentSource(payload);
        var destinationContent = new CountingContentSource(payload);
        EmailDocument source = CreateDocument(Array.Empty<byte>());
        EmailDocument destination = CreateDocument(Array.Empty<byte>());
        source.Attachments[0].Content = null;
        destination.Attachments[0].Content = null;
        source.Attachments[0].ContentSource = sourceContent;
        destination.Attachments[0].ContentSource = destinationContent;
        source.Attachments[0].Length = payload.Length;
        destination.Attachments[0].Length = payload.Length;

        EmailSemanticComparisonReport report = await EmailSemanticComparer.CompareAsync(source, destination);

        Assert.True(report.IsMatch);
        Assert.Equal(1, sourceContent.AsyncOpenCount);
        Assert.Equal(1, destinationContent.AsyncOpenCount);
        Assert.Equal(0, sourceContent.SyncOpenCount);
        Assert.Equal(payload.Length, report.Source.AttachmentBytesHashed);
    }

    [Fact]
    public void Attachment_content_matches_when_only_one_source_declares_its_length() {
        byte[] payload = Encoding.UTF8.GetBytes("same streamed bytes");
        EmailDocument source = CreateDocument(Array.Empty<byte>());
        EmailDocument destination = CreateDocument(Array.Empty<byte>());
        source.Attachments[0].Content = null;
        source.Attachments[0].ContentSource = new LengthOptionalContentSource(payload, null);
        source.Attachments[0].Length = payload.Length;
        destination.Attachments[0].Content = null;
        destination.Attachments[0].ContentSource = new LengthOptionalContentSource(payload, payload.Length);
        destination.Attachments[0].Length = payload.Length;

        EmailSemanticComparisonReport report = EmailSemanticComparer.Compare(source, destination);

        Assert.True(report.IsMatch);
    }

    [Fact]
    public void AttachmentDigestHonorsConfiguredLimit() {
        EmailDocument document = CreateDocument(new byte[17]);
        var options = new EmailSemanticComparisonOptions { MaxAttachmentBytes = 16 };

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            EmailSemanticComparer.CreateFingerprint(document, options));

        Assert.Equal(nameof(EmailSemanticComparisonOptions.MaxAttachmentBytes), exception.LimitName);
    }

    private static EmailDocument CreateDocument(byte[] payload) {
        var document = EmailDocument.Create()
            .Format(EmailFileFormat.OutlookMsg)
            .OutlookItemKind(OutlookItemKind.Message)
            .MessageClass("IPM.Note")
            .Subject("semantic subject")
            .MessageId("semantic@example.test")
            .Date(new DateTimeOffset(2026, 7, 17, 5, 0, 0, TimeSpan.Zero))
            .From(new EmailAddress("sender@example.test", "Sender"));
        document.Body.Text = "semantic body";
        document.AddHeader(new EmailHeader("X-Test", "value", "raw value"));
        document.AddRecipient(new EmailRecipient(EmailRecipientKind.To,
            new EmailAddress("recipient@example.test", "Recipient")));
        document.AddMapiProperty(new MapiProperty(0x8000, MapiPropertyType.MultipleUnicode,
            new object[] { "one", "two" }, name: new MapiNamedProperty(
                new Guid("00020329-0000-0000-C000-000000000046"), "CustomValues")));
        document.AddAttachment(new EmailAttachment {
            FileName = "payload.bin",
            ContentType = "application/octet-stream",
            Content = payload,
            Length = payload.LongLength
        });
        return document;
    }

    private sealed class CountingContentSource : IEmailContentSource {
        private readonly byte[] _content;
        internal CountingContentSource(byte[] content) { _content = content; }
        public long? Length => _content.LongLength;
        internal int SyncOpenCount { get; private set; }
        internal int AsyncOpenCount { get; private set; }
        public Stream OpenRead() {
            SyncOpenCount++;
            return new MemoryStream(_content, writable: false);
        }
        public Task<Stream> OpenReadAsync(CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            AsyncOpenCount++;
            return Task.FromResult<Stream>(new MemoryStream(_content, writable: false));
        }
    }

    private sealed class LengthOptionalContentSource : IEmailContentSource {
        private readonly byte[] _content;
        internal LengthOptionalContentSource(byte[] content, long? length) {
            _content = content;
            Length = length;
        }
        public long? Length { get; }
        public Stream OpenRead() => new MemoryStream(_content, writable: false);
        public Task<Stream> OpenReadAsync(CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            return Task.FromResult<Stream>(OpenRead());
        }
    }
}
