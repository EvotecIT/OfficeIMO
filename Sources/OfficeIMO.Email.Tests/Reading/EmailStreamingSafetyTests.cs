using Xunit;

namespace OfficeIMO.Email.Tests;

public sealed class EmailStreamingSafetyTests {
    [Theory]
    [InlineData(65535, false)]
    [InlineData(65536, false)]
    [InlineData(98305, true)]
    public void LargeBase64AttachmentsKeepPayloadAcrossDecodeBlocksAndRecoveredPadding(int length, bool omitPadding) {
        byte[] expected = Enumerable.Range(0, length).Select(value => (byte)value).ToArray();
        string encoded = Convert.ToBase64String(expected);
        if (omitPadding) encoded = encoded.TrimEnd('=');
        using EmailReadResult result = new EmailDocumentReader().ReadDocument(new MemoryStream(Base64Artifact(encoded)), OfficeIMO.Email.EmailReadContentStorage.TemporaryFiles, "blocks.eml");
        using Stream input = Assert.Single(result.Document.Attachments).OpenContentStream();
        using var output = new MemoryStream();
        input.CopyTo(output);
        Assert.Equal(expected, output.ToArray());
        Assert.Equal(omitPadding, result.Diagnostics.Any(diagnostic => diagnostic.Code == "EMAIL_MIME_BASE64_PADDING_RECOVERED"));
        Assert.False(result.HasErrors);
    }

    [Fact]
    public void InvalidBase64AfterAFullBlockPreservesTheEntireUndecodedPayload() {
        string encoded = new string('A', 90000) + "!" + string.Concat(Enumerable.Repeat("AA ", 1000)) + "AA";
        using EmailReadResult result = new EmailDocumentReader().ReadDocument(new MemoryStream(Base64Artifact(encoded)), OfficeIMO.Email.EmailReadContentStorage.TemporaryFiles, "late-invalid.eml");
        using Stream input = Assert.Single(result.Document.Attachments).OpenContentStream();
        using var reader = new StreamReader(input, Encoding.ASCII);
        Assert.Equal(encoded, reader.ReadToEnd());
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_MIME_BASE64_INVALID");
    }

    private static byte[] Base64Artifact(string payload) => Encoding.ASCII.GetBytes(
        "MIME-Version: 1.0\r\nContent-Type: multipart/mixed; boundary=blocks\r\n\r\n" +
        "--blocks\r\nContent-Type: application/octet-stream; name=payload.bin\r\n" +
        "Content-Disposition: attachment; filename=payload.bin\r\nContent-Transfer-Encoding: base64\r\n\r\n" +
        payload + "\r\n--blocks--\r\n");

#if NET8_0_OR_GREATER
    [Fact]
    public void EmailTemporaryStorageCreatesOwnerOnlyUnixDirectories() {
        if (OperatingSystem.IsWindows()) return;
        string path = Path.Combine(Path.GetTempPath(),
            "officeimo-email-private-" + Guid.NewGuid().ToString("N"));
        try {
            EmailTemporaryStorage.CreatePrivateDirectory(path);

            UnixFileMode permissions = File.GetUnixFileMode(path);
            Assert.Equal(UnixFileMode.None, permissions &
                (UnixFileMode.GroupRead | UnixFileMode.GroupWrite | UnixFileMode.GroupExecute |
                 UnixFileMode.OtherRead | UnixFileMode.OtherWrite | UnixFileMode.OtherExecute));
        } finally {
            if (Directory.Exists(path)) Directory.Delete(path, recursive: true);
        }
    }
#endif

    [Fact]
    public void InvalidBase64AttachmentIsPreservedAndDiagnosed() {
        byte[] artifact = Encoding.ASCII.GetBytes(
            "From: sender@example.test\r\n" +
            "To: recipient@example.test\r\n" +
            "Subject: malformed base64\r\n" +
            "MIME-Version: 1.0\r\n" +
            "Content-Type: multipart/mixed; boundary=officeimo\r\n\r\n" +
            "--officeimo\r\nContent-Type: text/plain\r\n\r\nbody\r\n" +
            "--officeimo\r\nContent-Type: application/octet-stream; name=bad.bin\r\n" +
            "Content-Disposition: attachment; filename=bad.bin\r\n" +
            "Content-Transfer-Encoding: base64\r\n\r\nAA!B\r\n" +
            "--officeimo--\r\n");

        using EmailReadResult result = new EmailDocumentReader().ReadDocument(
            new MemoryStream(artifact, writable: false), OfficeIMO.Email.EmailReadContentStorage.TemporaryFiles, "bad.eml");
        EmailAttachment attachment = Assert.Single(result.Document.Attachments);

        Assert.Contains(result.Diagnostics, diagnostic =>
            diagnostic.Code == "EMAIL_MIME_BASE64_INVALID");
        Assert.NotNull(attachment.ContentSource);
        using Stream content = attachment.OpenContentStream();
        using var reader = new StreamReader(content, Encoding.ASCII);
        Assert.Equal("AA!B", reader.ReadToEnd().Trim());
    }

    [Fact]
    public void StreamingReaderCountsSemanticAttachmentBeforeDecodingExternalContent() {
        byte[] artifact = Encoding.ASCII.GetBytes(
            "MIME-Version: 1.0\r\n" +
            "Content-Type: multipart/mixed; boundary=officeimo\r\n\r\n" +
            "--officeimo\r\nContent-Type: text/calendar\r\n\r\nBEGIN:VCALENDAR\r\nEND:VCALENDAR\r\n" +
            "--officeimo\r\nContent-Type: application/octet-stream; name=large.bin\r\n" +
            "Content-Disposition: attachment; filename=large.bin\r\n\r\n0123456789ABCDEF\r\n" +
            "--officeimo--\r\n");
        var reader = new EmailDocumentReader(new EmailLoadOptions {
            MaxAttachmentBytes = 8,
            MaxAttachments = 1
        });

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            reader.ReadDocument(new MemoryStream(artifact, writable: false), OfficeIMO.Email.EmailReadContentStorage.TemporaryFiles, "semantic.eml"));

        Assert.Equal(nameof(EmailLoadOptions.MaxAttachments), exception.LimitName);
    }

    [Fact]
    public void StreamingReaderCountsNestedAdditionalBodyBeforeDecodingExternalContent() {
        byte[] artifact = Encoding.ASCII.GetBytes(
            "MIME-Version: 1.0\r\n" +
            "Content-Type: multipart/mixed; boundary=outer\r\n\r\n" +
            "--outer\r\nContent-Type: multipart/alternative; boundary=inner\r\n\r\n" +
            "--inner\r\nContent-Type: text/plain\r\n\r\nPrimary body\r\n" +
            "--inner\r\nContent-Type: text/plain\r\n\r\nAdditional body\r\n" +
            "--inner--\r\n" +
            "--outer\r\nContent-Type: application/octet-stream; name=large.bin\r\n" +
            "Content-Disposition: attachment; filename=large.bin\r\n\r\n0123456789ABCDEF\r\n" +
            "--outer--\r\n");
        var reader = new EmailDocumentReader(new EmailLoadOptions {
            MaxAttachmentBytes = 8,
            MaxAttachments = 1
        });

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            reader.ReadDocument(new MemoryStream(artifact, writable: false), OfficeIMO.Email.EmailReadContentStorage.TemporaryFiles, "nested.eml"));

        Assert.Equal(nameof(EmailLoadOptions.MaxAttachments), exception.LimitName);
    }

    [Fact]
    public void TruncatedTnefReturnsDiagnosticsWithoutRetainingTemporaryContent() {
        var document = EmailDocument.Create().Subject("truncated");
        document.AddAttachment(new EmailAttachment {
            FileName = "payload.bin",
            ContentType = "application/octet-stream",
            Content = Enumerable.Range(0, 1024).Select(index => unchecked((byte)index)).ToArray()
        });
        byte[] complete = new EmailDocumentWriter().ToBytes(document, EmailFileFormat.Tnef);
        byte[] truncated = complete.Take(complete.Length - 7).ToArray();

        using EmailReadResult result = new EmailDocumentReader().ReadDocument(
            new MemoryStream(truncated, writable: false), OfficeIMO.Email.EmailReadContentStorage.TemporaryFiles, "winmail.dat");

        Assert.True(result.HasErrors || result.Diagnostics.Count > 0);
        foreach (EmailAttachment attachment in result.Document.Attachments) {
            if (attachment.ContentSource == null) continue;
            using Stream content = attachment.OpenContentStream();
            Assert.True(content.Length <= 1024);
        }
    }

    [Fact]
    public void MalformedCompoundFileReturnsBoundedDiagnostic() {
        byte[] malformed = new byte[512];
        new byte[] { 0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1 }.CopyTo(malformed, 0);

        using EmailReadResult result = new EmailDocumentReader(new EmailLoadOptions {
            MaxInputBytes = 1024,
            MaxCompoundDirectoryEntries = 16
        }).ReadDocument(
                new MemoryStream(malformed, writable: false), OfficeIMO.Email.EmailReadContentStorage.TemporaryFiles, "malformed.msg");

        Assert.True(result.HasErrors);
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_MSG_COMPOUND_INVALID");
        Assert.False(result.UsesFileBackedContent);
    }

    [Theory]
    [InlineData(EmailFileFormat.Eml)]
    [InlineData(EmailFileFormat.OutlookMsg)]
    [InlineData(EmailFileFormat.OutlookTemplate)]
    [InlineData(EmailFileFormat.Tnef)]
    public void DeterministicArtifactsRoundTripUnderMigrationSemantics(EmailFileFormat format) {
        EmailDocument source = CreatePortableDocument();
        var writer = new EmailDocumentWriter();

        byte[] first = writer.ToBytes(source, format);
        byte[] second = writer.ToBytes(source, format);
        using EmailReadResult reopened = new EmailDocumentReader().ReadDocument(
            new MemoryStream(first, writable: false), OfficeIMO.Email.EmailReadContentStorage.TemporaryFiles, FileName(format));
        using EmailReadResult reopenedAgain = new EmailDocumentReader().ReadDocument(
            new MemoryStream(second, writable: false), OfficeIMO.Email.EmailReadContentStorage.TemporaryFiles, FileName(format));
        EmailSemanticComparisonReport comparison = EmailSemanticComparer.Compare(
            reopened.Document, reopenedAgain.Document);

        Assert.Equal(first, second);
        Assert.True(comparison.IsMatch, string.Join(" | ", comparison.Differences.Select(
            difference => string.Concat(difference.Kind, ":", difference.Path))));
    }

    private static EmailDocument CreatePortableDocument() {
        var document = EmailDocument.Create()
            .Subject("deterministic synthetic message")
            .MessageClass("IPM.Note")
            .Date(new DateTimeOffset(2026, 7, 17, 12, 0, 0, TimeSpan.Zero))
            .From(new EmailAddress("sender@example.test", "Sender"));
        document.Body.Text = "deterministic body";
        document.AddRecipient(new EmailRecipient(EmailRecipientKind.To,
            new EmailAddress("recipient@example.test", "Recipient")));
        document.AddAttachment(new EmailAttachment {
            FileName = "synthetic.bin",
            ContentType = "application/octet-stream",
            Content = Enumerable.Range(0, 4096).Select(index => unchecked((byte)index)).ToArray(),
            Length = 4096
        });
        return document;
    }

    private static string FileName(EmailFileFormat format) {
        switch (format) {
            case EmailFileFormat.Eml: return "message.eml";
            case EmailFileFormat.OutlookMsg: return "message.msg";
            case EmailFileFormat.OutlookTemplate: return "message.oft";
            default: return "winmail.dat";
        }
    }
}
