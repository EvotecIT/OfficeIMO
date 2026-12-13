using MimeKit;
using OfficeIMO.Email;
using Xunit;

namespace OfficeIMO.Email.Tests;

public sealed class EmailMimeEditingTests {
    private const string OriginalSubject = "Subject: Archive\r\n summary\r\n";
    private const string Digest = "From: Alice <alice@example.test>, Bob <bob@example.test>\r\n" +
        "Sender: archive@example.test\r\nTo: Team: alice@example.test, bob@example.test;, undisclosed:;\r\n" +
        OriginalSubject + "MIME-Version: 1.0\r\nContent-Type: multipart/digest; boundary=d\r\n\r\n" +
        "Digest preamble\r\n--d\r\n\r\nFrom: child@example.test\r\nSubject: Digest child\r\n\r\nchild body\r\n" +
        "--d--\r\nDigest epilogue\r\n";

    [Fact]
    public async Task SubjectOnlyEditPreservesDigestBytesAndStructuredAddresses() {
        byte[] source = Encoding.ASCII.GetBytes(Digest);
        using EmailReadResult read = new EmailDocumentReader(new EmailReaderOptions(preserveRawSource: true)).ReadDocument(source);
        EmailDocument document = read.Document;
        document.Subject = "Revised archive summary";
        var writer = new EmailDocumentWriter(new EmailSaveOptions { PreserveRawSource = true });

        Assert.False(writer.AnalyzeConversion(document).HasPotentialDataLoss);
        using var output = new MemoryStream();
        EmailWriteResult result = await writer.WriteAsync(document, output);

        byte[] expected = Encoding.ASCII.GetBytes(Digest.Replace(OriginalSubject, "Subject: Revised archive summary\r\n"));
        Assert.Equal(expected, output.ToArray());
        Assert.Equal(EmailArtifactSourceSelection.PreservedSourceWithSubjectEdit, result.SourceSelection);
        Assert.Equal(EmailConversionLossDisposition.None, result.LossDisposition);
        Assert.Equal(EmailAttachmentContentLifetime.NotAccessed, result.AttachmentContentLifetime);

        output.Position = 0;
        using MimeMessage reopened = MimeMessage.Load(output);
        Assert.Equal(2, reopened.From.Count);
        Assert.Equal(2, Assert.IsType<GroupAddress>(reopened.To[0]).Members.Count);
        Assert.Empty(Assert.IsType<GroupAddress>(reopened.To[1]).Members);
        var digest = Assert.IsAssignableFrom<Multipart>(reopened.Body);
        Assert.Equal("digest", digest.ContentType.MediaSubtype);
        Assert.Equal("Digest child", Assert.IsType<MimeMessage>(Assert.IsType<MessagePart>(Assert.Single(digest)).Message).Subject);
    }

    [Fact]
    public void BodyEditRequiresExplicitAcceptanceOfSourceStructureLoss() {
        using EmailReadResult read = new EmailDocumentReader(new EmailReaderOptions(preserveRawSource: true))
            .ReadDocument(Encoding.ASCII.GetBytes(Digest));
        EmailDocument document = read.Document;
        document.Subject = "Edited";
        document.Body.Text = "New parent content";
        var strict = new EmailDocumentWriter(new EmailSaveOptions { PreserveRawSource = true });

        EmailConversionReport report = strict.AnalyzeConversion(document);
        Assert.False(report.CanWrite);
        Assert.Contains(report.Diagnostics, item => item.Code == EmailArtifactDiagnosticCodes.MimeStructureNotPreserved);
        Assert.Contains(report.Diagnostics, item => item.Code == EmailArtifactDiagnosticCodes.MimeAddressStructureNotPreserved);
        using var output = new MemoryStream();
        EmailWriteResult blocked = strict.Write(document, output);
        Assert.Equal(EmailConversionLossDisposition.Blocked, blocked.LossDisposition);
        Assert.Equal(0, output.Length);

        var permissive = new EmailDocumentWriter(new EmailSaveOptions {
            LossPolicy = OfficeLossPolicy.Report,
            PreserveRawSource = true
        });
        EmailWriteResult accepted = permissive.Write(document, output);
        Assert.Equal(EmailConversionLossDisposition.Accepted, accepted.LossDisposition);
        Assert.Contains(accepted.NativeDiagnostics, item => item.Code == EmailArtifactDiagnosticCodes.MimeStructureNotPreserved);
        output.Position = 0;
        using MimeMessage regenerated = MimeMessage.Load(output);
        Assert.Equal("New parent content", Assert.IsType<string>(regenerated.TextBody).Trim());
    }

    [Fact]
    public void RegeneratingEmbeddedMessageReportsLossAtTheNestedMimePart() {
        const string alternative = "Subject: Alternative order\r\nContent-Type: multipart/alternative; boundary=a\r\n\r\n" +
            "--a\r\nContent-Type: text/html\r\n\r\n<p>HTML fallback</p>\r\n" +
            "--a\r\nContent-Type: text/plain\r\n\r\nPreferred plain text\r\n--a--\r\n";
        using EmailReadResult read = new EmailDocumentReader().ReadDocument(Encoding.ASCII.GetBytes(alternative));
        var parent = new EmailDocument { Subject = "Outer" };
        parent.Attachments.Add(new EmailAttachment { FileName = "child.eml", EmbeddedDocument = read.Document });

        byte[] data = new EmailDocumentWriter().ToBytes(parent, EmailFileFormat.Eml, out EmailWriteResult result);

        Assert.Empty(data);
        Assert.Equal(EmailConversionLossDisposition.Blocked, result.LossDisposition);
        Assert.Contains(result.NativeDiagnostics, item => item.Code == EmailArtifactDiagnosticCodes.MimeStructureNotPreserved &&
            item.Location == "attachment/0/message/part[1]");
    }

    [Fact]
    public void SubjectEditRespectsBccOmissionInEmbeddedMessages() {
        const string source = "Subject: Outer\r\nContent-Type: multipart/mixed; boundary=m\r\n\r\n" +
            "--m\r\nContent-Type: text/plain\r\n\r\nOuter body\r\n" +
            "--m\r\nContent-Type: message/rfc822\r\n\r\nSubject: Child\r\n" +
            "Bcc: hidden@example.test\r\n\r\nChild body\r\n--m--\r\n";
        using EmailReadResult read = new EmailDocumentReader(new EmailReaderOptions(preserveRawSource: true))
            .ReadDocument(Encoding.ASCII.GetBytes(source));
        read.Document.Subject = "Revised";
        var writer = new EmailDocumentWriter(new EmailSaveOptions { PreserveRawSource = true });

        byte[] data = writer.ToBytes(read.Document, EmailFileFormat.Eml, out EmailWriteResult result);

        Assert.Equal(EmailArtifactSourceSelection.Regenerated, result.SourceSelection);
        using var output = new MemoryStream(data);
        using MimeMessage reopened = MimeMessage.Load(output);
        Assert.Equal("Revised", reopened.Subject);
        MessagePart childPart = Assert.Single(Assert.IsAssignableFrom<Multipart>(reopened.Body).OfType<MessagePart>());
        Assert.Empty(Assert.IsType<MimeMessage>(childPart.Message).Bcc);
    }

    [Fact]
    public void RegeneratingIndependentRelatedScopesBlocksMergingDuplicateContentIds() {
        const string source = "Subject: Shared resource identifier\r\nContent-Type: multipart/mixed; boundary=m\r\n\r\n" +
            "--m\r\nContent-Type: multipart/related; boundary=a; type=\"text/html\"; start=\"<root-a>\"\r\n\r\n" +
            "--a\r\nContent-Type: text/html\r\nContent-ID: <root-a>\r\n\r\n<img src=\"cid:logo@example.test\"> A\r\n" +
            "--a\r\nContent-Type: image/png\r\nContent-ID: <logo@example.test>\r\n\r\nimage A\r\n--a--\r\n" +
            "--m\r\nContent-Type: multipart/related; boundary=b; type=\"text/html\"; start=\"<root-b>\"\r\n\r\n" +
            "--b\r\nContent-Type: text/html\r\nContent-ID: <root-b>\r\n\r\n<img src=\"cid:logo@example.test\"> B\r\n" +
            "--b\r\nContent-Type: image/png\r\nContent-ID: <logo@example.test>\r\n\r\nimage B\r\n--b--\r\n--m--\r\n";
        using EmailReadResult read = new EmailDocumentReader().ReadDocument(Encoding.ASCII.GetBytes(source));
        var writer = new EmailDocumentWriter();
        var report = writer.AnalyzeConversion(read.Document);
        using var output = new MemoryStream();

        EmailWriteResult result = writer.Write(read.Document, output);

        Assert.False(report.CanWrite);
        Assert.Contains(report.Diagnostics, item => item.Code == EmailArtifactDiagnosticCodes.MimeStructureNotPreserved &&
            item.Location == "message/part[1]");
        Assert.Contains(report.Diagnostics, item => item.Code == EmailArtifactDiagnosticCodes.MimeStructureNotPreserved &&
            item.Location == "message/part[1]/part[0]");
        Assert.Equal(EmailConversionLossDisposition.Blocked, result.LossDisposition);
        Assert.Equal(0, output.Length);
    }
}
