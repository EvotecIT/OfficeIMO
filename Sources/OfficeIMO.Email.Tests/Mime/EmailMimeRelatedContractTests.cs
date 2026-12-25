using MimeKit;
using OfficeIMO.Email;
using Xunit;

namespace OfficeIMO.Email.Tests;

public sealed class EmailMimeRelatedContractTests {
    [Fact]
    public void ReaderRetainsRelatedMembershipAndHtmlRootIdentity() {
        const string eml = "MIME-Version: 1.0\r\n" +
            "Content-Type: multipart/related; boundary=archive; type=\"text/html\"; start=\"<root>\"\r\n\r\n" +
            "--archive\r\nContent-Type: image/png\r\nContent-ID: <logo>\r\n\r\npng\r\n" +
            "--archive\r\nContent-Type: text/html; charset=utf-8\r\nContent-ID: <root>\r\n" +
            "Content-Location: https://example.test/page.html\r\n\r\n<img src=\"cid:logo\">\r\n" +
            "--archive--\r\n";

        EmailDocument document = new EmailDocumentReader().ReadDocument(Encoding.UTF8.GetBytes(eml)).Document;

        Assert.Equal("<img src=\"cid:logo\">", document.Body.Html);
        Assert.Equal("root", document.Body.HtmlContentId);
        Assert.Equal("https://example.test/page.html", document.Body.HtmlContentLocation);
        Assert.True(document.Body.IsHtmlRelatedRoot);
        Assert.True(Assert.Single(document.Attachments).IsMimeRelated);
    }

    [Fact]
    public void WriterPreservesExplicitRelatedPartsAndHtmlRootIdentity() {
        var document = EmailDocument.Create();
        document.Body.Html = "<html><body>archive</body></html>";
        document.Body.HtmlContentId = "root";
        document.Body.HtmlContentLocation = "https://example.test/page.html";
        byte[] css = Encoding.UTF8.GetBytes("body { color: black; }");
        document.AddAttachment(new EmailAttachment {
            ContentType = "text/css",
            ContentLocation = "styles/site.css",
            IsInline = true,
            IsMimeRelated = true,
            Content = css,
            Length = css.LongLength
        });

        byte[] bytes = new EmailDocumentWriter().ToBytes(document);
        string serialized = Encoding.ASCII.GetString(bytes);
        EmailDocument roundTrip = new EmailDocumentReader().ReadDocument(bytes).Document;

        Assert.Contains("multipart/related", serialized, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("type=\"text/html\"", serialized, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("start=\"<root>\"", serialized, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("Content-ID: <root>", serialized, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("Content-Location: https://example.test/page.html", serialized,
            StringComparison.OrdinalIgnoreCase);
        Assert.True(Assert.Single(roundTrip.Attachments).IsMimeRelated);
        Assert.Equal("root", roundTrip.Body.HtmlContentId);
        Assert.Equal("https://example.test/page.html", roundTrip.Body.HtmlContentLocation);
        Assert.True(roundTrip.Body.IsHtmlRelatedRoot);
    }

    [Fact]
    public void WriterCanPreserveRelatedHtmlRootWithoutResources() {
        var document = EmailDocument.Create();
        document.Body.Html = "<html><body>saved</body></html>";
        document.Body.HtmlContentId = "root";
        document.Body.IsHtmlRelatedRoot = true;

        byte[] bytes = new EmailDocumentWriter().ToBytes(document);
        EmailDocument roundTrip = new EmailDocumentReader().ReadDocument(bytes).Document;

        Assert.True(roundTrip.Body.IsHtmlRelatedRoot);
        Assert.Equal("root", roundTrip.Body.HtmlContentId);
        Assert.Empty(roundTrip.Attachments);
    }

    [Fact]
    public void ReaderAndWriterPreserveUnmanagedRelatedParameters() {
        const string eml = "MIME-Version: 1.0\r\n" +
            "Content-Type: multipart/related; boundary=archive; type=\"text/html\"; start-info=\"application/x-test\"\r\n\r\n" +
            "--archive\r\nContent-Type: text/html; charset=utf-8\r\n\r\n" +
            "<html><body>saved</body></html>\r\n--archive--\r\n";

        EmailDocument document = new EmailDocumentReader().ReadDocument(Encoding.UTF8.GetBytes(eml)).Document;
        string serialized = Encoding.ASCII.GetString(new EmailDocumentWriter().ToBytes(document));

        Assert.Contains("start-info=\"application/x-test\"", serialized, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void RegeneratesPlainTextAndRelatedHtmlAlternativesWithoutMovingResources() {
        const string plain = "Logo in the HTML version";
        const string html = "<p><img src=\"cid:logo@example.test\" alt=\"Logo\"></p>";
        byte[] image = Convert.FromBase64String("R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7");
        var body = new BodyBuilder { TextBody = plain, HtmlBody = html };
        MimeEntity resource = body.LinkedResources.Add("logo.gif", image, new ContentType("image", "gif"));
        resource.ContentId = "logo@example.test";
        using var source = new MimeMessage { Subject = "HTML with a plain fallback", Body = body.ToMessageBody() };
        Assert.IsType<MultipartRelated>(Assert.IsType<MultipartAlternative>(source.Body)[1]);
        using var original = new MemoryStream();
        source.WriteTo(original);
        using EmailReadResult read = new EmailDocumentReader().ReadDocument(original.ToArray());
        var writer = new EmailDocumentWriter();

        Assert.True(writer.AnalyzeConversion(read.Document).CanWrite);
        byte[] data = writer.ToBytes(read.Document, EmailFileFormat.Eml, out EmailSaveReport result);

        Assert.Equal(EmailConversionLossDisposition.None, result.LossDisposition);
        using var output = new MemoryStream(data);
        using MimeMessage reopened = MimeMessage.Load(output);
        MultipartAlternative alternative = Assert.IsType<MultipartAlternative>(reopened.Body);
        Assert.Equal(2, alternative.Count);
        Assert.Equal(plain, Assert.IsType<TextPart>(alternative[0]).Text.TrimEnd('\r', '\n'));
        MultipartRelated related = Assert.IsType<MultipartRelated>(alternative[1]);
        Assert.Equal("text/html", related.ContentType.Parameters["type"]);
        Assert.Equal(html, Assert.IsType<TextPart>(related.Root).Text.TrimEnd('\r', '\n'));
        MimePart logo = Assert.Single(related.OfType<MimePart>(), part => part.ContentId == resource.ContentId);
        using var decoded = new MemoryStream();
        logo.Content!.DecodeTo(decoded);
        Assert.Equal(image, decoded.ToArray());

        EmailConversionReport native = writer.AnalyzeConversion(read.Document, EmailFileFormat.OutlookMsg);
        Assert.True(native.CanWrite);
        Assert.False(native.HasLoss);
        EmailDocument msg = EmailDocument.Load(writer.ToBytes(read.Document, EmailFileFormat.OutlookMsg));
        Assert.Equal(plain, msg.Body.Text!.TrimEnd());
        Assert.Contains("cid:logo@example.test", msg.Body.Html);
        EmailAttachment inline = Assert.Single(msg.Attachments);
        Assert.Equal(resource.ContentId, inline.ContentId);
        Assert.Equal(image, inline.Content);

        read.Document.Body.Rtf = @"{\rtf1 Extra representation}";
        EmailConversionReport changed = writer.AnalyzeConversion(read.Document);
        Assert.False(changed.CanWrite);
        Assert.Contains(changed.Diagnostics, item => item.Code == EmailArtifactDiagnosticCodes.MimeStructureNotPreserved &&
            item.Location == "message/part[1]");
        Assert.Empty(writer.ToBytes(read.Document, EmailFileFormat.Eml, out EmailSaveReport blocked));
        Assert.Equal(EmailConversionLossDisposition.Blocked, blocked.LossDisposition);
    }
}
