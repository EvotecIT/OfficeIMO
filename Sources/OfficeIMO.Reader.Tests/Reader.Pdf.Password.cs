using OfficeIMO.Pdf;
using OfficeIMO.Reader;
using OfficeIMO.Reader.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ReaderPdfPasswordTests {
    [Fact]
    public void PasswordDoesNotBypassExtractionPermissionsOrInputLimits() {
        byte[] plain = PdfDocument.Create(pdf => pdf.Page(page => page.Content(content => content.Paragraph("Restricted text.")))).ToBytes();
        byte[] encrypted = PdfDocument.Load(plain).Security.Encrypt(new("reader") {
            OwnerPassword = "owner", AllowedPermissions = PdfStandardPermissions.Accessibility
        }).Pdf;
        Assert.Equal(OfficePasswordFailureReason.Incorrect, Assert.Throws<OfficePasswordException>(() => PdfReaderAdapter.ReadDocument(encrypted,
            pdfOptions: new ReaderPdfOptions { LoadOptions = new PdfLoadOptions { Password = "incorrect" } })).Reason);
        Assert.Throws<PdfPermissionDeniedException>(() => PdfReaderAdapter.ReadDocument(encrypted,
            pdfOptions: new ReaderPdfOptions { LoadOptions = new PdfLoadOptions { Password = "reader" } }));
        OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() => PdfReaderAdapter.ReadDocument(encrypted,
            readerOptions: new ReaderOptions { MaxInputBytes = encrypted.Length - 1 },
            pdfOptions: new ReaderPdfOptions { LoadOptions = new PdfLoadOptions { Password = "owner" } }));
        Assert.Equal(nameof(PdfLoadOptions.MaxInputBytes), Assert.IsType<OfficeLimitExceededException>(error.InnerException).LimitName);
        Assert.Equal(encrypted.Length - 1, error.Limit);
        Assert.Equal(encrypted.Length, error.Actual);
    }

    [Theory]
    [InlineData(ReaderProjection.Full)]
    [InlineData(ReaderProjection.TextAndMetadata)]
    public void CommonPasswordAndNativePolicySurviveReaderProjection(ReaderProjection projection) {
        const string password = "common-reader-secret";
        byte[] plain = PdfDocument.Create(pdf => pdf.Page(page => page.Content(content => content.Paragraph("Protected common text.")))).ToBytes();
        byte[] encrypted = PdfDocument.Load(plain).Security.Encrypt(new(password) {
            OwnerPassword = "owner-secret", AllowedPermissions = PdfStandardPermissions.Accessibility
        }).Pdf;
        var policy = new PdfLoadOptions { PermissionPolicy = PdfPermissionPolicy.IgnoreRestrictions };
        var format = new ReaderPdfOptions { LoadOptions = policy };
        var reader = new OfficeDocumentReaderBuilder().AddPdfHandler(format).Build();
        var common = new ReaderOptions { OpenPassword = password, Projection = projection };
        OfficeDocumentReadResult result = reader.ReadDocument(encrypted, "protected.pdf", common);
        string text = System.Text.Json.JsonSerializer.Serialize(result);
        Assert.Contains("Protected common text.", text);
        Assert.DoesNotContain(password, text);
        Assert.DoesNotContain("owner-secret", text);
        Assert.Same(policy, format.LoadOptions);
        Assert.Equal(PdfPermissionPolicy.IgnoreRestrictions, policy.PermissionPolicy);

        Assert.Equal(OfficePasswordFailureReason.Incorrect, Assert.Throws<OfficePasswordException>(() => reader.ReadDocument(encrypted, "protected.pdf",
            new ReaderOptions { OpenPassword = "incorrect", Projection = projection })).Reason);
        var enforced = new OfficeDocumentReaderBuilder().AddPdfHandler().Build();
        Assert.Throws<PdfPermissionDeniedException>(() => enforced.ReadDocument(encrypted, "protected.pdf", common));
        OfficeIMO.OfficeLimitExceededException error = Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => reader.ReadDocument(encrypted, "protected.pdf",
            new ReaderOptions { OpenPassword = password, Projection = projection, MaxInputBytes = encrypted.Length - 1 }));
        Assert.Contains("MaxInputBytes", error.Message, StringComparison.Ordinal);
        Assert.DoesNotContain(password, error.Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void AuthorizedEncryptedPdfSupportsChunkAndDocumentPathAndStream(bool document, bool stream) {
        const string password = "local-reader-secret";
        byte[] plain = PdfDocument.Create(pdf => pdf.Page(page => page.Content(content => content.Paragraph("Protected source text.")))).ToBytes();
        byte[] encrypted = PdfDocument.Load(plain).Security.Encrypt(new(password) {
            OwnerPassword = "owner-secret", AllowedPermissions = PdfStandardPermissions.CopyContents
        }).Pdf;
        string path = Path.Combine(Path.GetTempPath(), "officeimo-reader-password-" + Guid.NewGuid().ToString("N") + ".pdf");
        File.WriteAllBytes(path, encrypted);
        try {
            var options = new ReaderPdfOptions { LoadOptions = new PdfLoadOptions { Password = password } }.Clone();
            using var input = new MemoryStream(encrypted, writable: false);
            string text = document
                ? System.Text.Json.JsonSerializer.Serialize(stream
                    ? PdfReaderAdapter.ReadDocument(input, "protected.pdf", pdfOptions: options)
                    : PdfReaderAdapter.ReadDocument(path, pdfOptions: options))
                : string.Join("\n", (stream
                    ? PdfReaderAdapter.Read(input, "protected.pdf", pdfOptions: options)
                    : PdfReaderAdapter.Read(path, pdfOptions: options)).Select(chunk => chunk.Text));
            Assert.Contains("Protected source text.", text);
            Assert.DoesNotContain(password, text);
            Assert.DoesNotContain("owner-secret", text);
            Assert.Equal(encrypted, File.ReadAllBytes(path));
        } finally { File.Delete(path); }
    }
}
