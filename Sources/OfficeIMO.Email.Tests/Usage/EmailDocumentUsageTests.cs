using OfficeIMO.Email;
using System.Text;
using Xunit;

namespace OfficeIMO.Email.Tests;

public sealed class EmailDocumentUsageTests {
    [Fact]
    public void LoadAndSaveUseTheDocumentAsTheSimpleEntryPoint() {
        string directory = CreateTempDirectory();
        try {
            string emlPath = Path.Combine(directory, "message.eml");
            string msgPath = Path.Combine(directory, "message.msg");
            File.WriteAllText(emlPath, BuildEml("Simple API"), Encoding.UTF8);

            EmailDocument document = EmailDocument.Load(emlPath);
            EmailSaveReport write = document.Save(msgPath);
            EmailDocument converted = EmailDocument.Load(msgPath);

            Assert.Equal("Simple API", document.Subject);
            Assert.Equal(EmailFileFormat.OutlookMsg, converted.Format);
            Assert.Equal("Simple API", converted.Subject);
            Assert.True(write.BytesWritten > 0);
            Assert.DoesNotContain(write.NativeDiagnostics,
                diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error);
        } finally {
            Directory.Delete(directory, true);
        }
    }

    [Fact]
    public async Task AsyncSaveInfersKnownExtensionsAndExplicitFormatSupportsOtherNames() {
        string directory = CreateTempDirectory();
        try {
            string sourcePath = Path.Combine(directory, "source.eml");
            string inferredPath = Path.Combine(directory, "converted.msg");
            string explicitPath = Path.Combine(directory, "artifact.bin");
            File.WriteAllText(sourcePath, BuildEml("Async API"), Encoding.UTF8);
            EmailDocument document = await EmailDocument.LoadAsync(sourcePath);

            await document.SaveAsync(inferredPath);
            document.Save(explicitPath, new EmailSaveOptions { Format = EmailFileFormat.Eml });

            Assert.Equal(EmailFileFormat.OutlookMsg,
                EmailDocumentReader.DetectFormat(File.ReadAllBytes(inferredPath)));
            Assert.Equal(EmailFileFormat.Eml,
                EmailDocumentReader.DetectFormat(File.ReadAllBytes(explicitPath)));
            NotSupportedException exception = Assert.Throws<NotSupportedException>(() =>
                document.Save(Path.Combine(directory, "ambiguous.bin")));
            Assert.Contains("EmailSaveOptions.Format", exception.Message, StringComparison.Ordinal);
        } finally {
            Directory.Delete(directory, true);
        }
    }

    [Fact]
    public async Task PathSaveConflictPolicyPreservesOrReplacesAnExistingDestination() {
        string directory = CreateTempDirectory();
        try {
            string synchronousPath = Path.Combine(directory, "synchronous.eml");
            string asynchronousPath = Path.Combine(directory, "asynchronous.eml");
            byte[] existingContent = Encoding.UTF8.GetBytes("existing destination");
            File.WriteAllBytes(synchronousPath, existingContent);
            File.WriteAllBytes(asynchronousPath, existingContent);
            var document = EmailDocument.Create().Subject("Conflict policy");

            var keepExisting = new EmailSaveOptions { FileConflict = OfficeFileConflictPolicy.Fail };
            Assert.Throws<IOException>(() =>
                document.Save(synchronousPath, keepExisting));
            await Assert.ThrowsAsync<IOException>(() =>
                document.SaveAsync(asynchronousPath, keepExisting));

            Assert.Equal(existingContent, File.ReadAllBytes(synchronousPath));
            Assert.Equal(existingContent, File.ReadAllBytes(asynchronousPath));

            document.Save(synchronousPath);
            await document.SaveAsync(asynchronousPath);

            Assert.False(existingContent.SequenceEqual(File.ReadAllBytes(synchronousPath)));
            Assert.False(existingContent.SequenceEqual(File.ReadAllBytes(asynchronousPath)));
            Assert.Equal("Conflict policy", EmailDocument.Load(synchronousPath).Subject);
            Assert.Equal("Conflict policy", EmailDocument.Load(asynchronousPath).Subject);
        } finally {
            Directory.Delete(directory, true);
        }
    }

    [Fact]
    public void PathSaveRejectsUnknownConflictPolicyBeforeOpeningTheDestination() {
        string directory = CreateTempDirectory();
        try {
            string outputPath = Path.Combine(directory, "message.eml");
            var document = EmailDocument.Create().Subject("Invalid conflict policy");

            Assert.Throws<ArgumentOutOfRangeException>(() =>
                document.Save(outputPath, new EmailSaveOptions { FileConflict = (OfficeFileConflictPolicy)42 }));

            Assert.False(File.Exists(outputPath));
        } finally {
            Directory.Delete(directory, true);
        }
    }

    [Fact]
    public void LoadFailsClearlyWhileTheAdvancedReaderRetainsDiagnostics() {
        byte[] invalid = Encoding.UTF8.GetBytes("This is not an email artifact.");

        OfficeInvalidFileException exception = Assert.Throws<OfficeInvalidFileException>(() => EmailDocument.Load(invalid));
        EmailReadResult result = new EmailDocumentReader().ReadDocument(invalid);

        Assert.Contains("EMAIL_FORMAT_UNKNOWN", exception.Message, StringComparison.Ordinal);
        Assert.Equal(OfficeLimitOwners.Email, exception.Owner);
        Assert.True(result.HasErrors);
        Assert.Equal(EmailFileFormat.Unknown, result.Document.Format);
    }

    [Fact]
    public void SaveDoesNotCreatePartialOutputWhenSerializationReportsAnError() {
        string directory = CreateTempDirectory();
        try {
            string outputPath = Path.Combine(directory, "message.eml");
            string existingOutputPath = Path.Combine(directory, "existing-message.eml");
            string diagnosticOutputPath = Path.Combine(directory, "diagnostic-message.eml");
            byte[] existingContent = Encoding.UTF8.GetBytes("existing destination");
            File.WriteAllBytes(existingOutputPath, existingContent);
            var document = EmailDocument.Create().Subject("Missing attachment content");
            document.AddAttachment(new EmailAttachment {
                FileName = "missing.bin",
                ContentType = "application/octet-stream",
                Length = 10
            });

            OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() => document.Save(outputPath));
            Assert.Throws<OfficeConversionException>(() => document.Save(existingOutputPath));
            EmailSaveReport diagnosticResult = new EmailDocumentWriter().Write(
                document, diagnosticOutputPath, EmailFileFormat.Eml);

            Assert.Contains("EMAIL_ATTACHMENT_CONTENT_UNAVAILABLE", exception.Message, StringComparison.Ordinal);
            Assert.Contains(Assert.IsType<EmailSaveReport>(exception.Report).NativeDiagnostics,
                diagnostic => diagnostic.Code == "EMAIL_ATTACHMENT_CONTENT_UNAVAILABLE");
            Assert.False(File.Exists(outputPath));
            Assert.Equal(existingContent, File.ReadAllBytes(existingOutputPath));
            Assert.True(diagnosticResult.HasErrors);
            Assert.True(File.Exists(diagnosticOutputPath));
        } finally {
            Directory.Delete(directory, true);
        }
    }

    [Fact]
    public async Task SaveDoesNotModifyCallerStreamWhenSerializationReportsAnError() {
        byte[] existingContent = Encoding.UTF8.GetBytes("existing destination");
        var document = EmailDocument.Create().Subject("Missing attachment content");
        document.AddAttachment(new EmailAttachment {
            FileName = "missing.bin",
            ContentType = "application/octet-stream",
            Length = 10
        });
        using var synchronous = new MemoryStream();
        synchronous.Write(existingContent, 0, existingContent.Length);
        synchronous.Position = 3;
        using var asynchronous = new MemoryStream();
        asynchronous.Write(existingContent, 0, existingContent.Length);
        asynchronous.Position = 5;

        Assert.Throws<OfficeConversionException>(() => document.Save(synchronous));
        await Assert.ThrowsAsync<OfficeConversionException>(() => document.SaveAsync(asynchronous));

        Assert.Equal(existingContent, synchronous.ToArray());
        Assert.Equal(3, synchronous.Position);
        Assert.Equal(existingContent, asynchronous.ToArray());
        Assert.Equal(5, asynchronous.Position);
    }

    private static string CreateTempDirectory() {
        string path = Path.Combine(Path.GetTempPath(), Path.GetRandomFileName());
        Directory.CreateDirectory(path);
        return path;
    }

    private static string BuildEml(string subject) => string.Join("\r\n", new[] {
        "From: Alice <alice@example.com>",
        "To: Bob <bob@example.com>",
        $"Subject: {subject}",
        "Date: Mon, 21 Jun 2021 10:00:00 +0000",
        "Message-ID: <simple-api@example.com>",
        "MIME-Version: 1.0",
        "Content-Type: text/plain; charset=utf-8",
        string.Empty,
        "Hello"
    });
}
