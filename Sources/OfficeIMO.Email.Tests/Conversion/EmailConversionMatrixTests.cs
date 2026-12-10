using MimeKit;
using OfficeIMO;
using OfficeIMO.Email;
using Xunit;

namespace OfficeIMO.Email.Tests;

public sealed class EmailConversionMatrixTests {
    static EmailConversionMatrixTests() => MsgReaderOracle.RegisterCodePages();

    [Theory]
    [InlineData(OutlookItemKind.Message)]
    [InlineData(OutlookItemKind.Appointment)]
    [InlineData(OutlookItemKind.Contact)]
    [InlineData(OutlookItemKind.Task)]
    public void ConvertsSupportedItemsAcrossEmlMsgTnefAndBack(OutlookItemKind kind) {
        EmailDocument source = CreateDocument(kind);
        var writer = new EmailDocumentWriter(new EmailWriterOptions(conversionLossPolicy: EmailConversionLossPolicy.Warn));
        var reader = new EmailDocumentReader();
        EmailDocument current = source;

        foreach (EmailFileFormat target in new[] {
            EmailFileFormat.Eml, EmailFileFormat.OutlookMsg, EmailFileFormat.Tnef, EmailFileFormat.Eml
        }) {
            EmailConversionReport report = writer.AnalyzeConversion(current, target);
            Assert.True(report.CanWrite, string.Join(Environment.NewLine,
                report.Diagnostics.Select(diagnostic => diagnostic.Code + ": " + diagnostic.Message)));
            byte[] artifact = writer.ToBytes(current, target, out EmailWriteResult write);
            Assert.DoesNotContain(write.Diagnostics,
                diagnostic => diagnostic.Severity == EmailDiagnosticSeverity.Error);
            EmailReadResult read = reader.ReadDocument(artifact);
            Assert.DoesNotContain(read.Diagnostics,
                diagnostic => diagnostic.Severity == EmailDiagnosticSeverity.Error);
            Assert.Equal(target, read.Document.Format);
            current = read.Document;

            if (target == EmailFileFormat.Eml) {
                using var stream = new MemoryStream(artifact);
                Assert.NotNull(MimeMessage.Load(stream).Body);
            } else if (target == EmailFileFormat.OutlookMsg) {
                using var oracle = new global::MsgReader.Outlook.Storage.Message(
                    new MemoryStream(artifact), FileAccess.Read, true);
                Assert.False(string.IsNullOrWhiteSpace(oracle.Subject));
            }
        }

        Assert.Equal(kind, current.OutlookItemKind);
        Assert.Equal(source.Subject, current.Subject);
        if (kind == OutlookItemKind.Message) {
            Assert.Equal("Matrix body", current.Body.Text);
            Assert.Equal("matrix.txt", Assert.Single(current.Attachments).FileName);
        } else if (kind == OutlookItemKind.Appointment) {
            Assert.Equal("Matrix Room", current.Appointment!.Location);
            Assert.Equal(source.Appointment!.Start!.Value.UtcDateTime,
                current.Appointment.Start!.Value.UtcDateTime);
        } else if (kind == OutlookItemKind.Contact) {
            Assert.Equal("matrix.contact@example.com", current.Contact!.Email1.Address);
        } else {
            Assert.Equal(0.25, current.Task!.PercentComplete);
        }
    }

    [Fact]
    public void UnchangedProtectedContentCannotCrossFormatsWithoutExplicitLossAcceptance() {
        byte[] source = Encoding.ASCII.GetBytes(
            "Subject: Signed\r\nMIME-Version: 1.0\r\n" +
            "Content-Type: multipart/signed; protocol=\"application/pkcs7-signature\"; boundary=\"s\"\r\n\r\n" +
            "--s\r\nContent-Type: text/plain\r\n\r\nbody\r\n" +
            "--s\r\nContent-Type: application/pkcs7-signature\r\n\r\nsignature\r\n--s--\r\n");
        EmailDocument protectedDocument = new EmailDocumentReader().ReadDocument(source).Document;

        EmailConversionReport report = new EmailDocumentWriter().AnalyzeConversion(
            protectedDocument, EmailFileFormat.OutlookMsg);

        Assert.False(report.CanWrite);
        Assert.Contains(report.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_PROTECTED_CONTENT_REWRITE");
        OfficeConversionReport commonReport = report;
        OfficeDiagnostic diagnostic = Assert.Single(
            commonReport.Diagnostics,
            item => item.Code == "EMAIL_PROTECTED_CONTENT_REWRITE");
        Assert.True(commonReport.HasLoss);
        Assert.Equal(OfficeConversionLossKind.Failure, diagnostic.LossKind);
        Assert.Equal("OfficeIMO.Email", diagnostic.Format);
        Assert.Equal("protection", diagnostic.Location);
        Assert.ThrowsAny<OfficeConversionException>(commonReport.ThrowIfLoss);
    }

    [Fact]
    public void ConversionReportPreservesApproximationCategoryThroughCommonContract() {
        var report = new EmailConversionReport(
            EmailFileFormat.Eml,
            EmailFileFormat.OutlookMsg,
            new[] {
                new EmailDiagnostic(
                    "EMAIL_TEST_APPROXIMATION",
                    "The test value was normalized.",
                    EmailDiagnosticSeverity.Warning,
                    "test/value",
                    OfficeConversionLossKind.Approximation)
            });

        OfficeDiagnostic diagnostic = Assert.Single(report.Diagnostics);

        Assert.True(report.HasPotentialDataLoss);
        Assert.True(report.HasLoss);
        Assert.Equal(OfficeConversionLossKind.Approximation, diagnostic.LossKind);
    }

    [Theory]
    [InlineData(OfficeConversionLossKind.None)]
    [InlineData(OfficeConversionLossKind.Approximation)]
    [InlineData(OfficeConversionLossKind.Omission)]
    public void ExplicitErrorDiagnosticCannotSuppressFailureClassification(OfficeConversionLossKind specifiedLoss) {
        var simple = new EmailDiagnostic(
            "EMAIL_TEST_ERROR",
            "The source could not be converted.",
            EmailDiagnosticSeverity.Error,
            "message/body",
            specifiedLoss);
        var actionable = new EmailDiagnostic(
            "EMAIL_TEST_ACTIONABLE_ERROR",
            "The source could not be converted.",
            EmailDiagnosticSeverity.Error,
            "message/body",
            "Convert",
            null,
            null,
            null,
            null,
            EmailDiagnosticDisposition.Stopped,
            EmailDataLossRisk.None,
            "Inspect the source.",
            false,
            specifiedLoss);

        Assert.Equal(OfficeConversionLossKind.Failure, simple.LossKind);
        Assert.Equal(OfficeConversionLossKind.Failure, actionable.LossKind);
        var report = new EmailConversionReport(EmailFileFormat.Eml, EmailFileFormat.OutlookMsg,
            new[] { simple, actionable });
        Assert.False(report.CanWrite);
        Assert.True(report.HasLoss);
        Assert.All(report.Diagnostics, diagnostic =>
            Assert.Equal(OfficeConversionLossKind.Failure, diagnostic.LossKind));
        Assert.ThrowsAny<OfficeConversionException>(report.ThrowIfLoss);
    }

    [Theory]
    [InlineData(OfficeConversionLossKind.None)]
    [InlineData(OfficeConversionLossKind.Approximation)]
    [InlineData(OfficeConversionLossKind.Omission)]
    public void StoppedDiagnosticCannotSuppressFailureOrAllowPublication(OfficeConversionLossKind specifiedLoss) {
        var stopped = new EmailDiagnostic("EMAIL_TEST_STOPPED", "Processing stopped.",
            EmailDiagnosticSeverity.Warning, "message/body", "Convert", null, null, null, null,
            EmailDiagnosticDisposition.Stopped, EmailDataLossRisk.None, "Inspect source.", false, specifiedLoss);
        var report = new EmailConversionReport(EmailFileFormat.Eml, EmailFileFormat.OutlookMsg,
            new[] { stopped });

        Assert.Equal(OfficeConversionLossKind.Failure, stopped.LossKind);
        Assert.Equal(OfficeConversionLossKind.Failure, Assert.Single(report.Diagnostics).LossKind);
        Assert.False(report.CanWrite);
        Assert.ThrowsAny<OfficeConversionException>(report.ThrowIfLoss);
    }

    private static EmailDocument CreateDocument(OutlookItemKind kind) {
        DateTimeOffset start = new DateTimeOffset(2026, 12, 1, 9, 0, 0, TimeSpan.Zero);
        var document = new EmailDocument {
            Format = EmailFileFormat.OutlookMsg,
            OutlookItemKind = kind,
            Subject = "Matrix " + kind,
            MessageId = "matrix-" + kind.ToString().ToLowerInvariant() + "@example.com",
            Date = start,
            From = new EmailAddress("sender@example.com", "Sender")
        };
        if (kind == OutlookItemKind.Message) {
            document.Body.Text = "Matrix body";
            document.Recipients.Add(new EmailRecipient(EmailRecipientKind.To,
                new EmailAddress("recipient@example.com", "Recipient")));
            document.Attachments.Add(new EmailAttachment {
                FileName = "matrix.txt",
                ContentType = "text/plain",
                Content = Encoding.UTF8.GetBytes("attachment"),
                Length = 10
            });
        } else if (kind == OutlookItemKind.Appointment) {
            document.MessageClass = "IPM.Appointment";
            document.Appointment = new OutlookAppointment {
                Start = start,
                End = start.AddHours(1),
                Location = "Matrix Room",
                BusyStatus = 2
            };
        } else if (kind == OutlookItemKind.Contact) {
            document.MessageClass = "IPM.Contact";
            document.Contact = new OutlookContact {
                DisplayName = "Matrix Contact",
                GivenName = "Matrix",
                Surname = "Contact",
                CompanyName = "Evotec"
            };
            document.Contact.Email1.Address = "matrix.contact@example.com";
        } else {
            document.MessageClass = "IPM.Task";
            document.Task = new OutlookTask {
                Start = start,
                Due = start.AddDays(1),
                Status = 1,
                PercentComplete = 0.25
            };
        }
        return document;
    }
}
