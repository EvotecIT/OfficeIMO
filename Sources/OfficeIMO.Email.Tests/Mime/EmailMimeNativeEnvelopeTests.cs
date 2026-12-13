using OfficeIMO.Email;
using Xunit;

namespace OfficeIMO.Email.Tests;

public sealed class EmailMimeNativeEnvelopeTests {
    [Fact]
    public void PlainMsgResourceRolesRequireAcceptingAnExplicitLoss() {
        var message = new EmailDocument { Subject = "Resource booking" };
        message.Recipients.Add(new EmailRecipient(EmailRecipientKind.Room, new EmailAddress("room@example.test")));
        message.Recipients.Add(new EmailRecipient(EmailRecipientKind.Resource, new EmailAddress("resource@example.test")));
        var writer = new EmailDocumentWriter();
        using EmailReadResult read = new EmailDocumentReader().ReadDocument(writer.ToBytes(message, EmailFileFormat.OutlookMsg));
        Assert.Equal(new[] { EmailRecipientKind.Room, EmailRecipientKind.Resource }, read.Document.Recipients.Select(item => item.Kind));

        byte[] blocked = writer.ToBytes(read.Document, EmailFileFormat.Eml, out EmailWriteResult result);

        Assert.Empty(blocked);
        Assert.Equal(EmailConversionLossDisposition.Blocked, result.LossDisposition);
        Assert.Equal(new[] { "recipients/0", "recipients/1" }, result.NativeDiagnostics
            .Where(item => item.Code == EmailArtifactDiagnosticCodes.RecipientRoleNotRepresentedInEml)
            .Select(item => item.Location));

        var permissive = new EmailDocumentWriter(new EmailSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        byte[] regenerated = permissive.ToBytes(read.Document, EmailFileFormat.Eml, out EmailWriteResult accepted);
        Assert.Equal(EmailConversionLossDisposition.Accepted, accepted.LossDisposition);
        Assert.DoesNotContain("room@example.test", Encoding.UTF8.GetString(regenerated), StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("resource@example.test", Encoding.UTF8.GetString(regenerated), StringComparison.OrdinalIgnoreCase);
    }

    [Theory]
    [InlineData("/o=Example/ou=Recipients/cn=Employee", false)]
    [InlineData("resolved@example.test", true)]
    public void EmlRequiresResolvedSmtpForNativeExchangeAddresses(string address, bool resolved) {
        var message = new EmailDocument { Subject = "Exchange message" };
        message.Recipients.Add(new EmailRecipient(EmailRecipientKind.To, new EmailAddress(address) { AddressType = "EX" }));
        var writer = new EmailDocumentWriter(new EmailSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        using EmailReadResult read = new EmailDocumentReader().ReadDocument(writer.ToBytes(message, EmailFileFormat.OutlookMsg));
        Assert.Equal("EX", Assert.Single(read.Document.Recipients).Address.AddressType);

        EmailConversionReport report = writer.AnalyzeConversion(read.Document);
        byte[] data = writer.ToBytes(read.Document, EmailFileFormat.Eml, out EmailWriteResult result);

        Assert.Equal(resolved, report.CanWrite);
        if (resolved) {
            using EmailReadResult reopened = new EmailDocumentReader().ReadDocument(data);
            Assert.Equal(address, Assert.Single(reopened.Document.Recipients).Address.Address);
        } else {
            Assert.Empty(data);
            Assert.Equal(EmailConversionLossDisposition.Blocked, result.LossDisposition);
            Assert.Contains(result.NativeDiagnostics, item => item.Code == EmailArtifactDiagnosticCodes.NativeAddressUnresolvedForEml &&
                item.Severity == EmailDiagnosticSeverity.Error && item.Location == "recipients/0");
        }
    }

    [Theory]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(false, false)]
    public void PortableEmlWritesEffectiveScalarsAndReportsUnresolvedScalars(bool projectedPortable, bool retainedPortable) {
        var message = new EmailDocument {
            Subject = "Resolved envelope",
            From = new EmailAddress(projectedPortable ? "author@example.test" : "/o=Example/ou=Recipients/cn=Author") { AddressType = "EX" },
            Sender = new EmailAddress(projectedPortable ? "sender@example.test" : "/o=Example/ou=Recipients/cn=Sender") { AddressType = "EX" }
        };
        message.Headers.Add(new EmailHeader("From", retainedPortable ? "author@example.test" : "/o=Example/ou=Recipients/cn=Author"));
        message.Headers.Add(new EmailHeader("Sender", retainedPortable ? "sender@example.test" : "Broken <"));
        var writer = new EmailDocumentWriter(new EmailSaveOptions { RequirePortableMailboxAddresses = true });

        byte[] data = writer.ToBytes(message, EmailFileFormat.Eml, out EmailWriteResult result);

        if (!projectedPortable && !retainedPortable) {
            Assert.Empty(data);
            Assert.Equal(EmailConversionLossDisposition.Blocked, result.LossDisposition);
            Assert.Equal(new[] { "headers/from", "headers/sender" }, result.NativeDiagnostics
                .Where(diagnostic => diagnostic.Code == EmailArtifactDiagnosticCodes.NativeAddressUnresolvedForEml)
                .Select(diagnostic => diagnostic.Location));
            return;
        }

        Assert.False(result.HasErrors);
        Assert.DoesNotContain(result.NativeDiagnostics, diagnostic =>
            diagnostic.Code == EmailArtifactDiagnosticCodes.NativeAddressUnresolvedForEml);
        using EmailReadResult reopened = new EmailDocumentReader().ReadDocument(data);
        Assert.Equal("author@example.test", reopened.Document.From?.Address);
        Assert.Equal("sender@example.test", reopened.Document.Sender?.Address);
    }

    [Fact]
    public void PortableEmlKeepsRawOnlyRecipientsInTheirRoleAndUsesProjectedRolesForDuplicates() {
        var message = new EmailDocument { Subject = "Recipient roles" };
        message.Recipients.Add(new EmailRecipient(EmailRecipientKind.To, new EmailAddress("author@example.test")));
        message.Recipients.Add(new EmailRecipient(EmailRecipientKind.Cc, new EmailAddress("copy@example.test")));
        message.Recipients.Add(new EmailRecipient(EmailRecipientKind.ReplyTo, new EmailAddress("reply@example.test")));
        message.Headers.Add(new EmailHeader("To", "AUTHOR@example.test, COPY@example.test, retained@example.test, RETAINED@example.test"));
        message.Headers.Add(new EmailHeader("Cc", "Author@example.test"));
        message.Headers.Add(new EmailHeader("Bcc", "blind@example.test"));
        var writer = new EmailDocumentWriter(new EmailSaveOptions {
            IncludeBccHeader = true,
            RequirePortableMailboxAddresses = true
        });

        byte[] data = writer.ToBytes(message, EmailFileFormat.Eml, out EmailWriteResult result);

        Assert.False(result.HasErrors);
        using EmailReadResult reopened = new EmailDocumentReader().ReadDocument(data);
        Assert.Equal(new[] { "author@example.test", "retained@example.test" }, reopened.Document.Recipients
            .Where(recipient => recipient.Kind == EmailRecipientKind.To).Select(recipient => recipient.Address.Address));
        Assert.Equal("copy@example.test", Assert.Single(reopened.Document.Recipients,
            recipient => recipient.Kind == EmailRecipientKind.Cc).Address.Address);
        Assert.Equal("blind@example.test", Assert.Single(reopened.Document.Recipients,
            recipient => recipient.Kind == EmailRecipientKind.Bcc).Address.Address);
        Assert.Equal("reply@example.test", Assert.Single(reopened.Document.Recipients,
            recipient => recipient.Kind == EmailRecipientKind.ReplyTo).Address.Address);
    }

    [Theory]
    [InlineData("undisclosed-recipients:;", true)]
    [InlineData("\"Empty, Group\": (hidden);, Staff:;", true)]
    [InlineData("undisclosed-recipients:", false)]
    [InlineData("undisclosed-recipients:;, Broken <", false)]
    [InlineData("undisclosed-recipients:; Staff:;", false)]
    public void PortableEmlAcceptsEmptyGroupsAndReportsMalformedAddressLists(string value, bool valid) {
        var message = new EmailDocument { Subject = "Recipient group" };
        message.Headers.Add(new EmailHeader("To", value));
        var writer = new EmailDocumentWriter(new EmailSaveOptions { RequirePortableMailboxAddresses = true });

        byte[] eml = writer.ToBytes(message, EmailFileFormat.Eml, out EmailWriteResult write);

        if (!valid) {
            Assert.Empty(eml);
            Assert.Contains(write.NativeDiagnostics, diagnostic => diagnostic.Code == EmailArtifactDiagnosticCodes.NativeAddressUnresolvedForEml &&
                diagnostic.Location == "headers/to");
            return;
        }

        Assert.False(write.HasErrors);
        using EmailReadResult reopened = new EmailDocumentReader().ReadDocument(eml);
        Assert.Empty(reopened.Document.Recipients);
    }
}
