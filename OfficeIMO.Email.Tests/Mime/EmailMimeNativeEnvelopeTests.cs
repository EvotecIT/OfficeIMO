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
        Assert.Equal(new[] { "recipients/0", "recipients/1" }, result.Diagnostics
            .Where(item => item.Code == EmailArtifactDiagnosticCodes.RecipientRoleNotRepresentedInEml)
            .Select(item => item.Location));

        var permissive = new EmailDocumentWriter(new EmailWriterOptions(EmailConversionLossPolicy.Warn));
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
        var writer = new EmailDocumentWriter(new EmailWriterOptions(EmailConversionLossPolicy.Warn));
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
            Assert.Contains(result.Diagnostics, item => item.Code == EmailArtifactDiagnosticCodes.NativeAddressUnresolvedForEml &&
                item.Severity == EmailDiagnosticSeverity.Error && item.Location == "recipients/0");
        }
    }

    [Fact]
    public void PortableEmlUsesProjectedScalarAddressesWhenRetainedHeadersAreUnresolved() {
        var message = new EmailDocument {
            Subject = "Resolved envelope",
            From = new EmailAddress("author@example.test") { AddressType = "EX" },
            Sender = new EmailAddress("sender@example.test")
        };
        message.Headers.Add(new EmailHeader("From", "/o=Example/ou=Recipients/cn=Author"));
        message.Headers.Add(new EmailHeader("Sender", "Broken <"));
        var writer = new EmailDocumentWriter(new EmailWriterOptions { RequirePortableMailboxAddresses = true });

        byte[] data = writer.ToBytes(message, EmailFileFormat.Eml, out EmailWriteResult result);

        Assert.False(result.HasErrors);
        Assert.DoesNotContain(result.Diagnostics, diagnostic =>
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
        message.Headers.Add(new EmailHeader("To", "AUTHOR@example.test, COPY@example.test, retained@example.test, RETAINED@example.test"));
        message.Headers.Add(new EmailHeader("Cc", "Author@example.test"));
        var writer = new EmailDocumentWriter(new EmailWriterOptions { RequirePortableMailboxAddresses = true });

        byte[] data = writer.ToBytes(message, EmailFileFormat.Eml, out EmailWriteResult result);

        Assert.False(result.HasErrors);
        using EmailReadResult reopened = new EmailDocumentReader().ReadDocument(data);
        Assert.Equal(new[] { "author@example.test", "retained@example.test" }, reopened.Document.Recipients
            .Where(recipient => recipient.Kind == EmailRecipientKind.To).Select(recipient => recipient.Address.Address));
        Assert.Equal("copy@example.test", Assert.Single(reopened.Document.Recipients,
            recipient => recipient.Kind == EmailRecipientKind.Cc).Address.Address);
    }
}
