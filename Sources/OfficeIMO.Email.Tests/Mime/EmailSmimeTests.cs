using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using OfficeIMO.Email;
using OfficeIMO.Security;
using Xunit;

namespace OfficeIMO.Email.Tests;

public sealed class EmailSmimeTests {
    [Fact]
    public void ClearSignedMessage_VerifiesTheExactFirstMimeEntity() {
        using X509Certificate2 certificate = CreateCertificate("OfficeIMO S-MIME Signer");
        byte[] signedEntity = Encoding.ASCII.GetBytes(
            "Content-Type: text/plain; charset=utf-8\r\n" +
            "Content-Transfer-Encoding: 7bit\r\n\r\n" +
            "Hello from clear-signed S/MIME");
        byte[] signature = OfficeSecurityProvider.Default.SignCmsDetached(signedEntity, certificate);
        byte[] message = CreateClearSignedMessage(signedEntity, signature);
        using EmailReadResult read = new EmailDocumentReader().ReadDocument(message);

        EmailSmimeVerificationResult result = read.Document.Security.Verify(
            OfficeSecurityProvider.Default,
            TrustSelfSigned());

        Assert.Equal(EmailProtectionKind.SmimeClearSigned, result.ProtectionKind);
        Assert.Equal(OfficeSecurityProvider.Default.Name, result.ProviderName);
        Assert.True(result.IsValid);
        // .NET Framework cannot build a chain without allowing downloads, so the default policy leaves the chain undecided there.
#if NETFRAMEWORK
        const SecurityValidationStatus chainStatus = SecurityValidationStatus.Indeterminate;
#else
        const SecurityValidationStatus chainStatus = SecurityValidationStatus.Valid;
#endif
        Assert.Equal(chainStatus, Assert.Single(result.Cryptography!.Signers).CertificateValidation.ChainStatus);
        Assert.Equal(signedEntity, result.SignedMimeEntity);
        Assert.Equal("Hello from clear-signed S/MIME", result.SignedContent?.Body.Text);
        Assert.Contains(result.Diagnostics, diagnostic =>
            diagnostic.Code == EmailDiagnosticCodes.SmimeSignerIdentity);
        Assert.Contains(result.Diagnostics, diagnostic =>
            diagnostic.Code == EmailDiagnosticCodes.SmimeChainStatus);
        Assert.Contains(result.Diagnostics, diagnostic =>
            diagnostic.Code == EmailDiagnosticCodes.SmimeRevocationStatus);
        Assert.Contains(result.Diagnostics, diagnostic =>
            diagnostic.Code == EmailDiagnosticCodes.SmimeTimestampStatus);
    }

    [Fact]
    public void ClearSignedMessage_DetectsContentTampering() {
        using X509Certificate2 certificate = CreateCertificate("OfficeIMO S-MIME Signer");
        byte[] signedEntity = Encoding.ASCII.GetBytes("Content-Type: text/plain\r\n\r\nOriginal");
        byte[] signature = OfficeSecurityProvider.Default.SignCmsDetached(signedEntity, certificate);
        byte[] tamperedEntity = Encoding.ASCII.GetBytes("Content-Type: text/plain\r\n\r\nTampered");
        using EmailReadResult read = new EmailDocumentReader().ReadDocument(
            CreateClearSignedMessage(tamperedEntity, signature));

        EmailSmimeVerificationResult result = read.Document.Security.Verify(
            OfficeSecurityProvider.Default,
            TrustSelfSigned());

        Assert.False(result.IsValid);
        Assert.Equal(SecurityValidationStatus.Invalid, result.Cryptography?.Signers[0].DigestStatus);
    }

    [Fact]
    public void ClearSignedMessage_VerifiesCanonicalMimeAfterTransportLineEndingNormalization() {
        using X509Certificate2 certificate = CreateCertificate("OfficeIMO canonical S-MIME signer");
        byte[] canonical = Encoding.ASCII.GetBytes(
            "Content-Type: text/plain; charset=utf-8\r\n" +
            "Content-Transfer-Encoding: 7bit\r\n\r\n" +
            "Outlook canonical content\r\n");
        byte[] signature = OfficeSecurityProvider.Default.SignCmsDetached(canonical, certificate);
        byte[] normalizedByTransport = Encoding.ASCII.GetBytes(
            Encoding.ASCII.GetString(CreateClearSignedMessage(canonical, signature))
                .Replace("\r\n", "\n"));
        using EmailReadResult read = new EmailDocumentReader().ReadDocument(normalizedByTransport);

        EmailSmimeVerificationResult result = read.Document.Security.Verify(
            OfficeSecurityProvider.Default,
            TrustSelfSigned());

        Assert.True(result.IsValid);
        Assert.NotNull(result.SignedMimeEntity);
        Assert.DoesNotContain((byte)'\r', result.SignedMimeEntity!);
        Assert.Contains(result.Diagnostics, diagnostic =>
            diagnostic.Code == "EMAIL_SMIME_CANONICAL_LINE_ENDINGS_APPLIED");
        Assert.Equal("Outlook canonical content\n", result.SignedContent?.Body.Text);
    }

    [Fact]
    public void ClearSignedMessage_DoesNotCanonicalizeBeyondConfiguredContentLimit() {
        using X509Certificate2 certificate = CreateCertificate("OfficeIMO bounded canonical S-MIME signer");
        byte[] canonical = Encoding.ASCII.GetBytes(
            "Content-Type: text/plain; charset=utf-8\r\n" +
            "Content-Transfer-Encoding: 7bit\r\n\r\n" +
            "Bounded canonical content\r\n");
        byte[] signature = OfficeSecurityProvider.Default.SignCmsDetached(canonical, certificate);
        byte[] normalizedEntity = Encoding.ASCII.GetBytes(
            Encoding.ASCII.GetString(canonical).Replace("\r\n", "\n"));
        byte[] normalizedByTransport = Encoding.ASCII.GetBytes(
            Encoding.ASCII.GetString(CreateClearSignedMessage(canonical, signature))
                .Replace("\r\n", "\n"));
        using EmailReadResult read = new EmailDocumentReader().ReadDocument(normalizedByTransport);
        CmsVerificationOptions options = TrustSelfSigned();
        options.MaxContentBytes = normalizedEntity.LongLength;

        EmailSmimeVerificationResult result = read.Document.Security.Verify(
            OfficeSecurityProvider.Default,
            options);

        Assert.False(result.IsValid);
        Assert.DoesNotContain(result.Diagnostics, diagnostic =>
            diagnostic.Code == "EMAIL_SMIME_CANONICAL_LINE_ENDINGS_APPLIED");
    }

    [Theory]
    [InlineData(EmailFileFormat.OutlookMsg)]
    [InlineData(EmailFileFormat.Tnef)]
    public void OutlookClearSignedAttachment_VerifiesTheRetainedMultipartEntity(EmailFileFormat format) {
        using X509Certificate2 certificate = CreateCertificate("OfficeIMO Outlook S-MIME Signer");
        byte[] signedEntity = Encoding.ASCII.GetBytes(
            "Content-Type: text/plain; charset=utf-8\r\n\r\n" +
            "Outlook retained clear-signed body");
        byte[] signature = OfficeSecurityProvider.Default.SignCmsDetached(signedEntity, certificate);
        byte[] protectedEntity = CreateClearSignedMimeEntity(signedEntity, signature);
        var source = EmailDocument.Create()
            .Format(format)
            .MessageClass("IPM.Note.SMIME.MultipartSigned")
            .Subject("Outlook clear signed");
        source.AddAttachment(new EmailAttachment {
            FileName = "SMIME.p7m",
            ContentType = "multipart/signed",
            Content = protectedEntity,
            Length = protectedEntity.Length,
            MapiAttachMethod = 1
        });
        using EmailReadResult read = new EmailDocumentReader().ReadDocument(
            new EmailDocumentWriter().ToBytes(source, format));

        EmailSmimeVerificationResult result = read.Document.Security.Verify(
            OfficeSecurityProvider.Default,
            TrustSelfSigned());

        Assert.Equal(EmailProtectionKind.SmimeClearSigned, result.ProtectionKind);
        Assert.True(result.IsValid);
        Assert.Equal(signedEntity, result.SignedMimeEntity);
        Assert.Equal("Outlook retained clear-signed body", result.SignedContent?.Body.Text);
    }

    [Fact]
    public void OpaqueSignedMessage_VerifiesAndProjectsEncapsulatedMimeContent() {
        using X509Certificate2 certificate = CreateCertificate("OfficeIMO Opaque Signer");
        byte[] content = Encoding.ASCII.GetBytes("Content-Type: text/plain\r\n\r\nOpaque signed body");
        byte[] cms = OfficeSecurityProvider.Default.SignCmsEncapsulated(content, certificate);
        using EmailReadResult read = new EmailDocumentReader().ReadDocument(CreateOpaqueMessage(cms, "signed-data"));

        EmailSmimeVerificationResult result = read.Document.Security.Verify(
            OfficeSecurityProvider.Default,
            TrustSelfSigned());

        Assert.Equal(EmailProtectionKind.SmimeOpaque, result.ProtectionKind);
        Assert.True(result.IsValid);
        Assert.Equal(content, result.SignedMimeEntity);
        Assert.Equal("Opaque signed body", result.SignedContent?.Body.Text);
    }

    [Fact]
    public void EncapsulatedContentIsReadFromChunksOfUnstatedLength() {
        // Signing software that streams its output leaves the lengths open and splits the content (X.690 8.1.3.6 and 8.7.3).
        byte[] signedData = FromHex("30800609" + "2A864886F70D010702" + "A0803080" + "020101" + "3100" +
            "30800609" + "2A864886F70D010701" + "A0802480" + "0403" + "4F6E65" + "2405" + "0403" + "54776F" + "0000" + "0000" + "0000" +
            "3100" + "0000" + "0000" + "0000");
        byte[] detached = FromHex("30800609" + "2A864886F70D010702" + "A0803080" + "020101" + "3100" +
            "300B0609" + "2A864886F70D010701" + "3100" + "0000" + "0000" + "0000");

        Assert.Equal("OneTwo", Encoding.ASCII.GetString(MimeSmimeExtractor.TryReadEncapsulatedContent(signedData)!));
        Assert.Null(MimeSmimeExtractor.TryReadEncapsulatedContent(detached));
        Assert.Null(MimeSmimeExtractor.TryReadEncapsulatedContent(signedData.Take(48).ToArray()));
    }

    [Theory]
    // The wrapper around the content, and then the chunked string inside it, are shorter than what follows.
    [InlineData("A001" + "0403" + "4F6E65", false)]
    [InlineData("A007" + "2403" + "0403" + "4F6E65", false)]
    [InlineData("A005" + "0403" + "4F6E65", true)]
    [InlineData("A007" + "2405" + "0403" + "4F6E65", true)]
    public void EncapsulatedContentStaysInsideItsStatedLength(string content, bool valid) {
        byte[] signedData = FromHex("30800609" + "2A864886F70D010702" + "A0803080" + "020101" + "3100" +
            "30800609" + "2A864886F70D010701" + content + "0000" + "3100" + "0000" + "0000" + "0000");

        Assert.Equal(valid, MimeSmimeExtractor.TryReadEncapsulatedContent(signedData) != null);
    }

    [Fact]
    public void OpaqueSignedMessage_RejectsCodeSigningOnlyCertificate() {
        using X509Certificate2 certificate = CreateCertificate(
            "OfficeIMO Code-Signing-Only Signer",
            "1.3.6.1.5.5.7.3.3");
        byte[] content = Encoding.ASCII.GetBytes("Content-Type: text/plain\r\n\r\nNot an email signer");
        byte[] cms = OfficeSecurityProvider.Default.SignCmsEncapsulated(content, certificate);
        using EmailReadResult read = new EmailDocumentReader().ReadDocument(CreateOpaqueMessage(cms, "signed-data"));

        EmailSmimeVerificationResult result = read.Document.Security.Verify(
            OfficeSecurityProvider.Default,
            TrustSelfSigned());

        CmsSignerVerificationResult signer = Assert.Single(result.Cryptography!.Signers);
        Assert.Equal(SecurityValidationStatus.Invalid, signer.CertificateValidation.ChainStatus);
        Assert.Contains(signer.Findings, finding => finding.Code == "CertificateEnhancedKeyUsageInvalid");
    }

    [Fact]
    public void EnvelopedMessage_DecryptsAndProjectsMimeContent() {
        using X509Certificate2 recipient = CreateCertificate("OfficeIMO S-MIME Recipient");
        byte[] content = Encoding.ASCII.GetBytes(
            "Content-Type: text/plain; charset=utf-8\r\n\r\nConfidential message body");
        byte[] cms = OfficeSecurityProvider.Default.EncryptCms(content, new[] { recipient });
        using EmailReadResult read = new EmailDocumentReader().ReadDocument(CreateOpaqueMessage(cms, "enveloped-data"));

        EmailSmimeDecryptionResult result = read.Document.Security.Decrypt(
            recipient,
            OfficeSecurityProvider.Default);

        Assert.True(result.IsDecrypted);
        Assert.Equal(OfficeSecurityProvider.Default.Name, result.ProviderName);
        Assert.Equal(content, result.DecryptedMimeEntity);
        Assert.Equal("Confidential message body", result.DecryptedContent?.Body.Text);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("enveloped-data")]
    public void SignedThenEnvelopedMessage_DecryptsBeforeVerifyingWithOneExplicitProvider(
        string? innerSmimeType) {
        using X509Certificate2 signer = CreateCertificate("OfficeIMO nested S-MIME Signer");
        using X509Certificate2 recipient = CreateCertificate("OfficeIMO nested S-MIME Recipient");
        byte[] content = Encoding.ASCII.GetBytes(
            "Content-Type: text/plain; charset=utf-8\r\n\r\nNested confidential body");
        byte[] signedCms = OfficeSecurityProvider.Default.SignCmsEncapsulated(content, signer);
        byte[] signedMessage = CreateOpaqueMessage(signedCms, innerSmimeType);
        byte[] envelope = OfficeSecurityProvider.Default.EncryptCms(signedMessage, new[] { recipient });
        using EmailReadResult read = new EmailDocumentReader().ReadDocument(
            CreateOpaqueMessage(envelope, "enveloped-data"));

        EmailSmimeProcessingResult result = read.Document.Security.DecryptAndVerify(
            recipient,
            OfficeSecurityProvider.Default,
            verificationOptions: TrustSelfSigned());

        Assert.True(result.IsSuccessful);
        Assert.Equal(OfficeSecurityProvider.Default.Name, result.ProviderName);
        Assert.NotNull(result.Verification);
        Assert.True(result.Verification?.IsValid);
        Assert.Equal("Nested confidential body", result.Content?.Body.Text);
        Assert.Contains(result.Diagnostics, diagnostic =>
            diagnostic.Code == EmailDiagnosticCodes.SmimeDecryptThenVerify);
        Assert.NotNull(read.Document.RawSource);
    }

    [Fact]
    public void NestedEncryptedMessageIsRetainedWithoutInventingAVerificationStage() {
        using X509Certificate2 recipient = CreateCertificate("OfficeIMO nested encrypted recipient");
        byte[] content = Encoding.ASCII.GetBytes(
            "Content-Type: text/plain; charset=utf-8\r\n\r\nDoubly confidential body");
        byte[] innerEnvelope = OfficeSecurityProvider.Default.EncryptCms(content, new[] { recipient });
        byte[] innerMessage = CreateOpaqueMessage(innerEnvelope, "signed-data");
        byte[] outerEnvelope = OfficeSecurityProvider.Default.EncryptCms(innerMessage, new[] { recipient });
        using EmailReadResult read = new EmailDocumentReader().ReadDocument(
            CreateOpaqueMessage(outerEnvelope, "enveloped-data"));

        EmailSmimeProcessingResult result = read.Document.Security.DecryptAndVerify(recipient, OfficeSecurityProvider.Default);

        Assert.True(result.IsSuccessful);
        Assert.Null(result.Verification);
        Assert.Null(result.Verification);
        Assert.Equal(EmailProtectionKind.SmimeOpaque, result.Content?.Protection.Kind);
        Assert.Contains(result.Diagnostics, diagnostic =>
            diagnostic.Code == EmailDiagnosticCodes.SmimeInnerOpaqueNotSigned);
        Assert.DoesNotContain(result.Diagnostics, diagnostic =>
            diagnostic.Code == EmailDiagnosticCodes.SmimeDecryptThenVerify);
    }

    [Fact]
    public void EnvelopedMessage_ReportsWrongRecipientWithoutLosingThePayload() {
        using X509Certificate2 recipient = CreateCertificate("OfficeIMO S-MIME Recipient");
        using X509Certificate2 other = CreateCertificate("OfficeIMO Other Recipient");
        byte[] cms = OfficeSecurityProvider.Default.EncryptCms(
            Encoding.ASCII.GetBytes("Content-Type: text/plain\r\n\r\nSecret"),
            new[] { recipient });
        using EmailReadResult read = new EmailDocumentReader().ReadDocument(CreateOpaqueMessage(cms, "enveloped-data"));

        EmailSmimeDecryptionResult result = read.Document.Security.Decrypt(
            other,
            OfficeSecurityProvider.Default);

        Assert.False(result.IsDecrypted);
        Assert.Contains(result.Cryptography!.Findings, finding => finding.Code == "EnvelopeRecipientNotFound");
        Assert.NotNull(read.Document.RawSource);
    }

    [Theory]
    [InlineData(EmailSmimeSignatureMode.ClearSigned, EmailProtectionKind.SmimeClearSigned)]
    [InlineData(EmailSmimeSignatureMode.OpaqueSigned, EmailProtectionKind.SmimeOpaque)]
    public void Sign_CreatesVerifiableSmimeMessages(EmailSmimeSignatureMode mode, EmailProtectionKind expectedKind) {
        using X509Certificate2 signer = CreateCertificate("OfficeIMO outbound S-MIME signer");
        EmailDocument source = CreateOutboundDocument("Signed body");

        EmailSmimeCreationResult created = source.Security.Sign(
            signer,
            OfficeSecurityProvider.Default,
            mode);
        using EmailReadResult read = new EmailDocumentReader().ReadDocument(created.Message);
        EmailSmimeVerificationResult verified = read.Document.Security.Verify(
            OfficeSecurityProvider.Default,
            TrustSelfSigned());

        Assert.Equal(expectedKind, created.ProtectionKind);
        Assert.Equal(expectedKind, read.Document.Protection.Kind);
        Assert.True(verified.IsValid);
        Assert.Equal("Signed body", verified.SignedContent?.Body.Text);
        Assert.Contains("Subject: Protected outbound", Encoding.ASCII.GetString(created.Message), StringComparison.Ordinal);
    }

    [Fact]
    public void Encrypt_CreatesDecryptableSmimeMessage() {
        using X509Certificate2 recipient = CreateCertificate("OfficeIMO outbound S-MIME recipient");
        EmailDocument source = CreateOutboundDocument("Encrypted outbound body");

        EmailSmimeCreationResult created = source.Security.Encrypt(
            new[] { recipient },
            OfficeSecurityProvider.Default);
        using EmailReadResult read = new EmailDocumentReader().ReadDocument(created.Message);
        EmailSmimeDecryptionResult decrypted = read.Document.Security.Decrypt(
            recipient,
            OfficeSecurityProvider.Default);

        Assert.True(decrypted.IsDecrypted);
        Assert.Equal("Encrypted outbound body", decrypted.DecryptedContent?.Body.Text);
    }

    [Fact]
    public void SignAndEncrypt_DecryptsToASeparatelyVerifiableSignedEntity() {
        using X509Certificate2 signer = CreateCertificate("OfficeIMO sign-then-encrypt signer");
        using X509Certificate2 recipient = CreateCertificate("OfficeIMO sign-then-encrypt recipient");
        EmailDocument source = CreateOutboundDocument("Layered protection");

        EmailSmimeCreationResult created = source.Security.SignAndEncrypt(
            signer,
            new[] { recipient },
            OfficeSecurityProvider.Default);
        using EmailReadResult outer = new EmailDocumentReader().ReadDocument(created.Message);
        EmailSmimeDecryptionResult decrypted = outer.Document.Security.Decrypt(
            recipient,
            OfficeSecurityProvider.Default);
        EmailSmimeVerificationResult verified = decrypted.DecryptedContent!.Security.Verify(
            OfficeSecurityProvider.Default,
            TrustSelfSigned());

        Assert.True(decrypted.IsDecrypted);
        Assert.Equal(EmailProtectionKind.SmimeClearSigned, decrypted.DecryptedContent?.Protection.Kind);
        Assert.True(verified.IsValid);
        Assert.Equal("Layered protection", verified.SignedContent?.Body.Text);
    }

    [Fact]
    public void Sign_EnforcesTheEmailOutputLimitAfterMimeProtectionExpansion() {
        using X509Certificate2 signer = CreateCertificate("OfficeIMO bounded outbound signer");
        EmailDocument source = CreateOutboundDocument("bounded");

        Assert.Throws<OfficeLimitExceededException>(() => source.Security.Sign(
            signer,
            OfficeSecurityProvider.Default,
            saveOptions: new EmailSaveOptions { MaxOutputBytes = 100 }));
    }

    [Fact]
    public void Encrypt_BoundsRecipientEnumerationBeforeCallingTheProvider() {
        using X509Certificate2 recipient = CreateCertificate("OfficeIMO bounded recipient enumeration");
        EmailDocument source = CreateOutboundDocument("bounded recipients");
        int enumerated = 0;

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => source.Security.Encrypt(
            EnumerateRecipients(recipient, () => enumerated++),
            OfficeSecurityProvider.Default,
            new CmsEnvelopeOptions { MaxRecipients = 1 }));

        Assert.Equal(nameof(CmsEnvelopeOptions.MaxRecipients), exception.LimitName);
        Assert.Equal(2, enumerated);
    }

    private static IEnumerable<X509Certificate2> EnumerateRecipients(X509Certificate2 certificate, Action onItem) {
        while (true) {
            onItem();
            yield return certificate;
        }
    }

    internal static byte[] CreateClearSignedMessage(byte[] signedEntity, byte[] signature) {
        byte[] prefix = Encoding.ASCII.GetBytes(
            "From: sender@example.test\r\n" +
            "To: recipient@example.test\r\n" +
            "Subject: Clear signed\r\n" +
            "MIME-Version: 1.0\r\n");
        return Combine(prefix, CreateClearSignedMimeEntity(signedEntity, signature));
    }

    private static EmailDocument CreateOutboundDocument(string body) {
        var document = EmailDocument.Create()
            .Subject("Protected outbound")
            .From(new EmailAddress("sender@example.test"))
            .Date(new DateTimeOffset(2026, 8, 19, 10, 0, 0, TimeSpan.Zero))
            .MessageId("officeimo-smime@example.test");
        document.AddRecipient(new EmailRecipient(EmailRecipientKind.To, new EmailAddress("recipient@example.test")));
        document.Body.Text = body;
        return document;
    }

    private static byte[] CreateClearSignedMimeEntity(byte[] signedEntity, byte[] signature) {
        byte[] prefix = Encoding.ASCII.GetBytes(
            "Content-Type: multipart/signed; protocol=\"application/pkcs7-signature\"; micalg=sha-256; boundary=\"officeimo-sig\"\r\n\r\n" +
            "--officeimo-sig\r\n");
        byte[] separator = Encoding.ASCII.GetBytes(
            "\r\n--officeimo-sig\r\n" +
            "Content-Type: application/pkcs7-signature; name=smime.p7s\r\n" +
            "Content-Transfer-Encoding: base64\r\n" +
            "Content-Disposition: attachment; filename=smime.p7s\r\n\r\n" +
            Convert.ToBase64String(signature) + "\r\n" +
            "--officeimo-sig--\r\n");
        return Combine(prefix, signedEntity, separator);
    }

    private static byte[] CreateOpaqueMessage(byte[] cms, string? smimeType) => Encoding.ASCII.GetBytes(
        "From: sender@example.test\r\n" +
        "To: recipient@example.test\r\n" +
        "Subject: Opaque S-MIME\r\n" +
        "MIME-Version: 1.0\r\n" +
        "Content-Type: application/pkcs7-mime" +
        (smimeType == null ? string.Empty : "; smime-type=" + smimeType) +
        "; name=smime.p7m\r\n" +
        "Content-Transfer-Encoding: base64\r\n" +
        "Content-Disposition: attachment; filename=smime.p7m\r\n\r\n" +
        Convert.ToBase64String(cms) + "\r\n");

    private static byte[] Combine(params byte[][] values) {
        var result = new byte[values.Sum(static value => value.Length)];
        int offset = 0;
        foreach (byte[] value in values) {
            Buffer.BlockCopy(value, 0, result, offset, value.Length);
            offset += value.Length;
        }
        return result;
    }

    internal static CmsVerificationOptions TrustSelfSigned() {
        var options = new CmsVerificationOptions();
        options.CertificateValidation.ChainEvaluator = static (_, _) => true;
        return options;
    }

    private static byte[] FromHex(string value) =>
        Enumerable.Range(0, value.Length / 2).Select(index => Convert.ToByte(value.Substring(index * 2, 2), 16)).ToArray();

    internal static X509Certificate2 CreateCertificate(
        string commonName,
        string enhancedKeyUsageOid = "1.3.6.1.5.5.7.3.4") {
        using RSA rsa = RSA.Create(2048);
        var request = new CertificateRequest(
            "CN=" + commonName,
            rsa,
            HashAlgorithmName.SHA256,
            RSASignaturePadding.Pkcs1);
        request.CertificateExtensions.Add(new X509KeyUsageExtension(
            X509KeyUsageFlags.DigitalSignature | X509KeyUsageFlags.KeyEncipherment,
            critical: true));
        request.CertificateExtensions.Add(new X509EnhancedKeyUsageExtension(
            new OidCollection {
                new Oid(enhancedKeyUsageOid)
            },
            critical: false));
        request.CertificateExtensions.Add(new X509SubjectKeyIdentifierExtension(request.PublicKey, critical: false));
        return request.CreateSelfSigned(DateTimeOffset.UtcNow.AddMinutes(-5), DateTimeOffset.UtcNow.AddDays(1));
    }
}
