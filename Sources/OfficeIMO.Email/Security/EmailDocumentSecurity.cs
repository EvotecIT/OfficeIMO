using System.Security.Cryptography.X509Certificates;
using OfficeIMO.Security;

namespace OfficeIMO.Email;

/// <summary>
/// Signing, encryption, decryption and signature checks for one message. The provider argument selects S/MIME or OpenPGP.
/// Only the supplied certificates and keys are used; no certificate store or keyring is read, except where the options allow it.
/// </summary>
public sealed class EmailDocumentSecurity {
    private readonly EmailDocument _document;

    internal EmailDocumentSecurity(EmailDocument document) => _document = document;

    /// <summary>Creates a clear-signed or opaque-signed S/MIME message from this one.</summary>
    /// <param name="signingCertificate">Certificate with its private key.</param>
    /// <param name="securityProvider">S/MIME engine.</param>
    /// <param name="mode">Whether readers without S/MIME support can still read the text.</param>
    /// <param name="options">Signature settings, or null for the defaults.</param>
    /// <param name="certificateChain">Issuing certificates to include.</param>
    /// <param name="saveOptions">How the message is written, or null for the defaults.</param>
    public EmailSmimeCreationResult Sign(X509Certificate2 signingCertificate, IOfficeSecurityProvider securityProvider,
        EmailSmimeSignatureMode mode = EmailSmimeSignatureMode.ClearSigned, CmsSigningOptions? options = null,
        IEnumerable<X509Certificate2>? certificateChain = null, EmailSaveOptions? saveOptions = null) =>
        EmailSmime.Sign(_document, signingCertificate, securityProvider, mode, options, certificateChain, saveOptions);

    /// <summary>Creates an encrypted S/MIME message from this one that each recipient can open.</summary>
    /// <param name="recipients">Recipient certificates.</param>
    /// <param name="securityProvider">S/MIME engine.</param>
    /// <param name="options">Encryption settings, or null for the defaults.</param>
    /// <param name="saveOptions">How the message is written, or null for the defaults.</param>
    public EmailSmimeCreationResult Encrypt(IEnumerable<X509Certificate2> recipients, IOfficeSecurityProvider securityProvider,
        CmsEnvelopeOptions? options = null, EmailSaveOptions? saveOptions = null) =>
        EmailSmime.Encrypt(_document, recipients, securityProvider, options, saveOptions);

    /// <summary>Signs this message and then encrypts the signed content for the recipients.</summary>
    /// <param name="signingCertificate">Certificate with its private key.</param>
    /// <param name="recipients">Recipient certificates.</param>
    /// <param name="securityProvider">S/MIME engine.</param>
    /// <param name="mode">Form of the inner signature.</param>
    /// <param name="signingOptions">Signature settings, or null for the defaults.</param>
    /// <param name="envelopeOptions">Encryption settings, or null for the defaults.</param>
    /// <param name="certificateChain">Issuing certificates to include.</param>
    /// <param name="saveOptions">How the message is written, or null for the defaults.</param>
    public EmailSmimeCreationResult SignAndEncrypt(X509Certificate2 signingCertificate, IEnumerable<X509Certificate2> recipients,
        IOfficeSecurityProvider securityProvider, EmailSmimeSignatureMode mode = EmailSmimeSignatureMode.ClearSigned,
        CmsSigningOptions? signingOptions = null, CmsEnvelopeOptions? envelopeOptions = null,
        IEnumerable<X509Certificate2>? certificateChain = null, EmailSaveOptions? saveOptions = null) =>
        EmailSmime.SignAndEncrypt(_document, signingCertificate, recipients, securityProvider, mode, signingOptions,
            envelopeOptions, certificateChain, saveOptions);

    /// <summary>Checks the signature of a clear-signed or opaque-signed S/MIME message.</summary>
    /// <param name="securityProvider">S/MIME engine.</param>
    /// <param name="options">Trust settings and limits, or null for the defaults.</param>
    /// <param name="loadOptions">How the signed content is read, or null for the defaults.</param>
    public EmailSmimeVerificationResult Verify(IOfficeSecurityProvider securityProvider, CmsVerificationOptions? options = null,
        EmailLoadOptions? loadOptions = null) =>
        EmailSmime.Verify(_document, securityProvider, options, loadOptions);

    /// <summary>
    /// Checks the signature of a PGP/MIME message over the exact bytes of its signed part, or of an inline cleartext-signed body.
    /// </summary>
    /// <param name="provider">OpenPGP engine.</param>
    /// <param name="keys">Public keys to check against.</param>
    /// <param name="options">Limits, or null for the defaults.</param>
    /// <param name="loadOptions">How the signed content is read, or null for the defaults.</param>
    public EmailPgpVerificationResult Verify(IOfficeOpenPgpProvider provider, OfficeOpenPgpKeySet keys,
        OfficeOpenPgpOptions? options = null, EmailLoadOptions? loadOptions = null) =>
        EmailPgp.Verify(_document, provider, keys, options, loadOptions);

    /// <summary>Decrypts an encrypted S/MIME message.</summary>
    /// <param name="recipientCertificate">A recipient certificate with its private key.</param>
    /// <param name="securityProvider">S/MIME engine.</param>
    /// <param name="options">Limits, or null for the defaults.</param>
    /// <param name="loadOptions">How the decrypted content is read, or null for the defaults.</param>
    public EmailSmimeDecryptionResult Decrypt(X509Certificate2 recipientCertificate, IOfficeSecurityProvider securityProvider,
        CmsEnvelopeOptions? options = null, EmailLoadOptions? loadOptions = null) =>
        EmailSmime.Decrypt(_document, recipientCertificate, securityProvider, options, loadOptions);

    /// <summary>
    /// Decrypts a PGP/MIME message or an inline armored one. A signature inside the decrypted content is checked as well.
    /// </summary>
    /// <param name="provider">OpenPGP engine.</param>
    /// <param name="keys">Secret keys to decrypt with, and public keys to check signatures against.</param>
    /// <param name="options">Limits, or null for the defaults.</param>
    /// <param name="loadOptions">How the decrypted content is read, or null for the defaults.</param>
    public EmailPgpDecryptionResult Decrypt(IOfficeOpenPgpProvider provider, OfficeOpenPgpKeySet keys,
        OfficeOpenPgpOptions? options = null, EmailLoadOptions? loadOptions = null) =>
        EmailPgp.Decrypt(_document, provider, keys, options, loadOptions);

    /// <summary>Decrypts an encrypted S/MIME message and then checks the signature found inside it.</summary>
    /// <param name="recipientCertificate">A recipient certificate with its private key.</param>
    /// <param name="securityProvider">S/MIME engine.</param>
    /// <param name="envelopeOptions">Decryption limits, or null for the defaults.</param>
    /// <param name="verificationOptions">Trust settings and limits, or null for the defaults.</param>
    /// <param name="loadOptions">How the content is read, or null for the defaults.</param>
    public EmailSmimeProcessingResult DecryptAndVerify(X509Certificate2 recipientCertificate, IOfficeSecurityProvider securityProvider,
        CmsEnvelopeOptions? envelopeOptions = null, CmsVerificationOptions? verificationOptions = null,
        EmailLoadOptions? loadOptions = null) =>
        EmailSmime.DecryptThenVerify(_document, recipientCertificate, securityProvider, envelopeOptions, verificationOptions, loadOptions);

    /// <summary>
    /// Checks the DKIM signatures over the original bytes of this message. Use <see cref="EmailDkim.VerifyAsync"/> when you
    /// have the bytes and need no message.
    /// </summary>
    /// <param name="keyResolver">Supplies the public keys from DNS.</param>
    /// <param name="signatureVerifier">Signature engine.</param>
    /// <param name="options">Limits, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the check.</param>
    /// <exception cref="InvalidOperationException">
    /// The original bytes aren't available: the message is not an EML loaded with <see cref="EmailLoadOptions.PreserveRawSource"/>,
    /// or it was changed after loading.
    /// </exception>
    public Task<EmailDkimVerificationResult> VerifyDkimAsync(IEmailDkimKeyResolver keyResolver,
        IOfficePublicKeySignatureVerifier signatureVerifier, EmailAuthenticationOptions? options = null,
        CancellationToken cancellationToken = default) =>
        EmailDkim.VerifyAsync(RequireOriginalBytes("DKIM"), keyResolver, signatureVerifier, options, cancellationToken);

    /// <summary>
    /// Checks the ARC chain over the original bytes of this message. Use <see cref="EmailArc.VerifyAsync"/> when you have the
    /// bytes and need no message.
    /// </summary>
    /// <param name="keyResolver">Supplies the public keys from DNS.</param>
    /// <param name="signatureVerifier">Signature engine.</param>
    /// <param name="options">Limits, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the check.</param>
    /// <exception cref="InvalidOperationException">
    /// The original bytes aren't available: the message is not an EML loaded with <see cref="EmailLoadOptions.PreserveRawSource"/>,
    /// or it was changed after loading.
    /// </exception>
    public Task<EmailArcVerificationResult> VerifyArcAsync(IEmailDkimKeyResolver keyResolver,
        IOfficePublicKeySignatureVerifier signatureVerifier, EmailAuthenticationOptions? options = null,
        CancellationToken cancellationToken = default) =>
        EmailArc.VerifyAsync(RequireOriginalBytes("ARC"), keyResolver, signatureVerifier, options, cancellationToken);

    /// <summary>
    /// The received bytes, or an exception. A result here would read like a message without a valid signature, which nobody checked.
    /// </summary>
    private byte[] RequireOriginalBytes(string check) {
        if (_document.Format != EmailFileFormat.Eml || _document.RawSource == null) {
            throw new InvalidOperationException(string.Concat("The ", check, " check needs the original bytes of an EML message, and this message doesn't have them. ",
                "Load it with PreserveRawSource set to true, or pass the bytes to ", check == "ARC" ? "EmailArc" : "EmailDkim", ".VerifyAsync."));
        }
        if (_document.RawSourceModelFingerprint != null &&
            !EmailDocumentStateFingerprint.Matches(_document, _document.RawSourceModelFingerprint)) {
            throw new InvalidOperationException(string.Concat("The ", check, " check needs the message as it was received, and this one was changed after loading. ",
                "Load it again, or pass the original bytes to ", check == "ARC" ? "EmailArc" : "EmailDkim", ".VerifyAsync."));
        }
        return _document.RawSource;
    }
}
