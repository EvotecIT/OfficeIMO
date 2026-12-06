namespace OfficeIMO.Pdf;

/// <summary>Password encryption and digital-signature operations for one PDF document.</summary>
public sealed class PdfDocumentSecurity {
    private readonly PdfDocument _document;

    internal PdfDocumentSecurity(PdfDocument document) => _document = document;

    /// <summary>Encrypts an unencrypted PDF and returns the rewritten document with preservation proof.</summary>
    public PdfSecurityMutationResult Encrypt(PdfStandardEncryptionOptions encryption) => _document.Encrypt(encryption);

    /// <summary>Attempts to encrypt an unencrypted PDF through the shared mutation planner.</summary>
    internal PdfOperationResult<PdfSecurityMutationResult> EncryptResult(PdfStandardEncryptionOptions encryption) => _document.EncryptResult(encryption);

    /// <summary>
    /// Encrypts an unencrypted PDF for certificate recipients (public-key security, AES-256) and returns the rewritten
    /// document with preservation proof. Recipients open it with <see cref="PdfLoadOptions.PublicKeyDecryption"/>.
    /// </summary>
    public PdfSecurityMutationResult EncryptForRecipients(PdfPublicKeyEncryptionOptions encryption) =>
        _document.Encrypt(PdfStandardEncryptionOptions.ForPublicKey(encryption));

    /// <summary>Encrypts this PDF for certificate recipients with cancellation through rewriting and preservation readback.</summary>
    public PdfSecurityMutationResult EncryptForRecipients(PdfPublicKeyEncryptionOptions encryption, System.Threading.CancellationToken cancellationToken) =>
        _document.Encrypt(PdfStandardEncryptionOptions.ForPublicKey(encryption), cancellationToken);

    /// <summary>Removes Standard password security using the current owner password.</summary>
    public PdfSecurityMutationResult Decrypt(string ownerPassword) => _document.Decrypt(ownerPassword);

    /// <summary>Attempts to remove Standard password security using the current owner password.</summary>
    internal PdfOperationResult<PdfSecurityMutationResult> DecryptResult(string ownerPassword) => _document.DecryptResult(ownerPassword);

    /// <summary>Replaces Standard password security using the current owner password.</summary>
    public PdfSecurityMutationResult Reencrypt(string currentOwnerPassword, PdfStandardEncryptionOptions newEncryption) =>
        _document.Reencrypt(currentOwnerPassword, newEncryption);

    /// <summary>Attempts to replace Standard password security using the current owner password.</summary>
    internal PdfOperationResult<PdfSecurityMutationResult> ReencryptResult(string currentOwnerPassword, PdfStandardEncryptionOptions newEncryption) =>
        _document.ReencryptResult(currentOwnerPassword, newEncryption);

    /// <summary>Encrypts this PDF with cancellation through planning, serialization and preservation readback.</summary>
    public PdfSecurityMutationResult Encrypt(PdfStandardEncryptionOptions encryption, System.Threading.CancellationToken cancellationToken) =>
        _document.Encrypt(encryption, cancellationToken);

    /// <summary>Attempts encryption while propagating requested cancellation and retaining the source unchanged.</summary>
    internal PdfOperationResult<PdfSecurityMutationResult> EncryptResult(PdfStandardEncryptionOptions encryption, System.Threading.CancellationToken cancellationToken) =>
        _document.EncryptResult(encryption, cancellationToken);

    /// <summary>Removes Standard password security with cancellation through rewriting and preservation readback.</summary>
    public PdfSecurityMutationResult Decrypt(string ownerPassword, System.Threading.CancellationToken cancellationToken) =>
        _document.Decrypt(ownerPassword, cancellationToken);

    /// <summary>Attempts decryption while propagating requested cancellation and retaining the source unchanged.</summary>
    internal PdfOperationResult<PdfSecurityMutationResult> DecryptResult(string ownerPassword, System.Threading.CancellationToken cancellationToken) =>
        _document.DecryptResult(ownerPassword, cancellationToken);

    /// <summary>Replaces Standard password security with cancellation through rewriting and preservation readback.</summary>
    public PdfSecurityMutationResult Reencrypt(string currentOwnerPassword, PdfStandardEncryptionOptions newEncryption,
        System.Threading.CancellationToken cancellationToken) =>
        _document.Reencrypt(currentOwnerPassword, newEncryption, cancellationToken);

    /// <summary>Attempts re-encryption while propagating requested cancellation and retaining the source unchanged.</summary>
    internal PdfOperationResult<PdfSecurityMutationResult> ReencryptResult(string currentOwnerPassword, PdfStandardEncryptionOptions newEncryption,
        System.Threading.CancellationToken cancellationToken) =>
        _document.ReencryptResult(currentOwnerPassword, newEncryption, cancellationToken);

    /// <summary>Validates signature structure, byte ranges, and object changes since readable signed revisions.</summary>
    public PdfSignatureValidationReport ValidateSignatures(PdfLoadOptions? options = null) => _document.ValidateSignatures(options);

    /// <summary>Validates signatures and revision changes with caller-provided CMS, trust, timestamp, and revocation policy.</summary>
    public PdfSignatureValidationReport ValidateSignatures(IPdfSignatureCryptographyProvider cryptographyProvider, PdfLoadOptions? options = null) =>
        _document.ValidateSignatures(cryptographyProvider, options);

    /// <summary>Prepares a placeholder and byte ranges for an externally produced signature.</summary>
    public PdfExternalSignaturePreparation PrepareExternalSignature(PdfExternalSignatureOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        return _document.PrepareExternalSignature(options);
    }

    /// <summary>Attempts to prepare an external signature through document preflight.</summary>
    internal PdfOperationResult<PdfExternalSignaturePreparation> PrepareExternalSignatureResult(PdfExternalSignatureOptions? signatureOptions = null, PdfLoadOptions? options = null) =>
        _document.PrepareExternalSignatureResult(signatureOptions, options);

    /// <summary>Completes the most recently prepared external signature with encoded CMS bytes.</summary>
    public PdfDocument CompleteExternalSignature(byte[] signatureContents) => _document.CompleteExternalSignature(signatureContents);

    /// <summary>Prepares, delegates signing, and completes an external signature in one operation.</summary>
    public PdfExternalSignatureCompletion SignExternal(IPdfExternalSigner signer, PdfExternalSignatureOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        return _document.SignExternal(signer, options);
    }

    /// <summary>
    /// Creates an explicit full-rewrite derivative with invalidated PDF signature fields and revisions removed.
    /// Encrypted sources require owner authorization and the returned derivative is unencrypted.
    /// </summary>
    public PdfUnsignedDerivativeResult CreateUnsignedDerivative(System.Threading.CancellationToken cancellationToken = default) =>
        _document.CreateUnsignedDerivative(cancellationToken);
}
