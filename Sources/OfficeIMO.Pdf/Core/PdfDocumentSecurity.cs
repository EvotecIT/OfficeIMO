namespace OfficeIMO.Pdf;

/// <summary>Password encryption and digital-signature operations for one PDF document.</summary>
public sealed class PdfDocumentSecurity {
    private readonly PdfDocument _document;

    internal PdfDocumentSecurity(PdfDocument document) => _document = document;

    /// <summary>Encrypts this unencrypted PDF in place and returns the preservation proof.</summary>
    public PdfSecurityMutationResult Encrypt(PdfStandardEncryptionOptions encryption, CancellationToken cancellationToken = default) => _document.ApplyEdit(_document.Encrypt(encryption, cancellationToken), nameof(Encrypt), cancellationToken);

    /// <summary>Attempts to encrypt an unencrypted PDF through the shared mutation planner.</summary>
    internal PdfOperationResult<PdfSecurityMutationResult> EncryptResult(PdfStandardEncryptionOptions encryption) => _document.EncryptResult(encryption);

    /// <summary>
    /// Encrypts an unencrypted PDF for certificate recipients (public-key security, AES-256) and returns the rewritten
    /// document with preservation proof. Recipients open it with <see cref="PdfLoadOptions.PublicKeyDecryption"/>.
    /// </summary>
    public PdfSecurityMutationResult EncryptForRecipients(PdfPublicKeyEncryptionOptions encryption, CancellationToken cancellationToken = default) => _document.ApplyEdit(_document.Encrypt(PdfStandardEncryptionOptions.ForPublicKey(encryption), cancellationToken), nameof(EncryptForRecipients), cancellationToken);

    /// <summary>Removes Standard password security using the current owner password.</summary>
    public PdfSecurityMutationResult Decrypt(string ownerPassword, CancellationToken cancellationToken = default) => _document.ApplyEdit(_document.Decrypt(ownerPassword, cancellationToken), nameof(Decrypt), cancellationToken);

    /// <summary>Attempts to remove Standard password security using the current owner password.</summary>
    internal PdfOperationResult<PdfSecurityMutationResult> DecryptResult(string ownerPassword) => _document.DecryptResult(ownerPassword);

    /// <summary>Replaces Standard password security using the current owner password.</summary>
    public PdfSecurityMutationResult Reencrypt(string currentOwnerPassword, PdfStandardEncryptionOptions newEncryption, CancellationToken cancellationToken = default) => _document.ApplyEdit(_document.Reencrypt(currentOwnerPassword, newEncryption, cancellationToken), nameof(Reencrypt), cancellationToken);

    /// <summary>Attempts to replace Standard password security using the current owner password.</summary>
    internal PdfOperationResult<PdfSecurityMutationResult> ReencryptResult(string currentOwnerPassword, PdfStandardEncryptionOptions newEncryption) =>
        _document.ReencryptResult(currentOwnerPassword, newEncryption);

    /// <summary>Attempts encryption while propagating requested cancellation and retaining the source unchanged.</summary>
    internal PdfOperationResult<PdfSecurityMutationResult> EncryptResult(PdfStandardEncryptionOptions encryption, System.Threading.CancellationToken cancellationToken) =>
        _document.EncryptResult(encryption, cancellationToken);

    /// <summary>Attempts decryption while propagating requested cancellation and retaining the source unchanged.</summary>
    internal PdfOperationResult<PdfSecurityMutationResult> DecryptResult(string ownerPassword, System.Threading.CancellationToken cancellationToken) =>
        _document.DecryptResult(ownerPassword, cancellationToken);

    /// <summary>Attempts re-encryption while propagating requested cancellation and retaining the source unchanged.</summary>
    internal PdfOperationResult<PdfSecurityMutationResult> ReencryptResult(string currentOwnerPassword, PdfStandardEncryptionOptions newEncryption,
        System.Threading.CancellationToken cancellationToken) =>
        _document.ReencryptResult(currentOwnerPassword, newEncryption, cancellationToken);

    /// <summary>Validates signature structure, byte ranges, and object changes since readable signed revisions.</summary>
    public PdfSignatureValidationReport ValidateSignatures() => _document.ValidateSignatures(null);

    /// <summary>Validates signatures and revision changes with caller-provided CMS, trust, timestamp, and revocation policy.</summary>
    public PdfSignatureValidationReport ValidateSignatures(IPdfSignatureCryptographyProvider cryptographyProvider) =>
        _document.ValidateSignatures(cryptographyProvider, null);

    /// <summary>Adds a signature placeholder revision to this document and returns the byte ranges to sign externally.</summary>
    public PdfExternalSignaturePreparation PrepareExternalSignature(PdfExternalSignatureOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        PdfExternalSignaturePreparation preparation = _document.PrepareExternalSignature(options);
        _document.AdoptBytes(preparation.PreparedBytes, preparation.PreparedReadOptions, nameof(PrepareExternalSignature), cancellationToken);
        return preparation;
    }

    /// <summary>Attempts to prepare an external signature through document preflight.</summary>
    internal PdfOperationResult<PdfExternalSignaturePreparation> PrepareExternalSignatureResult(PdfExternalSignatureOptions? signatureOptions = null, PdfLoadOptions? options = null) =>
        _document.PrepareExternalSignatureResult(signatureOptions, options);

    /// <summary>Completes the signature that <see cref="PrepareExternalSignature"/> reserved in this document with encoded CMS or timestamp bytes.</summary>
    public void CompleteExternalSignature(byte[] signatureContents) => _document.Adopt(_document.CompleteExternalSignature(signatureContents));

    /// <summary>Prepares, delegates signing, and completes an external signature in one operation.</summary>
    public PdfExternalSignatureCompletion SignExternal(IPdfExternalSigner signer, PdfExternalSignatureOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        return _document.ApplyEdit(_document.SignExternal(signer, options), nameof(SignExternal), cancellationToken);
    }

    /// <summary>
    /// Creates an explicit full-rewrite derivative with invalidated PDF signature fields and revisions removed.
    /// Encrypted sources require owner authorization and the returned derivative is unencrypted.
    /// </summary>
    public PdfUnsignedDerivativeResult CreateUnsignedDerivative(System.Threading.CancellationToken cancellationToken = default) =>
        _document.CreateUnsignedDerivative(cancellationToken);

    /// <summary>
    /// Appends DER-encoded validation material for one signature as a DSS/VRI revision, without changing any existing PDF
    /// byte. Signature math and the signed-content digest must first validate through <paramref name="cryptographyProvider"/>.
    /// </summary>
    public PdfLongTermValidationEnrichmentResult EnrichLongTermValidation(PdfLongTermValidationEvidence evidence,
        IPdfSignatureCryptographyProvider cryptographyProvider, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        return _document.ApplyEdit(PdfLongTermValidationEnricher.Enrich(_document.GetBytesForOperation(cancellationToken), evidence,
            cryptographyProvider, _document.ReadOptions), nameof(EnrichLongTermValidation), cancellationToken);
    }

    /// <summary>
    /// Resolves more validation material through a caller-owned callback and appends it together with
    /// <paramref name="evidence"/>. Endpoint selection, HTTP transport, validation and freshness belong to the caller.
    /// Embedding evidence does not by itself establish a complete trusted PAdES B-LT validation path.
    /// </summary>
    public async Task<PdfLongTermValidationEnrichmentResult> EnrichLongTermValidationAsync(PdfLongTermValidationEvidence evidence,
        IPdfSignatureCryptographyProvider cryptographyProvider,
        Func<PdfSignatureValidationResult, CancellationToken, Task<PdfLongTermValidationEvidence>> fetchEvidence,
        CancellationToken cancellationToken = default) {
        Guard.NotNull(fetchEvidence, nameof(fetchEvidence));
        PdfLongTermValidationEnrichmentResult result = await PdfLongTermValidationEnricher.EnrichAsync(
            _document.GetBytesForOperation(cancellationToken), evidence, cryptographyProvider, fetchEvidence,
            _document.ReadOptions, cancellationToken).ConfigureAwait(false);
        return _document.ApplyEdit(result, nameof(EnrichLongTermValidationAsync), cancellationToken);
    }

    /// <summary>
    /// Fetches OCSP responses or CRLs for the signer and signature time-stamp authority paths of one signature and
    /// appends them, with the certificates of those paths, as a DSS/VRI revision for PAdES B-LT. Pass a document
    /// time-stamp's object number to gather data for its authority before adding the next time-stamp. Validating the
    /// result reports the level actually reached; fetch problems are in
    /// <see cref="PdfLongTermValidationEnrichmentResult.FetchFindings"/>.
    /// </summary>
    public async Task<PdfLongTermValidationEnrichmentResult> FetchAndEnrichLongTermValidationAsync(int signatureObjectNumber,
        PdfCmsSignatureCryptographyProvider cryptographyProvider, OfficeIMO.Security.ICertificateRevocationFetcher fetcher,
        CancellationToken cancellationToken = default) {
        PdfLongTermValidationEnrichmentResult result = await PdfLongTermValidationEnricher.FetchAndEnrichAsync(
            _document.GetBytesForOperation(cancellationToken), signatureObjectNumber, cryptographyProvider, fetcher,
            _document.ReadOptions, cancellationToken).ConfigureAwait(false);
        return _document.ApplyEdit(result, nameof(FetchAndEnrichLongTermValidationAsync), cancellationToken);
    }
}
