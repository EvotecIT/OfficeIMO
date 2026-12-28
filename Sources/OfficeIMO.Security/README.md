# OfficeIMO.Security

`OfficeIMO.Security` is the optional cryptographic provider for OfficeIMO. It owns bounded CMS/PKCS#7, S/MIME,
RFC 3161, X.509, XML Digital Signature, and enveloped-data operations. Word, PDF, Email, and the other format
packages do not depend on this package: applications that use cryptographic features install it explicitly and pass
its strongly typed provider to the format API.

```powershell
dotnet add package OfficeIMO.Security
```

The dependency-free `IOfficeSecurityProvider` contract and result models ship in the common `OfficeIMO.Core`
foundation under the `OfficeIMO.Security` namespace. The concrete `OfficeSecurityProvider` implementation lives in
this package. This keeps normal document creation, reading, conversion, signature inspection, and safe mutation
policies free of Bouncy Castle and XML DSig dependencies while avoiding reflection, dynamic plug-in discovery, or a
new package for every format.

```csharp
using OfficeIMO.Security;

IOfficeSecurityProvider security = OfficeSecurityProvider.Default;
```

Applications remain responsible for key custody, certificate and recipient selection, and trust policy. The provider
does not silently discover keys or enable network revocation.

## Use with format packages

The [security capability matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.security-capabilities.md) shows what each format package does on its own and what needs this provider.

Pass the same provider to the format API that owns the document structure:

```csharp
using OfficeIMO.Security;
using OfficeIMO.Word;

IOfficeSecurityProvider security = OfficeSecurityProvider.Default;
WordDocument.SignPackage("report.docx", security, signingCertificate);

OfficePackageSignatureValidationReport validation = WordDocument.ValidateSignatures("report.docx", security);
```

`OfficeIMO.Pdf` accepts it through `PdfCmsExternalSigner` and
`PdfCmsSignatureCryptographyProvider`. `OfficeIMO.Email` accepts it through `EmailDocument.Security.Verify` and
`EmailDocument.Security.Decrypt`. Structural signature inspection and fail-safe mutation policies do not require this package.

## Verify Content Credentials

`OfficeC2paVerifier` checks C2PA Content Credentials in pictures (including HEIC and AVIF), MP4, MOV and M4A files, PDF files and ZIP packages in process and offline:

```csharp
using OfficeIMO.Provenance;
using OfficeIMO.Security;

OfficeProvenanceVerificationResult result = new OfficeC2paVerifier().Verify("photo.jpg",
    new OfficeProvenanceVerificationOptions { TrustAnchorsPath = "anchors.pem" });

Console.WriteLine(result.Status);
foreach (string finding in result.Findings) {
    Console.WriteLine(finding);
}
```

It compares the content with what was signed, and checks the signature, the certificate, the timestamp and the
credentials of earlier versions. `Invalid` means something was changed, or the certificate was not usable for signing,
for example because it was revoked or had expired; the findings name the reason. `Untrusted` means everything matches
but no trust anchor you supplied covers the signer, or the timestamp an expired certificate depends on. It is the best
result without `TrustAnchorsPath` or `AllowedListPath`.
Anything the verifier does not support is `Indeterminate`, never `Valid`. The
[provenance support matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.provenance-support-matrix.md#what-the-built-in-verifier-checks)
lists every check.

## Sign with Content Credentials

`OfficeC2paSigner` adds a C2PA Content Credential to pictures (including TIFF, HEIC and AVIF), MP4, MOV and M4A files,
and packages such as DOCX, XLSX and EPUB:

```csharp
using System.Security.Cryptography.X509Certificates;
using OfficeIMO.Provenance;
using OfficeIMO.Security;

X509Certificate2 certificate = LoadSigningCertificate(); // From a certificate store, a smart card or a file.
var claim = new OfficeProvenanceClaim("Contoso Editor/2.0", new[] {
    new OfficeProvenanceAction(OfficeProvenanceActionKind.Opened),
    new OfficeProvenanceAction(OfficeProvenanceActionKind.Resized)
});

OfficeProvenanceSigningResult signed = new OfficeC2paSigner(certificate).Sign(
    new OfficeProvenanceSigningRequest("resized.jpg", "signed.jpg", claim, parentPath: "original.jpg"));

Console.WriteLine(signed.Status);
```

The credential of the parent file stays in the new one, with the result of checking it. For a file without a parent, leave
`parentPath` out and begin with `OfficeProvenanceActionKind.Created` and a source type. The key only signs a hash, so it can
stay in a smart card or hardware module; pass `privateKey` when the certificate itself gives no access to it. Pass an
`Rfc3161TimestampClient` to add a timestamp, which keeps the credential valid after the certificate expires. Without one,
nothing uses the network. The certificate must be allowed for digital signatures
and needs a key purpose that C2PA accepts, such as document signing or email protection. Programs that check the file trust
it only if their trust list covers the authority that issued it.

The same signer is available as `officeimo provenance sign` in OfficeIMO.Tool and `Add-OfficeDocumentProvenance` in PSWriteOffice.

## CMS signing and verification

The provider is also usable directly when no format adapter is involved:

```csharp
byte[] signature = security.SignCmsDetached(content, signingCertificate);
CmsVerificationResult result = security.VerifyCmsDetached(signature, content);

foreach (CmsSignerVerificationResult signer in result.Signers) {
    Console.WriteLine($"{signer.Subject}: {signer.SignatureStatus}, {signer.CertificateValidation.ChainStatus}");
}
```

`SignCmsEncapsulated` creates a CMS message that contains the content. Signing uses platform `RSA` or `ECDsa` handles, including CNG and hardware-backed keys, and does not export private keys. `CmsSigningOptions.UsePadesBaseline` creates detached baseline CMS with a SHA-256 signing-certificate-v2 binding and omits CMS signing-time. Verification supports RSA and ECDSA
signers and keeps mathematical signature, message digest, certificate trust, revocation, and timestamp outcomes
separate. `CreateCmsVerificationSession(...)` shares operation-wide timestamp limits across related CMS containers.

## Certificate trust validation

Use the provider when an application needs the same certificate-chain, revocation, and usage-policy result without
first parsing CMS. Additional certificates are chain-building candidates, not trusted merely because a caller
supplied them.

```csharp
using System.Security.Cryptography.X509Certificates;
using OfficeIMO.Security;

var options = new CertificateValidationOptions {
    RevocationMode = X509RevocationMode.NoCheck,
    DisableCertificateDownloads = true
};

CertificateTrustValidationResult trust = security.ValidateCertificate(
    signingCertificate,
    additionalCertificates: new[] { intermediateCertificate },
    options: options,
    purpose: CertificateValidationPurpose.DocumentSigning);

Console.WriteLine($"Chain: {trust.Validation.ChainStatus}");
Console.WriteLine($"Revocation: {trust.Validation.RevocationStatus}");
```

The secure default disables certificate downloads and uses `X509RevocationMode.NoCheck`. Set an explicit verification
time, revocation mode, download policy, or chain evaluator when the application owns a different trust policy. Usage
and enhanced-key-usage checks remain active even when platform chain building is disabled.

## EnvelopedData and timestamps

```csharp
byte[] envelope = security.EncryptCms(content, new[] { recipientCertificate });
CmsDecryptionResult decrypted = security.DecryptCms(envelope, recipientWithPrivateKey);
```

Recipient selection is exact and caller-owned. On .NET 8 and later, RSA PKCS#1/OAEP recipients
with AES-128/192/256-CBC content use the supplied platform RSA handle without exporting private
parameters or searching certificate stores. Platform OAEP profiles require SHA-1, SHA-256,
SHA-384, or SHA-512 with the same MGF1 digest and an empty label. This supports keys that permit decryption while
prohibiting export. Keychain identity selection, authorization prompts, and retained access belong
to the application. Other envelope profiles and older target frameworks use the Bouncy Castle
adapter and require an exportable RSA key; unavailable export produces
`EnvelopePrivateKeyNotExportable`. Plaintext size is bounded before platform decryption where the
ciphertext length establishes it, then checked exactly before returning content.

`VerifyTimestamp(...)` validates RFC 3161 signatures, TSA certificate profiles, message imprints, caller trust policy,
and revocation as a separate operation. TSA chain validation defaults to the token generation time unless the caller
supplies another verification time.

`Rfc3161TimestampClient` requests timestamps through a supplied transport callback:

```csharp
var tsa = new Rfc3161TimestampClient(timestampTransport, tsaTrustPolicy);
var signingOptions = new CmsSigningOptions {
    UsePadesBaseline = true,
    SignatureTimestampProvider = tsa.GetTimestamp
};
```

`timestampTransport` receives DER request bytes and a cancellation token and
returns the DER response bytes. POST with `application/timestamp-query` and
accept `application/timestamp-reply`. Configure the HTTP client's timeout and
enforce a response-size limit before buffering data. The timestamp client rechecks its response limit and validates
the nonce, message imprint, TSA signature, certificate profile and trust policy.

.NET Framework has no switch that stops Windows from downloading missing issuer certificates. The timestamp client, and the
check that follows VBA signing, allow these downloads there by default, so signing works as on .NET 10. Set
`DisableCertificateDownloads = true` explicitly to refuse them; the timestamp client then throws `CryptographicException` there.
Verifying a file that is already signed never downloads by default: on .NET Framework its certificate chain stays
`Indeterminate` until you set `DisableCertificateDownloads = false`.

Use `Rfc3161TimestampClient.CreateWithFailover(new[] { primaryTsa, backupTsa }, tsaTrustPolicy)`
with ordered transports. Connection, I/O and timeout failures advance to the next transport.
On .NET 10, HTTP 408, 429, 500, 502, 503 and 504 also advance to the next transport.
The client stops on authorization errors, response validation failure or caller cancellation.

## Revocation data retrieval

`CertificateRevocationFetcher` implements `ICertificateRevocationFetcher`. It reads a certificate's OCSP responder and
CRL distribution point locations, asks the OCSP responder first and falls back to the CRL:

```csharp
using var fetcher = new CertificateRevocationFetcher(new CertificateRevocationFetcherOptions {
    Timeout = TimeSpan.FromSeconds(10),
    MaxResponseBytes = 16 * 1024 * 1024
});
CertificateRevocationEvidence evidence = await fetcher.FetchAsync(certificate, issuer, cancellationToken);
```

Only http and https locations are used. Responses are cached by the instance until their `nextUpdate` (five
minutes when they have none; failures for one minute). Loopback, private, link-local and other non-public addresses
are refused unless `AllowPrivateNetworkAddresses` is set for an internal PKI; while they are refused, connections go
directly to the server without a proxy. On .NET 8 and later every resolved address is checked when the connection is
made. Older frameworks check the resolved addresses before each request, send http requests to the checked address
and rely on certificate validation to bind https connections to the host name. The returned responses are untrusted input: validators check
their signatures, issuers and freshness. `OfficeIMO.Pdf` uses the fetcher for PAdES B-LT enrichment and for its
online revocation policies.

## XML Digital Signatures

`CreateXmlSignature(...)`, `VerifyXmlSignature(...)`, and `CanonicalizeXml(...)` expose a closed, bounded XML DSig
algorithm set for format-owned signing workflows. RSA/SHA signature methods, SHA digests, canonicalization, and
enveloped-signature transforms are intersected with immutable provider support; caller allowlists can narrow that set
but cannot register or enable another implementation. External references and unsupported transforms are rejected.
Document packages remain responsible for package relationships, content types, signed-part selection, and mutation
safety.

## Raw public-key signatures

`OfficeSecurityProvider` also implements `IOfficePublicKeySignatureVerifier`: RSASSA-PKCS1-v1_5 with SHA-256 or SHA-1
over DER SubjectPublicKeyInfo or PKCS #1 RSA keys, and Ed25519 (RFC 8032) over raw 32-byte keys. `OfficeIMO.Email`
uses it for DKIM and ARC. Malformed keys and signatures are reported as typed statuses rather than exceptions, and RSA
keys above 16384 bits are refused.

## OpenPGP

`OfficeSecurityProvider` implements `IOfficeOpenPgpProvider` over BouncyCastle: detached and cleartext signature
verification and message decryption with integrity checks, using only the keys in the caller's
`OfficeOpenPgpKeySet`. It covers version 4 (RFC 4880) keys and signatures; RFC 9580 version 6 packets and AEAD
encrypted data are reported as unsupported. `OfficeIMO.Email` uses it for PGP/MIME.

## NativeAOT and trimming

Ordinary OfficeIMO applications do not carry this package unless they opt in. The repository publishes a separate
`OfficeIMO.Security.AotSmoke` executable that signs and verifies both CMS and XML DSig from NativeAOT. The provider
roots only its accepted XML DSig algorithms to satisfy `SignedXml`'s name-based algorithm resolution; consumers do
not need linker descriptors or reflection-based registration.

## Dependency footprint

- **External:** `BouncyCastle.Cryptography` 2.x and `System.Security.Cryptography.Xml`.
- **OfficeIMO:** the zero-dependency `OfficeIMO.Core` foundation for provider contracts and result models.
- **Not included transitively by:** `OfficeIMO.Word`, `OfficeIMO.Pdf`, `OfficeIMO.Email`, or other format packages.

`IOfficeSecurityProvider` and its result constructors are public in the dependency-free contract assembly, so an
application can supply a policy-specific provider or test double without referencing this concrete implementation.
