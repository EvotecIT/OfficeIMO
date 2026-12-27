---
title: "Read Untrusted Email Safely and Verify Conversions"
description: "Set input limits for untrusted email, read structured diagnostics, compare two messages semantically, and handle signed or encrypted messages."
meta.seo_title: "Safely parse and verify email migrations in .NET"
order: 40
packages:
  - OfficeIMO.Email
cmdlets:
  - Open-OfficeEmail
  - New-OfficeEmailLoadOptions
limits: "Signed or encrypted messages can be saved unchanged in their source format; editing them or converting them to another format is blocked by default."
search_terms:
  - email limits
  - untrusted email
  - compare emails
  - s/mime
  - email migration check
related:
  - /docs/email/mailbox-stores/
verified: 2026-12-27
---

Treat saved email as untrusted input. `EmailLoadOptions` sets limits before decoded content is kept, and every read returns structured diagnostics for malformed input, exceeded limits, and conversions that would lose data.

## Set input limits and read diagnostics

Reader options cover source and header sizes, MIME part count and depth, attachment sizes, embedded-message depth, compound-file entries, MAPI property counts, and TNEF attributes. Set `IncludeAttachmentContent = false` when only metadata is needed.

### C#

```csharp
using OfficeIMO.Email;

var options = new EmailLoadOptions {
    MaxInputBytes = 64L * 1024 * 1024,
    MaxAttachmentBytes = 32L * 1024 * 1024,
    IncludeAttachmentContent = false,
    OnReport = report => {
        foreach (EmailDiagnostic diagnostic in ((EmailLoadReport)report).NativeDiagnostics) {
            Console.WriteLine($"{diagnostic.Severity}: {diagnostic.Code}: {diagnostic.Message}");
        }
    }
};

// Load keeps a message with damaged parts and reports them as errors. It throws when no message could be read.
using EmailDocument message = await EmailDocument.LoadAsync("message.msg", options);
Console.WriteLine(message.Subject);
```

### PowerShell

```powershell
$options = New-OfficeEmailLoadOptions -NoAttachmentContent -MaxInputBytes 64MB
$message = Open-OfficeEmail -Path .\message.msg -LoadOptions $options -ReportVariable report
$report.Diagnostics | Format-Table Severity, Code, Message
```

## Compare two messages

Semantic comparison works on a canonical projection of the message, not on serialized bytes, so an EML and an MSG of the same message can match. Difference reports contain paths and lengths, not message values.

### C#

```csharp
using OfficeIMO.Email;

EmailDocument source = EmailDocument.Load("original.msg");
EmailDocument destination = EmailDocument.Load("converted.eml");

EmailSemanticComparisonReport comparison = EmailSemanticComparer.Compare(source, destination);

if (!comparison.IsMatch) {
    foreach (EmailSemanticDifference difference in comparison.Differences) {
        Console.WriteLine($"{difference.Kind}: {difference.Path}");
    }
}
```

The default `Migration` profile ignores store identity and serialization details. `Strict` includes representation details, and `Deduplication` ignores synchronization and modification state. Pass a random digest key of at least 16 bytes in `EmailSemanticComparisonOptions` before saving fingerprints of private mail, so the HMAC-SHA-256 values cannot be correlated without that key.

## Signed and encrypted messages

The reader detects clear-signed and opaque S/MIME and signed or encrypted OpenPGP/MIME. An unchanged protected message can be saved in its source format from its original bytes. Editing it, or converting it to another format, is blocked by default because regenerating it would break the signature.

S/MIME signing, encryption, verification, and decryption need explicit certificate, trust, revocation, and recipient choices through a security provider you supply. Verification and decryption do not change the original document; processed content is returned separately.

OpenPGP messages can be verified and decrypted with keys you supply, but not signed or encrypted. DKIM and ARC signatures can be verified over the original bytes, with the public keys you look up in DNS; they cannot be created. The [known gaps](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.email-support-matrix.md#known-gaps) list what is missing or untested.

## Verify a store migration

Mailbox-to-PST conversion compares source and destination items and can write a manifest without message values. The report counts attempted, matched, and failed items, so a migration job can stop or quarantine exceptions instead of trusting a completed write. [Read and Convert PST, OST, and Mailbox Stores](/docs/email/mailbox-stores/) shows the code.
