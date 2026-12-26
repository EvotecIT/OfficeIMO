# Security and protected content

This area covers encryption, signatures, Content Credentials and AI labels in the formats OfficeIMO reads and writes. The [security capabilities](../officeimo.security-capabilities.md), [protected-content table](../Compatibility/generated/protected-content.md) and [provenance support matrix](../officeimo.provenance-support-matrix.md) describe current behavior.

## Encrypted documents

- **Encrypted DOC files**: Open password-protected `.doc` files with their password. This needs files from independent programs, explicit password and resource limits, and no new dependency.
- **Older OpenDocument encryption**: Open ODF files with older encryption profiles, such as Blowfish, after checks with files from independent programs. Never lose content silently when it can't be decoded.
- **Password-protected OneNote sections**: Open encrypted OneNote sections once a verified description of the algorithm and key derivation exists; the published format gives none. Until then the reader refuses them and never substitutes older readable text.
- **Rewriting PDFs encrypted for recipients**: Save changes to a PDF opened with a recipient certificate and keep its original recipients, given the needed owner authorization.
- **Permissions per recipient**: Give each group of recipients its own permissions in PDF certificate encryption. Today all recipients share one set.
- **Encrypted PDFs in other readers**: Open PDFs that OfficeIMO encrypts for recipient certificates in an independent reader, such as pyHanko or PDFBox, and compare the content.

## Signatures

- **ODF and EPUB signatures from other programs**: Validate package signatures of ODF and EPUB files made by other programs, with an explicit trust policy, clear rules for edited files and tests with independent files.

## Content Credentials

- **Credentials in more places**: Verify credentials in HTML and text files, in pictures inside documents, and in PDFs with several stores.
- **Verification in the browser**: Verify credentials in the browser tool against trust anchors the visitor supplies. The verifier adds about 0.5 MB, so load it only for files that have a credential.
- **Compressed and part-by-part credentials**: Verify compressed manifests and files that are bound part by part.
- **Videos in fragments**: Verify and sign videos that are split into fragments, and verify HEIC, AVIF and MP4 credentials that were updated in a second place.
- **C2PA trust list**: Offer the official list of trusted signers and timestamp authorities, with a way to keep it current.
- **Credential summary everywhere**: Show the [credential summary](../officeimo.workflows-guide.md#inspect-and-remove-provenance) in command-line text and PowerShell, with claims kept apart from verification. Summarize credentials in SVG and text files too.
- **Complete credential history**: Show earlier credentials and source files as a timeline of who did what with which tool, including stored thumbnails. Limit depth, detect loops and keep untrusted names as plain text.
- **Declared watermarks**: List soft bindings and watermark entries in a credential with their stated method, and tell users that removing a record doesn't remove a watermark. Detection needs a separate, licensed and measured provider.
- **Credentials stored elsewhere**: Fetch a referenced external credential in .NET and the command line only when asked, with host, size, redirect and time limits. The browser tool stays offline and only shows the reference.
- **Credentials that survive changes**: Offer signing in Studio, so a converted, edited or redacted file keeps the credential of its source and gets a new one signed with the user's certificate. Add a timestamp server to the PowerShell command.
- **Signed PDFs**: Add Content Credentials to PDF files as an attachment in an incremental update, and check the result with independent readers.
- **More credential producers**: Extend the [credential checks](../../Build/ProvenanceInterop/README.md) to current versions of producing programs and signers on the C2PA trust list.
- **More file families**: Add provenance to another format only when OfficeIMO reads, changes, writes and reopens it within limits. AVIF and HEIC use the picture reader. For MP4 only credentials are read; don't add parsers for audio or video data.

## AI labels and hidden text

- **China AIGC label**: Find and remove the TC260 `AIGC` label, once its locations are confirmed against the published standard.
- **Labels in PDF attachments and pages**: Find and remove labels in files embedded in a PDF, and in the metadata of pages and reusable drawings.
- **Labels in archives and email**: Find and remove labels in archive members, attachments and embedded messages through the owner of each format, with depth and size limits.
- **Labels in RTF, XPS, iWork and older Office files**: Find and remove labels in these formats, each once OfficeIMO writes back the changed picture or property.
- **The same label commands everywhere**: Offer each new label check in the document API, the command line, the MCP tools and PowerShell. Report it as a claim with its location and follow the existing signature policy.
- **Hidden characters in Excel and PowerPoint**: Report invisible Unicode characters in workbooks and presentations with exact locations in provenance checks, as for Word.
- **Statistical text detection**: Add a detector for AI-written text only with authorized access, known accuracy for the supported languages and lengths, and an approved dependency.
