# OfficeIMO provenance support matrix

OfficeIMO separates bounded structural inspection and selective removal from cryptographic verification and signing. `OfficeIMO.Core` owns format parsers, transformation policy, Unicode evidence, and provider-neutral contracts. `OfficeC2paVerifier` in `OfficeIMO.Security` verifies Content Credentials in process and offline, and `OfficeC2paSigner` in the same package signs files. `OfficeIMO.Provenance.C2pa` is the optional adapter that does both through a host-supplied `c2patool` executable.

## Evidence model

| Evidence | Meaning | What it does not prove |
| --- | --- | --- |
| Structural C2PA carrier | A recognized embedded manifest or external reference is present | Signature validity, signer identity, trust, or AI authorship |
| Verified Content Credential | The configured verifier validated content binding and signature data under its trust policy | That every statement is true or that unsigned content is human-authored |
| IPTC Digital Source Type | A producer declared a capture, algorithmic, trained-algorithmic, or composite source type | Independent detection of how the content was made |
| Provider signal | A named detector reported its own durable watermark, statistical text signal, visible disclosure, or deterministic artifact | A portable signal shared by other providers, or a universal AI verdict |
| Unicode integrity finding | An exact invisible or context-sensitive code point occurs at a reported offset | That the character is malicious, a watermark, or AI-generated |

## Core file carriers

| Format | C2PA carrier | IPTC Digital Source Type | Removal behavior |
| --- | --- | --- | --- |
| JPEG | Ordered APP11 JUMBF segments | Standard and Extended XMP APP1 packets | Removes an unambiguous, structurally valid manifest; removes only AI-source declarations from valid XMP |
| PNG | `caBX` before the contiguous `IDAT` sequence | UTF-8 XMP `iTXt`; AI tool settings in text chunks | Preserves invalid CRC, duplicate, misplaced, or structurally ambiguous carriers by default; drops AI tool text chunks whole; other chunks are copied unchanged unless another selected removal rewrites them, such as an XMP `iTXt` with an AI digital source type |
| WebP | Final `C2PA` chunk in a valid extended RIFF container | Advertised `XMP ` chunk after image payloads | Rewrites the RIFF size and preserves unrelated chunks |
| GIF89a | `C2PA_GIF` application extension | XMP application extension | Requires one complete image and an exact trailer; GIF87a provenance applications are preserved as unsupported carriers |
| TIFF / BigTIFF | C2PA tag alone in the last IFD, or in the first one as older specification versions required. A tag elsewhere, or more than one, is reported and not removed | XMP tag 700 | Preserves overlapping IFD, pixel, strip, tile, JPEG, and shared-value storage |
| AVIF / HEIC | Top-level C2PA `uuid` box: `manifest`, or `original` with a final `update`, and their `merkle` boxes | XMP metadata item | Pixels and item offsets never move: a box between other boxes becomes an empty `free` box of the same size, a box at the end of the file is cut off, and EXIF and XMP are rewritten in their own storage. XMP that no longer fits moves to the end. Metadata that shares bytes with another item, and protected or encoded metadata, is kept |
| MP4, MOV, M4A and other ISO media | Top-level C2PA `uuid` box, as in AVIF and HEIC | Not read | None: credentials are found and verified, and a removal request leaves the file unchanged. Only the box structure is read, so audio and video data is neither decoded nor held in memory when the input is a file, or a seekable stream positioned at its start. Other streams are read into memory, up to `MaxAssetBytes` |
| SVG | `c2pa:manifest` text in SVG metadata | Metadata-scoped `x:xmpmeta` or direct RDF/IPTC scope | Rewrites bounded XML only when the selected carrier is structurally unambiguous |
| ZIP / OPC image packages | Native `META-INF/content_credential.c2pa` plus supported embedded images | Supported embedded-image XMP | Generic removal blocks signed packages; document owners must explicitly handle signature invalidation |
| Structured text | Legacy multiline delimited blocks plus the C2PA 2.4 same-line comment form whose payload is a manifest reference | Not applicable | Accepts exact common language comment envelopes, including `#`, `//`, `--`, `;`, `%`, `'`, `REM`, `::`, `/* */`, `<!-- -->`, and `<# #>`; rejects duplicate carriers and preserves bare same-line delimiters and other lookalikes |
| Variation-selector text | Encoded C2PA wrapper | Not applicable | Removes only complete, bounded wrappers |

`RequireStructurallyValidCarrier` defaults to `true`. Turning it off permits best-effort removal from malformed carriers and should be reserved for explicitly destructive cleanup workflows.

## Verification and provider boundary

Structural inspection reports whether the carrier shape is safe to interpret or mutate; it does not establish authenticity, content binding, signer identity, or certificate trust. `OfficeC2paVerifier` in `OfficeIMO.Security` gives a verdict without another program, and `C2paToolProvenanceVerifier` in `OfficeIMO.Provenance.C2pa` gives one through `c2patool`. Trust material, and the executable where one is used, are supplied by the host and are not bundled with OfficeIMO.

### What the built-in verifier checks

| Check | Supported | Not supported, reported as `Indeterminate` |
| --- | --- | --- |
| Claims | Version 1 and version 2 claims in standard and update manifests | Compressed manifests |
| Claim signature | ES256, ES384, ES512, PS256, PS384, PS512 and Ed25519; the C2PA signing profile applies even when the certificate exactly matches an allowed certificate | Critical COSE headers it does not know |
| Trust | Chain to the supplied trust anchors, or an exact match with the supplied allowed certificates | |
| Signing time | RFC 3161 timestamps in the signature and in timestamp assertions, from an authority that leads to a supplied trust anchor | |
| Revocation | OCSP responses included in the credential; nothing is fetched | |
| Content binding | Data hash in JPEG, PNG, GIF, WebP, TIFF, SVG and PDF; box hash in JPEG, PNG, GIF and WebP; collection hash in ZIP packages; BMFF hash versions 2 and 3 in HEIC, AVIF, MP4, MOV and M4A, including media data hashed in blocks | The first BMFF hash version, which the specification withdrew; videos split into separately signed fragments; bindings that leave out the picture, sound or video data; multi-asset hashes; box hash in other formats |
| Earlier credentials | Every manifest in the ingredient history, up to 32 levels and 256 manifests | |
| Where the credential is | Embedded in the file | A HEIC, AVIF or MP4 credential updated in a second place, text and HTML files, PDFs with more than one store or a compressed or damaged one, credentials kept online, pictures inside a document |

| Status | Meaning |
| --- | --- |
| `Valid` | Everything matches and the signer leads to a supplied trust anchor or is on the allowed list |
| `Untrusted` | Everything matches, but the supplied trust material does not cover the signer, or the timestamp that an expired certificate depends on. This is the best possible result without trust anchors or an allowed list |
| `Invalid` | The content, an assertion or the signature was changed, the certificate breaks the C2PA signing rules, it was revoked, or it had expired and no usable timestamp proves an earlier signing time |
| `Indeterminate` | There is no verdict when a feature is unsupported, input is damaged or a limit is exceeded. This includes BMFF bindings that exclude playback metadata controlling which samples or items a player selects. |
| `NotPresent` | The file has no Content Credentials |

Producers can leave parts of a HEIC, AVIF or MP4 file out of the BMFF hash. The verdict then names those parts as not protected. If they include tables that say where the content is, the file must not have other unprotected data they could point to. The verifier reads MP4 files as a stream, so their size is limited only by the time allowed; assessment and Studio also apply their input limit, 256 MB by default.

The first findings explain the verdict. Earlier credentials that already had a problem when they were used, and that the signer recorded, are reported without changing the verdict; so are untrusted or expired signers of earlier credentials. Some older files protect only the claim of an earlier credential, not who signed it; there, an untrusted earlier signer makes the result `Untrusted`.

`TrustAnchorsPath` names a PEM file with the certificate authorities trusted for signers and timestamp authorities, `AllowedListPath` one with signer certificates that are trusted directly, and `TrustConfigurationPath` a list of the accepted extended key usages, one OID per line. OfficeIMO does not include the C2PA trust list.

### Differences from c2patool

[Build/ProvenanceInterop](../Build/ProvenanceInterop/README.md) compares both verifiers. They agree except in these cases:

- A binding that leaves out more of the file than the credential, such as the EXIF data in front of it, is `Invalid`, as the specification requires. `c2patool` accepts it.
- Data hidden in the unsigned padding of the signature is `Invalid`; `c2patool` accepts it.
- A damaged file is `Indeterminate`, and so are formats listed as not supported above.
- An expired certificate without a usable timestamp is `Invalid`. The `c2patool` adapter reports it as `Untrusted`.
- An included OCSP response that says the certificate was revoked makes the credential `Invalid`. `c2patool` does not report it.
- A signing certificate without an organization name is accepted, because the specification does not require one. `c2patool` reports a wrong signature.
- Credentials in DOCX, XLSX, ODF, EPUB and other ZIP packages are checked as the specification describes them. `c2patool` 0.27.22 can't read them: it expects the list of files in another form, and it doesn't sign packages.
- A binding of the first version for HEIC, AVIF and MP4 files is `Indeterminate`. `c2patool` reports a wrong signature.
- An earlier credential whose problems the new signer recorded doesn't make a file `Invalid`. `c2patool` can still reject the file when it describes such a problem with another status code, for example for an earlier signer whose certificate had expired.
- Without a trust anchor for its authority, a timestamp doesn't prove when a file was signed. If it covers an expired certificate, the result is `Untrusted` instead of `Invalid`. `c2patool` accepts timestamps in version 1 claims without checking the authority.

`IOfficeProvenanceSignalDetector` is the extension point for vendor-specific watermark and disclosure services. Each result retains the provider name, signal type, and `Detected`, `NotDetected`, `Inconclusive`, `ProviderUnavailable`, or `Error` status. `OfficeProvenanceAssessment` combines those results with structural, verification, and Unicode evidence without producing an `IsAi` property.

Detectors attach optional evidence with `result.WithMeasurement(measurement)`. `OfficeProvenanceSignalMeasurement` records the detector version, algorithm, named score, threshold, token count/tokenizer, configuration identifier and calibration reference. A SHA-256 text digest can bind a UTF-16 span to the full extracted UTF-8 text. Scores retain their provider-defined scale; they are not AI-authorship probabilities. Canonical v2 reports include these additive fields only when a provider supplies them.

`IOfficeProvenanceSignalDetector.Detect` and `IOfficeProvenanceVerifier.Verify` take a `CancellationToken` as their last parameter, so providers that do long-running work can stop when the assessment or workflow is cancelled.

## Transformation and authoring

`OfficeProvenanceLifecycle` compares the source and candidate bytes before commit. Its default `PreserveIfUnchanged` policy blocks changed output when the source has an embedded or external Content Credential. `RemoveInvalidated` records before/after evidence; `SignAsDerived` requires an `IOfficeProvenanceSigner`, signs immutable snapshots of the inspected source and candidate, and always passes the source snapshot as the parent ingredient. The lifecycle independently checks provider identity, output location, file existence, and actual committed structural evidence.

### Sign files

Two signers implement `IOfficeProvenanceSigner`. `OfficeC2paSigner` in `OfficeIMO.Security` signs in process. `C2paToolProvenanceSigner` in `OfficeIMO.Provenance.C2pa` signs through `c2patool` and a signer program. Both take the same request, write the same kinds of action and keep the credential of the parent file as an ingredient.

| Format | `OfficeC2paSigner` |
| --- | --- |
| JPEG, PNG, GIF, WebP, SVG | Yes. In a JPEG file with several pictures, such as an HDR photo, the index of the pictures stays right. An index that is already damaged is not repaired: inspection reports it, and signing reports one that names wrong places and rejects one that can't be read |
| TIFF and BigTIFF | Yes. With several pages the credential gets a directory of its own behind the last page, as the specification requires. OfficeIMO does not count it as a page; other programs may show an error or an extra page |
| HEIC and AVIF | Yes |
| MP4, MOV and M4A | Yes, read and written as a stream. The positions of audio and video data are updated. Videos in fragments, encrypted videos, files with a compressed header and files that keep their media in another file are rejected |
| DOCX, XLSX, PPTX, ODF, EPUB and other ZIP packages | Yes, except ZIP64 packages and packages with other data between their files. Sign the document itself first: a later change to the file breaks the credential. Word, Excel and PowerPoint open signed files. `c2patool` 0.27.22 can't read their credentials, so the hashes were compared with a separate calculation from the specification |
| PDF, HTML and text | No; `c2patool` doesn't sign PDF files either |

`OfficeC2paSigner` accepts ECDSA keys on P-256, P-384 and P-521 and RSA keys. It only asks the key to sign a hash, so a key that can't be exported, such as one in a smart card or hardware module, works through the certificate or the `privateKey` parameter. Keys are never stored or written to findings. It signs offline; a timestamp is added only when the caller supplies an `Rfc3161TimestampClient`, and that authority is the only server it contacts. A certificate that C2PA doesn't allow for signing is rejected before anything is written, and so is a file whose existing credential would be lost because it isn't the parent. Every signed file is checked with the built-in verifier before it replaces the destination.

The command line and PowerShell use `OfficeC2paSigner`:

```sh
officeimo provenance sign small.jpg --output signed.jpg --certificate signer.pfx --certificate-password-env SIGNER_PASSWORD --parent original.jpg --action resized
```

`Add-OfficeDocumentProvenance` takes an `X509Certificate2` instead of a file, so it also works with a certificate from a store or smart card. Both need either the parent file or, for new content, its source type, and write only the actions the caller names. `--timestamp-server` names the one RFC 3161 server the command line may contact, and its certificate must be trusted by the computer; the PowerShell command adds no timestamp. A credential without one stops being valid when the certificate expires. The command line refuses to replace an existing output without `--force`. Its result uses `officeimo.provenance.signing.v1`.

`C2paToolProvenanceSigner` requires c2patool 0.27.0 or newer, writes application-controlled claim-generator information, title, and actions, delegates key operations to the current signer subprocess protocol, confirms that the staged output contains an embedded manifest, and commits atomically. New claims begin with a concrete `Created` intent; parent-derived claims begin with `Opened`, and c2patool creates the matching `parentOf` ingredient reference. Later actions use `c2pa.actions.v2`. Its built-in c2patool credential path is explicit and development-only. The signer intentionally emits no watermark action because those actions require matching soft-binding assertions that OfficeIMO does not currently create.

For signed Office, OpenDocument, EPUB, or PDF packages, use the owning package's removal adapter so invalidated package signatures are blocked or removed under the caller's explicit policy. The generic lifecycle is suitable when generic carrier removal is sufficient or when a custom signer supports the target format.

## Text integrity

`OfficeTextIntegrityReview.Inspect(...)` reports exact BOMs, zero-width characters, word joiners, bidi controls, Unicode tags, variation selectors, typographic spaces, selected invisible format characters, controls, and unpaired surrogates. Findings retain UTF-16 offsets and distinguish informational, context-dependent, and potentially dangerous values. `OfficeTextIntegrityCleaner` removes only findings explicitly selected by the caller and verifies that the selected code point still occupies the recorded range. The recognized England, Scotland and Wales subdivision-flag tag sequences are context-dependent; arbitrary or incomplete tag payloads remain potentially dangerous. No finding alone proves a hidden watermark.

Local Word assessment reuses the native content-safety traversal for body/table runs, headers, footers, footnotes, endnotes, comments and supported alternative text. Findings carry native node locations and node-relative UTF-16 offsets. Character, finding, package-entry and cumulative expanded-data limits apply. Text is assessed per node; formatting can split a sequence across nodes. These coordinates are evidence, not file-byte offsets or an automatic document-cleaning plan. This does not extend document-text assessment to Excel, PowerPoint or browser buffer workflows.

## Workflow and command-line orchestration

`OfficeIMO.Workflows` exposes `IOfficeProvenanceWorkflowRunner` and `OfficeProvenanceWorkflowCatalog` for desktop, PowerShell, command-line, and service hosts. The catalog is the canonical extension-to-structural-format-to-owner contract; its generated [provenance capability table](Compatibility/generated/provenance.md) also identifies which formats are qualified for memory-only and browser hosts. Inspect and assess are report-only operations. Removal preserves the source format, calls the package-owned adapter, stages the result beside its destination, reopens it through the same owner, compares the reopened structural evidence with the removal result, and publishes it only after that check succeeds. Batches are sequential and have an explicit item limit.

The workflow accepts only an extension registered to a named OfficeIMO format owner, and the inspected structural format must match that registration. Unknown extensions, generic ZIP packages, and renamed content are not advertised or accepted by this orchestration layer. Callers that already own an unregistered format context can use the low-level `OfficeProvenanceInspector` API directly for signature-based structural inspection. Batch removal rejects duplicate effective output paths before processing any item, including collisions caused by equal basenames in one output directory.

`OfficeIMO.Tool` exposes the same contract under `officeimo provenance`. CLI, Studio and browser downloads share `officeimo.provenance.result.v2`; batches use `officeimo.provenance.batch.v2`. Reports retain input/output hashes, exact evidence and diagnostics, coverage notes and explicit check states. `--format text` provides an interactive summary. `audit` performs read-only bounded file/directory assessment; `check` adds an explicit evidence policy and exit code 1 for selected findings. Both export NDJSON or SARIF 2.1.0. Execution failures retain the tool's shared error codes. Directory discovery excludes symbolic links and generated/VCS directories; it does not fetch websites or read Git index contents.

Studio's File origin and text integrity workbench operates on local files, presents assessment and carrier-copy results, rejects source changes after review, respects live output ownership and exports the canonical report. It verifies Content Credentials with the built-in verifier. On desktop, its verification panel accepts local trust and allowed-list paths and, to use `c2patool` instead, a trusted executable whose readiness it checks. Settings last for the session; changing them invalidates the reviewed result. Mobile working-copy hosts do not execute external tools. Provider-only storage locations remain unsupported.

Verification and signal detection are dependency-injected workflow services. The CLI, `Get-OfficeDocumentProvenance` and Studio pass `OfficeC2paVerifier` unless `c2patool` is configured; `audit` and `check` do not verify. No trust material, vendor APIs or `c2patool` executable is bundled. Custom signal detectors require host composition.

### Configure a verifier

```sh
officeimo provenance assess photo.jpg --trust-anchors /path/to/anchors.pem
officeimo provenance doctor --c2patool /path/to/c2patool
officeimo provenance assess photo.jpg --c2patool /path/to/c2patool --trust-anchors /path/to/anchors.pem
```

`doctor` executes the selected tool with `--version` and checks process containment. It does not inspect an asset or validate a trust list. `assess` and `batch assess` accept `--trust-anchors` and `--allowed-list` PEM paths, `--verification-timeout-seconds` (1–300, default 30), and `--c2patool` to use that program instead of the built-in verifier. They keep network resolution disabled. Configure only an executable you trust. A recognized credential can still be `Untrusted` when its signer is outside the configured trust policy. A provider error or unavailable tool is not evidence that credentials are absent.

The standalone CLI archive configuration is in [Build/Tool](../Build/Tool/README.md). The NuGet tool remains available; neither distribution bundles c2patool or detector credentials.

## Memory-only and browser hosts

`OfficeProvenanceBufferWorkflow` accepts bytes and a file name without reading files, following external references, or invoking providers. Its qualified input list is generated from the same catalog used by the local workflow and browser: JPEG (`.jpg`, `.jpeg`), PNG, WebP, AVIF, HEIC (`.heic`, `.heif`), PDF, DOCX, XLSX, and PPTX. File names must use one of those extensions, and the selected format owner validates the content and Office package subtype. Renaming a macro-enabled document, template, slideshow, or binary workbook to a qualified extension does not make it supported. Other families in this matrix use their package APIs or the local workflow runner.

Removal returns a separate result, reopens its bytes through the same owner, and compares the reopened evidence before returning. The caller's input and options remain unchanged. Input, manifest, output, container-entry, carrier, and embedded-asset limits remain effective during this check. The expanded-data budget covers the owner's before/after inspection and the final reopening cumulatively; reopening does not receive a fresh budget. Package signature policy and structural ambiguity rules still apply.

The browser provenance tool processes files locally in the tab. Its host limits are 25 MiB per input and output, 4 MiB per manifest, 64 MiB cumulative expanded data per operation, 128 carriers, 16,384 container entries, and 256 embedded assets. It enables supported embedded-image inspection, requires structurally valid carriers for removal, and blocks package signature invalidation. Users inspect a file, select supported carrier categories, create a cleaned copy, review the resulting evidence, and download it. This does not perform cryptographic verification or remove visible watermarks.

## Package-owned adapters

| Package | Inspected content | Signature policy during removal |
| --- | --- | --- |
| `OfficeIMO.Word` | DOCX, DOCM, DOTX, DOTM and supported embedded images | Blocks save by default; `RemoveInvalidatedSignatures` removes the owned OPC signature graph and application signature metadata |
| `OfficeIMO.Excel` | XLSX, XLSM, XLTX, XLTM, XLAM, XLSB and supported embedded images | Uses the same explicit policy; XLSB ownership and signature metadata are validated without opening it as SpreadsheetML |
| `OfficeIMO.PowerPoint` | PPTX, PPTM, POTX, POTM, PPSX, PPSM, PPAM and supported embedded images | Removes only relationship- and content-type-owned signature parts when explicitly requested |
| `OfficeIMO.Visio` | VSDX-family OPC packages and supported embedded images | Resolves Visio application metadata and signature relationships through the package graph before cleanup |
| `OfficeIMO.Html` | Native manifest scripts/links, recursive `iframe srcdoc`, active CSS image carriers, responsive image carriers, and embedded supported images | File APIs preserve the document encoding; the string API returns UTF-8 and normalizes only exact charset declarations |
| `OfficeIMO.Markdown` | Structured-text carriers | String APIs require valid Unicode; file APIs accept and preserve strict UTF-8 or BOM-marked UTF-16 LE/BE and UTF-32 LE/BE; preserves unrelated Markdown text |
| `OfficeIMO.OpenDocument` | Native ODF manifest entry and supported package images | Inspection accepts encrypted packages; mutation requires valid ODF identity and an unencrypted package, and explicit cleanup removes owned signature entries and manifest declarations |
| `OfficeIMO.Epub` | Native EPUB manifest entry and supported package images | Requires valid EPUB identity and OPF ownership; removal detects native signatures and explicit cleanup removes only EPUB-owned signature entries |
| `OfficeIMO.Pdf` | C2PA manifest attachments with `application/c2pa` and `/AFRelationship /C2PA_Manifest`; AI source declarations in catalog and image XMP and in the Info `Creator`/`Producer`; every carrier inside JPEG (`DCTDecode`) image streams | Rewrites bounded object graphs only when the attachment has no active structural role; signed, encrypted, ambiguous, or unsupported-filter documents are preserved |

## AI labels and generator metadata

Platforms, generators and new labelling rules attach declarations to files that say content was made or touched by AI. OfficeIMO lets the person who holds a file see the declarations marked as supported below and decide whether they travel with the file; the gap matrix lists the ones it does not find yet. A declaration is a claim written by a producer; finding one does not prove how the content was made, and finding none does not prove the opposite. Where a law requires a disclosure, such as the EU AI Act rules for deepfakes, that duty sits with whoever publishes the content. OfficeIMO reports and removes metadata; it does not decide for the user.

Removal follows the rules of the rest of this matrix: edit the container in place, never re-encode pixels, keep unrelated metadata (ICC profiles, orientation, density, captions) unless the caller selects it, report each removed item with its location, and refuse to invalidate a signature unless the caller chooses a signature policy that allows it.

### Label kinds

| Label kind | Where producers put it | Supported today |
| --- | --- | --- |
| C2PA Content Credentials | Embedded manifest stores (JPEG APP11 JUMBF, PNG `caBX`, WebP/GIF/TIFF/SVG carriers, AVIF/HEIC `uuid` boxes, `META-INF/content_credential.c2pa`, PDF associated files) and external references (XMP `dcterms:provenance`, HTML links, text wrappers) | Detected and removed for the formats in [Core file carriers](#core-file-carriers) and the [package adapters](#package-owned-adapters) |
| IPTC Digital Source Type | XMP `Iptc4xmpExt:DigitalSourceType` with values such as `trainedAlgorithmicMedia`, `compositeWithTrainedAlgorithmicMedia`, `algorithmicMedia` and `compositeSynthetic` | Detected in image XMP and in PDF catalog and image XMP, and reported with its classification. `RemoveAiSourceMetadata` removes only the trained-algorithmic values (`trainedAlgorithmicMedia`, `compositeWithTrainedAlgorithmicMedia`, `compositeSynthetic`); `algorithmicMedia`, capture and other values are reported and kept |
| Generator fields | EXIF `Software`, `ImageDescription`, `Artist` and `UserComment`; XMP `xmp:CreatorTool`, `dc:description`, `photoshop:Credit` and the IPTC AI properties; TIFF tags 270, 305 and 315; PNG text chunks; JPEG `COM` and GIF comment extensions; PDF `Producer`/`Creator`; Office and ODF application and generator properties | EXIF `Software`, XMP `xmp:CreatorTool`/`tiff:Software` and the PDF Info `Creator`/`Producer` are reported as `AiGeneratorMetadata` when the value names a generative AI product, and removed with `RemoveAiSourceMetadata`, in JPEG, PNG, WebP, TIFF, AVIF and HEIC EXIF, in XMP of every image format and PDF catalog XMP, including images embedded in documents. An EXIF `UserComment` settings record is recognized as described in the next row. Comments, descriptions and credits count when they are only a label, as explained below: JPEG `COM`, GIF comments, PNG `Comment`, `Description`, `Source`, `Author` and `Software` text (compressed text included), EXIF/TIFF `ImageDescription` and `Artist`, and XMP `dc:description`, `dc:creator`, `photoshop:Credit`, `tiff:ImageDescription`, `tiff:Artist` and `exif:UserComment`. The IPTC 2025.1 properties `AISystemUsed`, `AISystemVersionUsed`, `AIPromptInformation` and `AIPromptWriterName` count with any value; the prompt and writer are reported by property name, not by their text. Office and ODF generator properties are not recognized. For embedded images, `ImageMetadata` hidden-data cleanup removes IPTC, EXIF except orientation and density, and XMP. While provenance is kept, it keeps the AI source declarations: the digital source type and the generator fields above, reduced to the named product, a settings record and the IPTC prompt text, but not the prompt writer's name. JPEG `COM` segments, GIF comments and PNG text chunks stay, and images that keep Content Credentials are skipped |
| AI tool parameters | PNG `tEXt`/`zTXt`/`iTXt` chunks written by image generators: `parameters` (Stable Diffusion web UIs), `prompt` and `workflow` (ComfyUI JSON graphs), `invokeai_metadata`, `invokeai_graph` and `sd-metadata` (InvokeAI), holding prompts, seeds and model names; the same text in JPEG/WebP EXIF `UserComment` or XMP | PNG: reported as `AiGeneratorMetadata` with the chunk keyword and removed with `RemoveAiSourceMetadata`, including PNGs embedded in documents. Keywords match exactly; other text chunks are left alone, and other chunks change only when another selected removal applies to them. A settings record in an EXIF or XMP `UserComment`, or in one of the comment fields above, is reported and removed the same way, also as the JSON form with `steps`, `seed` and `sampler` |
| Regulatory implicit labels | China's TC260 `AIGC` implicit label (a JSON value naming the label, producer and content IDs) in XMP or file text fields | Not recognized |
| Structural visible disclosures | A generator comment or meta tag that is part of the file structure, such as an HTML `<meta name="generator">`, an SVG comment or a Markdown front-matter key | Not recognized. Body text, captions and visible stamps are content, not metadata, and stay out of scope |
| Invisible Unicode text marks | Zero-width characters, variation-selector payloads, Unicode tags | Detected with exact offsets by `OfficeTextIntegrityReview.Inspect(...)`; removed only when the caller selects each finding |

A generator field such as `Software` or `CreatorTool` counts only when its value names a generative AI product from a short list: Midjourney, DALL·E, ChatGPT and OpenAI, Adobe Firefly, Stable Diffusion and its user interfaces (AUTOMATIC1111, ComfyUI, InvokeAI, Fooocus, NovelAI), Google Gemini and Imagen, Bing Image Creator and Microsoft Designer, Leonardo.Ai, Ideogram, FLUX.1 and Recraft. Names match case-insensitively as whole words, so `Adobe Photoshop` or a camera called `Firefly` are left alone. An EXIF `UserComment` counts when it holds a "Steps: …, Sampler: …, Seed: …" settings record or names one of these products. EXIF entries are deleted from their IFD in place and their text is cleared, so no other offset moves and the segment or chunk keeps its size.

Comments, descriptions and credits are written by people too, so they count only when the whole text is a label: one of the products above or "Google AI", with nothing around it but words such as "made with", "AI-generated by" or a version number. "Made with Google AI" and "DALL·E 3" are labels; "A person reading about ChatGPT" is a caption and stays. A Midjourney description ending in its job ID and a generation-settings record count as a whole. A multi-language XMP description counts only when every language is a label.

### Gap matrix by format

`Yes` means detected with a location and removable in place. `Partial` is explained in the cell. `Gap` is planned in the [roadmap](Roadmap/security.md). `No` means the format has no such carrier.

| Format | C2PA | IPTC source type | Generator fields | AI tool parameters | Embedded images and attachments |
| --- | --- | --- | --- | --- | --- |
| JPEG | Yes | Yes | Yes (EXIF, XMP, comments) | Yes (EXIF `UserComment`, comments) | No |
| PNG | Yes | Yes | Yes (`eXIf`, XMP, text chunks) | Yes | No |
| WebP | Yes | Yes | Yes (`EXIF` chunk, XMP) | Yes (EXIF `UserComment`) | No |
| GIF | Yes | Yes | Yes (XMP, comments) | Yes (comments) | No |
| TIFF / BigTIFF | Yes | Yes | Yes (tags 270, 305 and 315, XMP) | Yes (EXIF `UserComment`) | No |
| SVG | Yes | Yes | Partial: XMP; generator comments are a gap | No | Gap (embedded `data:` images) |
| HEIC / AVIF | Yes | Yes | Yes (EXIF, XMP) | Yes (EXIF `UserComment`) | No |
| MP4, MOV, M4A | Found and verified, not removed | Not read or removed | Not read or removed (such as the QuickTime software field) | Not read or removed | Not read or removed (such as cover pictures) |
| Word, Excel, PowerPoint, Visio | Yes | Yes (embedded images) | Partial: `DocumentProperties` removes authors, not the application name; embedded images as for JPEG | Yes for embedded images | Yes for images; Gap for embedded OLE packages and attached files |
| OpenDocument | Yes | Yes (embedded images) | Partial: generator string removed with `DocumentProperties`; embedded images as for JPEG | Yes for embedded images | Yes for package images |
| EPUB | Yes | Yes (manifest images) | Partial: embedded images as for JPEG; `dc:contributor`/generator `meta` is a gap | Yes for manifest images | Yes for manifest images |
| PDF | Yes (associated files and JPEG images) | Yes (catalog and image XMP, JPEG images) | Yes (XMP `CreatorTool`/`tiff:Software` and Info `Creator`/`Producer` naming an AI product; JPEG images as for JPEG) | Yes for JPEG images | Partial: JPEG image streams and image XMP; embedded files are a gap |
| HTML | Yes | Yes (embedded images) | Partial: embedded images as for JPEG; `<meta name="generator">` is a gap | Yes for embedded images | Yes for embedded images |
| Markdown and structured text | Yes | No | Gap (front-matter generator keys) | No | No |
| RTF | Gap | Gap | Gap (`\info` generator) | Gap | Gap (`\pict` images, `\object` data) |
| XPS | Gap | Gap | Gap (package properties) | Gap | Gap (package images) |
| iWork (Pages, Numbers, Keynote) | Gap | Gap | Gap | Gap | Gap (package images) |
| Legacy `.doc`, `.xls`, `.ppt` | Gap | Gap | Gap (summary information) | Gap | Gap (picture and blip streams) |
| Email (EML, MSG, PST) | Gap | Gap | Gap (generator headers such as `X-Mailer`) | Gap | Gap (attachments and embedded messages, recursively) |
| Archives (ZIP, 7z, TAR, CAB) | Partial: native C2PA in ZIP packages only | Gap | Gap | Gap | Gap (members, recursively, through `OfficeIMO.Archives`) |

Open work is tracked in the [roadmap](Roadmap/security.md).

### Out of scope

Invisible watermarks embedded in pixels or audio, such as SynthID, TrustMark or other frequency-domain marks, and visible logos or stamps drawn into an image. Removing them changes the content itself to defeat a detector; it is not metadata cleanup, and OfficeIMO does not do it. Removing a C2PA soft-binding assertion or watermark action from a manifest does not remove the watermark it describes, and reports say so.

## Known limits

- OfficeIMO does not alter visible pixels, reconstruct images, suppress durable media watermarks, or rewrite generated text to defeat statistical watermarking.
- OfficeIMO does not ship vendor detector credentials or private APIs. Applications can add authorized detectors through `IOfficeProvenanceSignalDetector`.
- Strict removal preserves duplicate, competing, malformed, unsupported, signed, or structurally shared carriers when a targeted rewrite could discard unrelated data.
- Provider-backed HTML assessment snapshots local relative external manifests. An absolute `file:` base is rejected before providers run because the unchanged snapshot would otherwise resolve that dependency back to mutable source storage.
- Resource limits are configurable through `OfficeProvenanceOptions` and `OfficeProvenanceRemovalOptions`; inputs that exceed them are rejected instead of partially inspected. The expanded-data limit counts decompressed container and stream bytes plus the scanline working set of each PNG decoded to validate its provenance carriers; a PNG without carriers is not decoded. Embedded assets draw from their container's remaining budget.
- The built-in verifier and signer in `OfficeIMO.Security` need no other program; `c2patool` is an optional alternative for both. Core inspection, assessment, lifecycle policy, text integrity, and removal remain dependency-free.
- Unix process containment requires `setsid` from `util-linux`. The adapter recognizes standard Linux paths and Homebrew's macOS keg paths, and fails closed before launching `c2patool` when a session launcher is unavailable.
- Audio and video remain an intentional product boundary. For MP4 and related files, provenance reads only the box structure needed to find and verify Content Credentials; it does not decode audio or video, or remove anything. Signing adds the credential and updates the positions of the media data. AVIF and HEIC use the picture metadata reader, up to 128 MiB per file. A format becomes eligible for removal only after an OfficeIMO owner supports its required read, preserve, write, reopen, and carrier-validation contract. The signer commits only formats that Core can independently confirm after the installed tool signs them.

The browser's separate text review uses `OfficeTextIntegrityReview` and accepts strict UTF-8 or BOM-declared UTF-16/32. Its limits are 1 MiB encoded text, 1,048,576 UTF-16 code units and 512 findings. Users select exact occurrences; export preserves the source encoding, BOM, line endings and unselected characters. Pasted text exports as UTF-8 without a BOM. Text reports use `officeimo.text-integrity.result.v1` and bind findings/selections to source hashes. This is Unicode inspection and selected-character cleanup, not statistical watermark removal.

## Independent corpus validation

[Build/ProvenanceInterop](../Build/ProvenanceInterop/README.md) provides an opt-in, hash-pinned C2PA public-corpus check against a host-supplied c2patool. It checks unmarked, signed and tampered JPEG files, then reopens strict-removal output, verifies credential absence through c2patool, and compares decoded pixels. The shared structural reader supports paired embedded-file assertion boxes, C2PA description salts, and repeated JPEG continuation headers. This is a bounded legacy-JPEG profile; broader producer versions, trust configurations and file families need their own evidence.
