---
title: "Clean Documents Before Sharing"
description: "Remove hidden data with officeimo hidden-data, manage Content Credentials and AI labels, check accessibility and gate CI with SARIF."
layout: docs
---

Three command areas prepare files for people outside your team. `hidden-data` finds and removes what leaves with a file without being visible: author names, comments, tracked changes, hidden content, speaker notes, scripts and photo locations. `provenance` works on Content Credentials (C2PA), AI-source labels and suspicious Unicode, and can gate a repository in CI. `accessibility` checks Word, Excel and PowerPoint files for problems that block screen readers and keyboard users. None of them changes its input.

## Hidden data

```shell
officeimo hidden-data inspect proposal.docx
officeimo hidden-data remove proposal.docx
officeimo hidden-data remove proposal.docx --output shared.docx --force --kinds default,provenance --tracked-changes accept
officeimo hidden-data remove poster.pdf --kinds default,provenance --keep-provenance c2pa
```

`inspect` changes nothing. `remove` writes `<name>.cleaned<ext>`, such as `proposal.cleaned.docx`, unless you pass `--output`. Inputs are Word, Excel, PowerPoint, Visio, OpenDocument, EPUB, PDF, JPEG, PNG, WebP, GIF, TIFF, AVIF and HEIC.

| Option | Effect |
|---|---|
| `--kinds` | `default`, `all` or category names such as `provenance`, `hidden-content`, `tracked-changes`, `image-metadata`, `attachments`, `active-content` and `bookmarks`, comma-separated |
| `--tracked-changes keep\|accept\|reject` | What to do with revisions |
| `--keep-provenance c2pa,external,ai-source` | Keep selected provenance carriers when `provenance` is removed |
| `--anonymous-author <name>` | Name that replaces authors on retained comments and revisions; the default is `Author` |
| `--remove-invalidated-signatures` | Allow removal that would invalidate an Office package signature |
| `--format json\|text` | JSON (the default) or readable text |

The default kinds remove scripts and other active content and keep tracked changes, hidden content, attachments, bookmarks and provenance. Signed PDFs are always refused. JSON results use the `officeimo.hidden-data.result.v1` schema, with one finding per item and its outcome:

```json
{"schema":"officeimo.hidden-data.result.v1","operation":"inspect","format":"Word","changed":false,
 "findings":[{"kind":"DocumentProperties","outcome":"Found","scope":"Document","location":"/docProps/core.xml","description":"Author","value":"..."}]}
```

[Remove hidden data and metadata](/docs/before-sharing/hidden-data/) explains each category and what is kept.

## Content Credentials and AI labels

```shell
officeimo provenance capabilities
officeimo provenance inspect report.docx
officeimo provenance inspect image.png --format text
officeimo provenance assess page.html
officeimo provenance remove report.docx --output report.cleaned.docx
officeimo provenance remove poster.png --output poster.shared.png --keep-c2pa
```

`inspect` reports carriers. `assess` also checks text integrity (turn it off with `--no-text-integrity`) and verifies Content Credentials offline. Name the certificate authorities you trust with `--trust-anchors anchors.pem`; without it or `--allowed-list`, a credential that passes all other checks is reported as `Untrusted`. One that fails a check, for example because its certificate had expired and no timestamp covers that, is `Invalid`. `--c2patool` verifies with that program instead. MP4, MOV and M4A files can be inspected and assessed, not cleaned. `remove` keeps the input format and malformed carriers, and routes package changes through the owning OfficeIMO library. Keep carrier classes with `--keep-c2pa`, `--keep-external-c2pa` and `--keep-ai-source`, and skip embedded assets with `--no-embedded`. Findings are data: a successful inspection that finds credentials still returns exit code `0`.

`sign` writes a copy with a new Content Credential, signed with your certificate. `--parent` names the file it was made from and keeps that file's credential; for a new file, `--source-type` says how the content came about:

```shell
officeimo provenance sign small.jpg --output signed.jpg --certificate signer.pfx --certificate-password-env SIGNER_PASSWORD --parent original.jpg --action resized
officeimo provenance sign photo.jpg --output signed-photo.jpg --certificate signer.pfx --certificate-password-env SIGNER_PASSWORD --source-type digital-capture
```

The credential starts with `opened` when you name a parent, or `created` when you give a source type. After that it states only the actions you name with `--action`, in that order. Add `--timestamp-server` with the address of an RFC 3161 server to keep the credential valid after the certificate expires. Without it no server is contacted, and the credential stops being valid when the certificate expires. PDF files can't be signed this way.

Batch commands are sequential and bounded:

```shell
officeimo provenance batch inspect one.docx two.pdf --max-items 20
officeimo provenance batch remove one.docx two.pdf --output-directory cleaned
```

JSON results use `officeimo.provenance.capabilities.v2`, `officeimo.provenance.result.v2`, `officeimo.provenance.signing.v1` and `officeimo.provenance.batch.v2`. Each inspection, assessment and removal report includes the SHA-256 of the exact bytes read and explicit check states such as `Completed`, `NotConfigured` or `Unsupported`, so a check that did not run is never reported as clean.

## Accessibility

```shell
officeimo accessibility proposal.docx
officeimo accessibility Budget.xlsx --format sarif --output Budget.sarif
officeimo accessibility deck.pptx --strict --fail-on-warnings --format text
```

Word, Excel and PowerPoint files return the same report: stable finding codes, severities and locations such as `Paragraph 12`, `Slide 3` or `Data!B3`. `--format` picks JSON (the default), a SARIF 2.1.0 log for code-scanning tools, or one line of text per finding. `--strict` turns structural warnings into errors and requires a document title; heuristic findings stay warnings. The exit code is `0` when no errors were found and `1` when the policy failed, and `--fail-on-warnings` also fails on warnings.

[Check accessibility](/docs/before-sharing/accessibility/) lists the rules for each format.

## Check working files in CI

`audit` and `check` assess files and folders without changing them. `check` fails with exit code `1` when its policy finds evidence:

```shell
officeimo provenance audit ./documents --include "*.html" --exclude "private/*" --format ndjson
officeimo provenance check ./documents --format sarif > provenance.sarif
officeimo provenance check ./site --fail-on carriers
```

`--fail-on dangerous-text` is the default and looks for potentially dangerous Unicode. `carriers` fails on provenance carriers and `any` on either. SARIF 2.1.0 output carries Unicode findings, carrier notes, input hashes, check coverage and execution failures, so code-scanning tools can show them. A carrier note is evidence, not an authenticity or AI verdict.

Discovery skips symbolic links and `.git`, `bin`, `obj` and `node_modules`. `--include` and `--exclude` take repeatable wildcards matched against paths relative to each root. The default is 256 assessed files, configurable with `--max-items` up to 10,000. Exceeding a bound, or finding no eligible files, fails the run instead of reporting a partial or empty success.

```yaml
- run: dotnet tool restore
- run: dotnet officeimo provenance check ./docs --format sarif > provenance.sarif
- uses: github/codeql-action/upload-sarif@v3
  if: always()
  with:
    sarif_file: provenance.sarif
```

`check` reads the working files; it does not inspect Git's index or fetch a website.

## Related

- [Prepare a document for sharing](/docs/before-sharing/)
- [Content Credentials and AI labels](/docs/before-sharing/provenance/)
- [PDF redaction](/docs/cli/pdf/#redaction)
