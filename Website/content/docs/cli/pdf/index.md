---
title: "PDF Workflows from the CLI"
description: "Split, number, watermark, crop, protect, sign, repair, optimize, sanitize, OCR, compare, redact and print PDFs or extract assets with the officeimo command."
layout: docs
---

PDF commands that write files use a separate destination. Asset extraction requires a new folder. Commands that support `--force` can replace an existing destination.

## Extract PDF assets

```shell
officeimo pdf extract-assets brochure.pdf --output-directory brochure-assets
officeimo pdf extract-assets front.pdf back.pdf --output-directory print-assets
```

The command runs offline and writes images, embedded font programs, ICC profiles, one SVG per page, and `report.html` and `report.json`. The reports include page boxes in millimetres, spot inks, effective DPI for page image placements, and font embedding and subset status. Supported image soft masks are combined with the image as RGBA PNG by default. Pass `--preserve-image-format` to keep the standard image export instead.

For multiple inputs, each PDF gets a numbered subfolder such as `001` or `002` in input order. The command publishes the folder after every input has been processed. The default limits per PDF are 500 pages, 256 MiB of input and 512 MiB of output.

## Copies, splits and cleanup

```shell
officeimo pdf extract report.pdf --pages last,1-3 --output selected.pdf
officeimo pdf split report.pdf --pages-per-document 10 --output-directory report-parts
officeimo pdf optimize report.pdf --output optimized.pdf
officeimo pdf sanitize report.pdf --output sanitized.pdf
officeimo pdf flatten report.pdf --output raster.pdf --acknowledge-raster-output --dpi 150
```

Page selections keep their order and repeats: `last,1-3`, `odd`, `even`, `all,!2`. Flattening replaces each page with its rendered appearance, so native text, forms, links, signatures and attachments are dropped; `--acknowledge-raster-output` is required to confirm that.

These commands print one JSON result on standard output with the status, artifact paths, sizes and diagnostic codes. Document text and passwords are never included:

```json
{"operation":"extract","status":"Completed","failureKind":"None","succeeded":true,
 "outputPath":"/work/selected.pdf","outputBytes":14295,"artifactCount":1,
 "artifacts":[{"path":"/work/selected.pdf","sizeBytes":14295}],
 "diagnostics":[{"code":"conversion-output-reopened","severity":"Information"}],"truncated":false}
```

Defaults allow 100 selected pages or split parts, 256 MiB of input, 512 MiB of output and 25 million pixels per rasterized page. Change them with `--max-pages`, `--max-input-bytes`, `--max-output-bytes` and `--max-pixels-per-page` within the ranges printed by `officeimo pdf --help`.

### Compress photos and scans

`optimize` is lossless by default. Choose an image quality, or a size to fit, to compress photos and scans as well:

```shell
officeimo pdf optimize scan.pdf --output small.pdf --image-quality medium
officeimo pdf optimize scan.pdf --output upload.pdf --target-size 1MB
officeimo pdf optimize scan.pdf --estimate --image-quality low
```

`high` keeps up to 220 DPI, `medium` 150 DPI and `low` 110 DPI. A target size keeps the best quality that fits. If none fits, the smallest copy is written, standard error says so and `optimization.targetSizeReached` is `false`. Sizes use decimal units: `1MB` is 1,000,000 bytes. `--estimate` prints the expected size and its range without writing a file; both ends of the range are equal when the estimate is exact.

## Page numbers, watermarks and cropping

```shell
officeimo pdf page-numbers report.pdf --output numbered.pdf --text "Page {n} of {total}" --pages 'all,!1'
officeimo pdf watermark report.pdf --output draft.pdf --text DRAFT --color red
officeimo pdf crop report.pdf --output cropped.pdf --margin 36 --margin-top 72
```

Page numbers and watermarks stay on one line and inside the page: long text gets smaller, down to 6 points, or is refused. Numbering counts from the first page of the document, also when `--pages` leaves some out. Crop margins are points from the page edges as displayed. The cropped content is hidden and stays in the file; use `officeimo pdf redact` to remove something for good.

## Signing and repair

```shell
officeimo pdf sign report.pdf --output signed.pdf --certificate signer.pfx --certificate-password-env CERTIFICATE_PASSWORD --reason Approved
officeimo pdf sign report.pdf --output signed.pdf --certificate signer.pfx --certificate-password-env CERTIFICATE_PASSWORD --page 2 --position bottom-right --image signature.png --timestamp-server https://timestamp.example.com
officeimo pdf repair damaged.pdf --plan
officeimo pdf repair damaged.pdf --output repaired.pdf
```

`sign` signs with a `.pfx` or `.p12` certificate and keeps earlier signatures valid. Sign last: page numbers, watermarks, cropping, protection and repair refuse a signed PDF, because the change would break its signature.

The signature is invisible unless you give `--page`, `--position` or `--image`. A visible one is a box of 200 by 64 points with the signer's name, reason, location and date, on page 1 at the bottom right by default. `--position` takes `top-left` to `bottom-right`, or the distance from the left and top edges in points, such as `72,600`. An image goes beside the text.

`--timestamp-server` adds a trusted timestamp from the RFC 3161 server you name. It is the only network call, and sends a hash of the signature, not the document. Nothing is written when the server fails or this computer doesn't trust its certificate.

`repair --plan` reports whether a repair is needed and possible without writing a file.

## Protected PDFs

Passwords are read from environment variables, never from command-line values:

```shell
export PDF_OPEN_PASSWORD='...'
export PDF_OWNER_PASSWORD='...'
officeimo pdf decrypt protected.pdf --password-env PDF_OWNER_PASSWORD --output clear.pdf
officeimo pdf protect report.pdf --output protected.pdf --open-password-env PDF_OPEN_PASSWORD
officeimo pdf protect report.pdf --output restricted.pdf --permissions-password-env PDF_OWNER_PASSWORD --deny printing,copying
```

```powershell
$env:PDF_OWNER_PASSWORD = '...'
officeimo pdf decrypt protected.pdf --password-env PDF_OWNER_PASSWORD --output clear.pdf
```

`protect` writes an AES-256 encrypted copy. `--deny` takes `printing`, `copying` and `changes`; without `--open-password-env`, anybody can open the copy, and the permissions password guards the restrictions. Screen readers keep access to the text, also when copying is denied.

Decryption needs the owner password. Other operations on protected documents keep the PDF engine's permission and signature rules.

## PDF/A copies

```shell
officeimo pdf convert-to-pdfa report.pdf --output report-pdfa.pdf
officeimo pdf convert-to-pdfa report.pdf --output report-pdfa3.pdf --profile 3b --attachments refuse
officeimo pdf convert-to-pdfa report.pdf --output report-pdfa.pdf --font "Helvetica=fonts/Helvetica.ttf" --font "Helvetica:bold=fonts/Helvetica-Bold.ttf"
```

`convert-to-pdfa` writes a PDF/A copy, or refuses with exit code `4` and writes nothing. The profile is `2b` unless you choose `2u`, `3b`, `3u`, `4` or `4f`. Standard error lists every change, such as an embedded font or an added output intent, and every violation that blocked the copy; the JSON result keeps the exact counts.

Embedded files are removed by default; `--attachments refuse` refuses a source that has them instead. Fonts the page uses but does not embed are taken from the files you pass with `--font family[:bold|italic|bold-italic]=<file>`, then from installed fonts unless you pass `--font-substitution none`. A face is embedded only when its glyph widths match the page and its licence allows embedding. `--output-intent <profile.icc>` with `--output-condition-identifier` replaces the default sRGB output intent. An encrypted source needs its owner password through `--password-env`.

## Searchable scans with OCR

The tool ships no OCR engine or model. Supply a trusted provider assembly and select its provider id. `OfficeIMO.Ocr.Tesseract` registers `tesseract-cli`, which calls a separately installed Tesseract executable:

```shell
officeimo pdf providers --ocr-provider-assembly ./providers/OfficeIMO.Ocr.Tesseract.dll
officeimo pdf ocr scan.pdf --output searchable.pdf --ocr-provider tesseract-cli --ocr-provider-assembly ./providers/OfficeIMO.Ocr.Tesseract.dll --ocr-language eng
```

OCR adds a text layer to the source pages. Configure the provider with repeated `--ocr-option key=value` entries and set a minimum recognition confidence with `--ocr-min-confidence 0..1`; `--pages` and `--dpi` limit the work. Recognition confidence is provider evidence, not a guarantee of correct text. The [Tesseract provider options](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Ocr.Tesseract/README.md) list the supported keys.

## Page images

```shell
officeimo workflow export-pages report.pdf --output-directory report-pages --pages 1-3,last --image-format png
officeimo workflow export-pages report.pdf --output-directory thumbnails --image-format webp --max-dimension 400
```

Image formats are `png`, `jpeg`, `webp`, `tiff` and `svg`, with `--dpi 36..600`. Every image is decoded and checked before the folder is published.

`export-pages`, like the other `workflow` commands except `batch`, writes one JSON result to standard output, so a script can read the published files without listing the folder:

```shell
officeimo workflow export-pages report.pdf --output-directory report-pages | jq -r '.files[].path'
```

The result carries a `schema` such as `officeimo.workflow.export-pages.v1`, the `status`, and the `diagnostics`. Add `--format text` for a short readable summary.

## Assemble one PDF from mixed sources

```shell
officeimo workflow assemble cover.png report.docx appendices ./attachments.zip --output complete.pdf
```

Sources keep the order you give them. Folders and ZIP archives expand in deterministic path order, with entry, size and compression checks; `--no-recursive` stops folder recursion. Accepted inputs are PDF, DOCX, XLSX, PPTX, HTML, common raster images, folders and ZIP archives. The assembled PDF is reopened before it is published.

## Compare two revisions

```shell
officeimo workflow compare current.pdf revised.pdf --output review.html --expected-pages 120-124,last --actual-pages 121-125,last
```

The comparison renders the selected pages, up to 100 per side, and pairs them by position in the selection. The standalone HTML report shows page links, the selected scope, document totals, render limitations and SHA-256 values for both files. It compares rendered appearance; it does not detect semantic changes or moved pages. Use `--password-env` and `--comparison-password-env` for protected files.

The JSON result (`officeimo.workflow.compare.v1`) gives the report path in `outputPath`, its `outputSha256`, and the comparison verdict in `summary`:

```shell
officeimo workflow compare current.pdf revised.pdf --output review.html | jq -r '.summary'
```

## Mark text changes

```shell
officeimo pdf redline contract-v1.pdf contract-v2.pdf --output contract-v2.redline.pdf --changes changes.json --report changes.html
```

`pdf redline` compares the text of two PDFs word by word, in reading order, and writes a copy of the newer PDF with review annotations: highlights on inserted, replaced and moved text, and a caret where text was deleted. Notes on replacements, deletions and moves carry the old text. Reflowed lines and moved page breaks are not reported. `--changes` writes every change as JSON with page numbers and page rectangles; `--report` writes a side-by-side HTML comparison. A PDF without a text layer is refused, so run `pdf ocr` on scans first. The JSON result on standard output has change counts and file paths, not document text.

## Print plans and printing

`print-plan` computes sheet layout without a printer driver, which makes it safe to run in CI:

```shell
officeimo workflow print-plan complete.pdf --paper A4 --pages-per-sheet 2 --scale fit
officeimo workflow print-plan report.pdf --pages-per-sheet 6 --page-subset odd --scale custom --custom-scale 40 --alignment bottom-right --margin 18 --color grayscale
```

The plan lists each sheet's paper size and where every page lands on it, in points:

```shell
officeimo workflow print-plan complete.pdf --pages-per-sheet 2 | jq '.sheets[] | {sheetNumber, pages: [.placements[].pageNumber]}'
```

Both `print-plan` and `print` accept 1, 2, 4, 6 or 9 pages per sheet, `--page-subset all|odd|even`, nine alignment positions, `--margin` or per-edge margins in points, and `--scale fit|actual|fill|custom` with `--custom-scale` from 1 to 1000 percent. Odd and even refer to the original page numbers within `--pages`.

Choose a queue and check the requested settings before sending a job. Preflight reports the destination, validation method and estimated paper use without submitting the document. Each command selects its route independently. With `--prefer-direct`, the print command tries direct IPP again even if preflight used the installed driver. Use `--require-exact` on both commands when substitutions are unacceptable.

```shell
officeimo workflow printers
officeimo workflow printers --capabilities "Office printer"
officeimo workflow print report.pdf
officeimo workflow print report.pdf --printer "Office printer" --pages 1-3 --pages-per-sheet 2 --copies 1 --duplex long --preflight
officeimo workflow print report.pdf --printer "Office printer" --pages 1-3 --pages-per-sheet 2 --copies 1 --duplex long
officeimo workflow print-job wait --printer "Office printer" --job Office_printer-42
```

`printers` returns the queues as JSON, with `name`, `isDefault` and `requiresOutputFile` for each. `--capabilities` returns the printer's media, default media, trays, duplex, color, collation, copies and resolutions, and `--paper-sources` returns only the `id` and `name` of each tray. `print` uses the default printer unless `--printer` names one, and returns the queue receipt with `printer`, `jobId`, `sheetCount`, `copies`, `deliveryFormat` and `ignoredSettings`. `print-job status|wait|cancel` returns the job's `state`, `isTerminal` and `stateReasons`. Add `--format text` to any of them for plain lines:

```shell
officeimo workflow printers | jq -r '.printers[] | select(.isDefault) | .name'
```

The returned job identifier confirms that the queue accepted the job, not that it printed. After an interrupted submission, check the queue before retrying. Windows file printers need `--output-file` naming a new local file. Windows uses the installed queue by default. Use `--prefer-direct` to try encrypted direct delivery first. On macOS and Linux the service uses CUPS, with command-line tools as a fallback.

`workflow print` also accepts JPEG and PNG files and documents that OfficeIMO converts to PDF. A setting the printer doesn't support is left out and reported; use `--require-exact` to refuse the job instead. Use `--require-encryption` to refuse unencrypted printer connections. Printer credentials are sent only over `ipps://` unless you add `--allow-unencrypted-credentials`.

## Redaction

Redaction is a reviewed, three-step workflow: plan the matches, decide which candidates to remove, then apply and verify. A recipe names the rules:

```json
{
  "schema": "officeimo.pdf.redaction.recipe.v1",
  "rules": [ { "name": "account-number", "kind": "Literal", "value": "Account: 123-45-6789" } ]
}
```

```shell
officeimo pdf redact plan contract.pdf --recipe redaction.recipe.json --evidence contract.plan.json > plan.json
```

The plan output contains `sourceSha256`, `recipeSha256` and a `candidates` list with ids and geometry, never the matched text. Record the decision for every current candidate:

```json
{
  "schema": "officeimo.pdf.redaction.decisions.v1",
  "sourceSha256": "<from the plan>",
  "recipeSha256": "<from the plan>",
  "approvedCandidateIds": [ "<candidate id>" ],
  "rejectedCandidateIds": []
}
```

```shell
officeimo pdf redact apply contract.pdf --recipe redaction.recipe.json --decisions contract.decisions.json --output contract-redacted.pdf --evidence contract-redacted.evidence.json
officeimo pdf redact verify contract.pdf --recipe redaction.recipe.json --decisions contract.decisions.json --output contract-redacted.pdf --evidence contract-verify.evidence.json
```

`apply` re-plans the exact source and recipe, removes only approved candidates and publishes after verification passes. Evidence files record rule names, hashes, counts and geometry, not the redacted text. Outputs, evidence and manifests can never replace the PDF, recipe, decisions or batch request, even with `--force`. Unknown JSON members are rejected, so a misspelled field fails instead of falling back to a default.

`pdf redact batch --request <batch.json>` runs a recipe over a folder through the `officeimo.pdf.redaction.batch-request.v1` contract. Redaction can use an OCR provider for image text with the same `--ocr-provider-assembly`, `--ocr-provider`, `--ocr-language` and `--ocr-option` options; `pdf redact providers` lists what a provider assembly registers. For protected input, `--password-env` supplies the owner password and `--output-password-env` the new AES-256 password when the output is re-encrypted.

## Related

- [PDF guide](/docs/pdf/) and [PDF security](/docs/pdf/security/)
- [Browser PDF workflows](/pdf/)
- [Scripting and CI](/docs/cli/scripting-and-ci/)
