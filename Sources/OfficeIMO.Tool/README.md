# OfficeIMO.Tool

<!-- mcp-name: io.github.EvotecIT/officeimo -->

OfficeIMO.Tool is the installable command-line interface for OfficeIMO document conversion, extraction, inspection, markup, output, intake, and MCP workflows.

Document work runs in the OfficeIMO packages, mainly HTML and PDF, Reader.All, Workflows and Markup. The tool has no conversion engine of its own, and it needs no browser or hosted service.

## Install

The tool needs the .NET 10 SDK or later to install and the .NET 10 runtime to run. The .NET 10 SDK includes that runtime; with a later SDK, install the .NET 10 runtime as well. NuGet delivers a ReadyToRun-compiled build for Windows, Linux (glibc and musl) and macOS on x64 and Arm64, so the first command spends much less time in the JIT compiler; a platform with no compatible build gets a portable one. The .NET 8 and 9 SDKs can't install it; version 3.6.2 was the last one they install.

Install it globally from NuGet when you want `officeimo` available from any directory:

```powershell
dotnet tool install --global OfficeIMO.Tool
officeimo --version
```

For a repository-pinned local tool, create or reuse a tool manifest:

```powershell
dotnet new tool-manifest
dotnet tool install OfficeIMO.Tool
dotnet tool run officeimo help
# The .NET SDK also resolves a manifest-local tool through this shorthand:
dotnet officeimo help
```

Update or remove a global installation with the standard .NET tool commands:

```powershell
dotnet tool update --global OfficeIMO.Tool
dotnet tool uninstall --global OfficeIMO.Tool
```

### Without .NET

[Releases on GitHub](https://github.com/EvotecIT/OfficeIMO/releases) after 4.1.0 also carry the command line as a native program for Windows and Linux on x64 and Arm64. It needs no .NET installation and starts faster than the NuGet tool, which matters most for scripts that start it once per document. Download the archive for your platform, unpack it into a folder of its own and put that folder on your `PATH`:

```shell
unzip officeimo-<version>-linux-x64.zip -d officeimo
./officeimo/officeimo --version
```

Compare the download with `officeimo-<version>-SHA256SUMS.txt`. The Windows programs are signed by Evotec. For the Linux ones, `gh attestation verify <archive> --repo EvotecIT/OfficeIMO` shows where they were built. Each archive also holds the licenses and a CycloneDX list of its components.

- The Linux builds need glibc 2.35 or later and the ICU libraries (`libicu`). Use the NuGet tool on Alpine and other musl systems, and on macOS.
- `--ocr-provider-assembly` loads a .NET assembly, which a native program can't do. Use the NuGet tool for it. All other commands are the same.

## Crystal, RDL and RDLC reports

```sh
officeimo report inspect RegionalSales.rdlc
officeimo report inspect Reports --find Orders --recurse
officeimo report inspect Before.rpt --compare After.rpt
officeimo report export RegionalSales.rdlc sales.pdf --data sales.json
officeimo report export Orders.rpt orders.pdf --saved-data --format-key-file crystal-format.key
```

For one file, `report inspect` returns JSON with the source hash, feature counts and a code for each output. `REPORT_DEFINITION_SUPPORTED` means the report can be saved in that format once it has rows.

`report export` writes PDF, XLSX, DOCX, HTML, RTF, CSV, JSON or XML, chosen by the output's extension. Rows come from `--data`, a JSON file with one array per dataset, or from `--saved-data`, the rows stored in a Crystal report. `--parameter Region=North` sets a parameter. An existing file is replaced only with `--force`. Queries never run.

Encrypted Crystal reports need the format's 16-byte key, which the tool doesn't include. `--format-key-file` names a file that holds it as 16 raw bytes or 32 hexadecimal digits. See [the format key](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Reporting.Crystal/README.md#the-format-key) and [what renders today](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Reporting/README.md#what-works-today).

For a local directory, `report inspect` returns a JSON array with each Crystal report’s relative path, matching names and blockers. Omit `--find` to include all names. Treat names as untrusted content. The `--compare` option lists changed properties in the second file without showing values. An empty array means no known changes. An `Unresolved` entry means at least one definition is incomplete.

The MCP tools `officeimo_inspect_report` and `officeimo_export_report` support single-file inspection and export. Set `OFFICEIMO_CRYSTAL_FORMAT_KEY_FILE` for the MCP server to let them read encrypted Crystal reports; the key never passes through the agent.

## MCP clients

`server.json` describes the local STDIO server as `io.github.EvotecIT/officeimo`, backed by the `OfficeIMO.Tool` NuGet package. Clients supply `OFFICEIMO_MCP_ALLOWED_ROOTS`. The [agent plugin](https://github.com/EvotecIT/OfficeIMO/tree/master/.agents/plugins/officeimo-document-tools) launches `dotnet dnx OfficeIMO.Tool@<package-version> mcp serve --stdio --yes` with .NET SDK 10.0.100 or later; the trailing flag accepts the pinned package download on SDKs that prompt, and older SDKs pass it through harmlessly to the MCP host.

Registry clients place the download-consent flag before the package argument. This route requires an SDK whose `dotnet dnx --help` lists `--yes`, qualified with SDK 10.0.113. Some other .NET 10 feature bands lack that option; use the plugin's explicit launcher above on those SDKs. The registry entry exposes the same bounded operations as the plugin.

## PDF asset extraction

```text
officeimo pdf extract-assets artwork.pdf --output-directory artwork-assets
```

The new folder contains images, embedded fonts, ICC profiles, page SVGs and matching HTML and JSON reports. The reports record image placement DPI, page boxes in millimetres, spot colorants and font subset status. Use `--preserve-image-format` to keep the standard image extraction behavior. The local MCP tool is `officeimo_extract_pdf_assets`.

Pass several input PDFs to write numbered subfolders in input order. Each PDF has its own reports and limits. The output folder appears after the whole batch succeeds.

## PDF copies and searchable scans

Create a separate PDF, split folder, or searchable scan with an explicit destination:

```text
officeimo pdf extract report.pdf --pages last,1-3 --output selected.pdf
officeimo pdf split report.pdf --pages-per-document 10 --output-directory report-parts
officeimo pdf decrypt protected.pdf --password-env PDF_OWNER_PASSWORD --output clear.pdf
officeimo pdf flatten report.pdf --output raster.pdf --acknowledge-raster-output --dpi 150
officeimo pdf optimize report.pdf --output optimized.pdf
officeimo pdf optimize scan.pdf --output upload.pdf --target-size 1MB
officeimo pdf optimize scan.pdf --estimate --image-quality medium
officeimo pdf sanitize report.pdf --output sanitized.pdf
officeimo pdf page-numbers report.pdf --output numbered.pdf --text "Page {n} of {total}" --pages 'all,!1'
officeimo pdf watermark report.pdf --output draft.pdf --text DRAFT --color red
officeimo pdf crop report.pdf --output cropped.pdf --margin 36
officeimo pdf protect report.pdf --output protected.pdf --open-password-env PDF_OPEN_PASSWORD --permissions-password-env PDF_OWNER_PASSWORD --deny printing,copying
officeimo pdf sign report.pdf --output signed.pdf --certificate signer.pfx --certificate-password-env CERTIFICATE_PASSWORD --reason Approved
officeimo pdf sign report.pdf --output signed.pdf --certificate signer.pfx --certificate-password-env CERTIFICATE_PASSWORD --page 2 --position bottom-right --image signature.png --timestamp-server https://timestamp.example.com
officeimo pdf repair damaged.pdf --plan
officeimo pdf repair damaged.pdf --output repaired.pdf
officeimo pdf convert-to-pdfa report.pdf --output report-archive.pdf --profile 3b --attachments refuse
officeimo pdf providers --ocr-provider-assembly ./providers/OfficeIMO.Ocr.Tesseract.dll
officeimo pdf ocr scan.pdf --output searchable.pdf --ocr-provider tesseract-cli --ocr-provider-assembly ./providers/OfficeIMO.Ocr.Tesseract.dll --ocr-language eng
```

Page selections retain order and repeated pages and support expressions such as
`last,1-3`, `odd`, and `all,!2`. The selected pages are resolved against the captured
input. Existing files or folders require `--force`; a source or folder containing
it cannot be the destination. Decryption requires the owner password in the named
environment variable. Other protected-document operations retain the PDF engine's
permission and signature policy.

`convert-to-pdfa` writes a PDF/A-2b copy by default; `--profile` selects `1b`,
`2b`, `2u`, `3b`, `3u`, `4` or `4f`. `--attachments remove|refuse` decides what happens
to embedded files that PDF/A-1, PDF/A-2 and PDF/A-4 cannot carry. The default is `remove`;
pass `--attachments refuse` when losing embedded files is not acceptable. Fonts the source does
not embed are substituted from installed fonts; repeat
`--font <family>=<file.ttf>` (with `:bold`, `:italic` or `:bold-italic` after the
family for other faces) to try your own faces first; each family you supply needs
a regular face. Add
`--font-substitution none` to use only those. A face is embedded only when its
glyph widths match the page and its licence allows embedding. For device CMYK
content, supply `--output-intent <profile.icc> --output-condition-identifier <id>`.
An encrypted source needs its owner password through `--password-env`. Standard
error lists every change, or every violation when the source cannot be converted,
one per line with its location and object number. The JSON result's `pdfA` report
keeps exact change and violation counts; its entries are trimmed to the output
budget, and `truncated` is `true` when any were left out. A refused conversion writes nothing and exits with `4`.

Page numbers and watermarks stay on one line and inside the page: long text gets
smaller, down to 6 points, or is refused. Numbering counts from the first page of
the document, also when `--pages` leaves some out. Text the standard fonts can't
write uses an installed font, which is embedded. Crop margins are points from the
page edges as displayed; the cropped content stays in the file, so use `redact` to
remove something for good.

`protect` writes an AES-256 encrypted copy. `--deny` takes `printing`, `copying`
and `changes` and needs a permissions password of its own; without
`--open-password-env`, anybody can open the copy. Screen readers keep access to the text, also when
copying is denied.

`sign` signs with a `.pfx` or `.p12` certificate and keeps earlier signatures valid,
so sign last: page numbers, watermarks, cropping, protection and repair refuse a
signed PDF, because the change would break its signature. The signature is invisible
unless you give `--page`, `--position` or `--image`. A visible one is a box of 200 by
64 points with the signer's name, reason, location and date, on page 1 at the bottom
right by default. `--position` takes `top-left` to `bottom-right`, or the distance
from the left and top edges in points, such as `72,600`.

`--timestamp-server` adds a trusted timestamp from the RFC 3161 server you name. It is
the only network call, and sends a hash of the signature, not the document. Nothing is
written when the server fails or this computer doesn't trust its certificate.

`repair` refuses a PDF that isn't damaged; `repair --plan` reports whether a repair
is needed and possible without writing a file.

Flattening copies rendered appearances. Native text, forms, links, signatures,
and attachments are omitted, so `--acknowledge-raster-output` is required.
The managed renderer's fidelity limits still apply. Searchable OCR adds a text
layer to the source pages; confidence does not certify recognition accuracy.

The tool includes no OCR executable or model. Supply a trusted optional provider
deployment with its managed dependencies. `OfficeIMO.Ocr.Tesseract` registers
`tesseract-cli` and uses a separately installed Tesseract executable. Repeated
`--ocr-option key=value` entries configure the provider; executable/model paths
are chosen by the invoking host. See the [Tesseract provider options](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Ocr.Tesseract/README.md#optional-provider-catalog).

These commands emit bounded JSON containing status, artifact paths/counts/bytes,
and diagnostic codes. Document text, recognized words, passwords and provider
messages are excluded. Defaults limit selection to 10,000 pages or split parts,
input to 256 MiB, output to 512 MiB, and raster work to 25 million pixels per page.
Use the `--max-pages`, `--max-input-bytes`, `--max-output-bytes`, and
`--max-pixels-per-page` options within the ranges listed by `officeimo pdf --help`.

## Access databases

```shell
officeimo access inspect inventory.accdb
officeimo access convert inventory.accdb --output inventory.mdb --dry-run
officeimo access convert inventory.accdb --output inventory.mdb
officeimo access edit inventory.accdb --changes edits.json --output revised.accdb --dry-run
officeimo access edit inventory.accdb --changes edits.json --output revised.accdb
officeimo access export-table inventory.accdb --table Items --output items.xlsx
officeimo access export-attachments inventory.accdb --table Assets --column Files --output-directory attachments
officeimo access compare original.accdb edited.accdb --table Items
```

The commands leave the input database unchanged. Conversion writes a new file in the other format. Use `--dry-run` to assess the mapping without creating a file. The JSON result includes `supported`, `written`, `hasLoss` and `diagnostics`. Unsupported mappings return a nonzero exit code. For a table-only database, `--allow-loss` can accept reported omissions of field captions or descriptions. Other unsupported features still block conversion.

For `edit`, supply a UTF-8 array of up to 10,000 row changes (1 MiB total). Use an Int32 primary key and scalar field values. Omit `values` for deletion. This example changes a value in the Items table and inserts a related row in the Orders table.

```json
[
  { "table": "Items", "operation": "update", "key": 1, "values": { "Name": "Desk" } },
  { "table": "Orders", "operation": "insert", "key": 4, "values": { "ItemId": 1 } }
]
```

All changes must validate together. Review the dry run and use a new output path in the source format. In MCP, call `officeimo_edit_access` with `path`, `outputPath` and the array as an `editsJson` string. Review the batch and counts with the user, then repeat with the returned `previewToken`. Changes to the database, destination or edits require another preview. Use `officeimo_export_access` for table or attachment exports within authorized roots.

Inspection, comparison and exports open the input read-only. Inspection inventories decoded application objects and observed dependencies. Comparison reports inventory changes and can also report added, removed, or modified keys for a selected table with a compatible single-column primary key. A completed comparison exits with code 0 even when it finds changes.

Choose a new CSV or XLSX path for a local scalar table. CSV escapes formula-like text and represents both null and empty text as blank fields. XLSX writes strings as literal cells on the Data worksheet. It also writes integers and decimals wider than 15 significant digits and dates before 1900 or with submillisecond precision as text. Use attachment export for a qualified attachment column. It creates a new directory with generated filenames and reports each file's name, byte count and hash.

Use `--max-rows` to limit selected table scans and `--max-attachment-bytes` to limit the total decoded attachment bytes. Each input defaults to a limit of 64 MiB and 16,384 physical pages. An explicit `--max-input-bytes` sets the byte limit and adjusts the page allowance. The JSON result goes to standard output. Run `officeimo access --help` for the available options.

## OneNote attachments

```shell
officeimo onenote extract-files Notes.one --output-directory attachments
officeimo onenote extract-files "Notebook/Open Notebook.onetoc2" --output-directory attachments --include all
officeimo onenote extract-files Notebook.onepkg --output-directory attachments --include attachments,images --max-file-bytes 104857600
```

The command reads a section (`.one`), a notebook table of contents (`.onetoc2`) with the sections in its folder, or a notebook package (`.onepkg`), and never changes it. Attachments are written by default; `--include` takes `attachments`, `images`, `media` or `all`. Each file is written as `<sha256><extension>`, so a file attached on several pages is stored once and files already in the folder are kept. Files over `--max-file-bytes` (512 MiB by default) and files whose content is not stored in the section are listed with a skip reason.

The JSON result uses the `officeimo.onenote.extract-files.v1` schema. It lists each file's kind, recorded name, original path, media type, size, SHA-256, output name and path, section and page title, and totals for found, written, skipped and unique files. `--format text` prints one line per file. The `officeimo_extract_onenote_files` MCP tool takes the same choices.

## Invoice workflows

Invoice commands return versioned JSON with separate model, mapping and standards
results. Inspecting an invoice can succeed while reporting invalid model data;
`validate` returns a failure exit code for those errors. Schema and business-rule
statuses remain `NotRun` unless standards validation is explicitly configured.

```powershell
officeimo invoice inspect invoice.xml
officeimo invoice validate invoice.xml

# Replace existing source headers while retaining XML extensions.
officeimo invoice edit invoice.xml --output invoice.edited.xml `
    --number INV-002 --issue-date 2026-09-30 --buyer-reference BUYER-002

# Convert with an explicit, pinned target contract.
officeimo invoice convert invoice.xml --output invoice.ubl.xml `
    --release En16931_1_3_16 --syntax Ubl --profile En16931

# Create a hybrid invoice with Polish labels and an embedded font.
officeimo invoice hybrid invoice.xml --output invoice.pdf `
    --release FacturX_1_09_2_Zugferd_2_5_2 --syntax Cii --profile En16931 `
    --language pl-PL --font ./fonts/InvoiceFont.ttf `
    --columns Item,Quantity,Unit,NetPrice,Vat,NetAmount `
    --unit-display Description --payment-display Description `
    --modern --compact-details --page-identity

officeimo invoice batch validate first.xml second.xml --max-items 100 --stop-on-failure

# Validate exact source bytes with pinned authority artifacts and the Saxon runner.
officeimo invoice validate invoice.xml --standards-release En16931_1_3_16 `
    --rule-bundle ./rules/xrechnung.zip --saxon-jar ./saxon/saxon-he-12.10.jar
```

`render` creates a separate presentation PDF; `hybrid` embeds the captured CII XML.
An explicit target is required for conversion and rendering. Unmapped source data
and unsupported target fields block those operations. `--allow-profile-loss` permits only
the documented reductions of lower Factur-X profiles and returns warnings for
them. XML standards validation does not certify the PDF's archival conformance.

`edit` accepts `--number`, `--issue-date`, `--due-date`, `--buyer-reference` and
`--payment-reference`; dates use `yyyy-MM-dd`. It replaces existing unique
plaintext fields and retains other XML content. Signed XML and unsupported date
representations are blocked. It retains the input syntax/profile and accepts no
target options. A successful edit can report model or mapping errors; inspect
those JSON findings and request standards validation when required. Requested
standards stages must pass on exact edited bytes before publication. Use
`batch edit` to apply the same captured replacements to several inputs.

File outputs are created atomically and never overwrite existing files. Batch
writing uses `--output-directory`, naming each output `<input-stem>.invoice.xml`
or `<input-stem>.invoice.pdf`. All inputs and destinations are checked before
execution; colliding or existing destinations fail before any output is created.
Batch publication is per item. Limits default to 256 inputs, 64 MiB of combined
input and 64 MiB of returned artifacts. `--max-input-bytes` and
`--max-output-bytes` change those combined budgets; each XML input remains limited
to 16 MiB. For the pinned authority downloads and runtime requirements, see the
[standards validator guide](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Invoicing/README.md#validate-against-xsd-and-schematron).

## File batches and printing

DOC conversion blocks known legacy import loss by default; `--allow-legacy-loss` explicitly accepts the reported reductions. TXT conversion treats HTML and Markdown as literal text, detects Unicode BOMs and otherwise uses strict UTF-8. Use `--text-encoding` and `--tab-size` for explicit text settings. The adapter's diagnostics remain on standard error.

Batch conversion uses the existing executable workflow catalog and the structured-data routes. PDF routes include DOC, DOCX, TXT, XLSX, PPTX, HTML, Markdown, RTF, Draw, DjVu and Publisher; data targets are `json`, `jsonl`, `yaml`, `toml`, `xml`, `csv`, `tsv` and `xlsx`. `--route <id>` selects one route and, without `--target`, its target. Files without an eligible route are skipped and counted on standard error; `--verbose` lists them, and the report always does. Checkpoints are optional. Resolve relative paths from the directory where the command runs:

```powershell
officeimo workflow batch --input-directory ./Documents --output-directory ./PDF
# Enable durable checkpoints; rerun to verify and reuse completed artifacts.
officeimo workflow batch --input-directory ./Documents --output-directory ./PDF --checkpoint ./PDF-State
officeimo workflow batch --input-directory ./Documents --output-directory ./PDF --checkpoint ./PDF-State --retry-failed
# Explicit files and other existing conversion targets use the same command.
officeimo workflow batch report.pdf appendix.pdf --output-directory ./HTML --target html
officeimo workflow batch --input-directory ./config --output-directory ./json --route toml-json

officeimo workflow printers
officeimo workflow printers --capabilities "Office printer"
officeimo workflow print report.pdf
officeimo workflow print report.pdf --printer "Office printer" --pages 1-3 `
  --pages-per-sheet 2 --copies 1 --duplex long
officeimo workflow print proposal.docx --printer ipp://printer.local/ipp/print
officeimo workflow print-job wait --printer "Office printer" --job Office_printer-42 --timeout 300
officeimo workflow print-plan report.pdf --pages-per-sheet 6 --page-subset odd `
  --scale custom --custom-scale 40 --alignment bottom-right --margin 18 `
  --margin-left 24 --margin-right 24 --color grayscale
```

Ordinary batches accept `--conflict fail|rename|replace`. Checkpoint jobs require `fail` and separate source, output and state trees. Changed completed inputs/settings/resources, altered or missing outputs and existing outputs without a verified receipt require inspection. Concurrency and execution budgets can change without discarding verified artifacts. Item failures produce a nonzero exit code. See [the batch contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.workflows-guide.md#optional-checkpoints) for resource limits, diagnostics and recorded-artifact reuse across compatible engine updates.

`print` accepts PDF and every format the conversion catalog turns into PDF; other formats are converted in memory and conversion warnings are written to standard error. Without `--printer`, the job goes to the default printer. `--printer` takes an installed queue name or an `ipp://` or `ipps://` printer URI. IPP printers and CUPS queues receive vector PDF where they accept it, and otherwise PWG raster, Apple raster or PCLm, whichever they list first; CUPS queues are reached over IPP at the local scheduler, with `lp` as the fallback. Named Windows printers use the installed queue by default. Supported vector pages use XPS. Use `--prefer-direct` to try encrypted direct PDF delivery first, or name an explicit URI. Use `--preflight` to validate settings without sending the document, `--require-exact` to refuse a job whose settings the printer does not support and `--require-encryption` to refuse unencrypted printer connections. Grayscale jobs (`--color grayscale`) go as vector PDF with `print-color-mode=monochrome` to IPP printers and IPP-reached CUPS queues that list it, and as gray raster otherwise; `--raster-grayscale` always sends gray raster, so the printout matches the preview exactly. Raster delivery uses up to `--dpi` (300 by default). Without `--paper`, sheets use the printer's default media. Settings the printer ignored are written to standard error. `--finishing` (comma-separated, such as `staple-top-left,punch`), `--quality draft|normal|high`, `--media-type <id>` and `--borderless` are checked against the printer before anything is sent. `printers --capabilities <printer>` lists media, trays, duplex, color, collation, copies, resolutions, finishings, qualities, media types, custom and roll size ranges, borderless support and document formats; `printers --paper-sources <printer>` lists only the trays; `printers --status <printer>` reports whether the printer is idle, processing or stopped, and why. For printers that ask for a password, `printers`, `print` and `print-job` accept `--printer-user <name>` with `--printer-password-env <variable>`; credentials are sent only over `ipps://` unless `--allow-unencrypted-credentials` is set. `--trust-certificate <sha256>` trusts a self-signed `ipps://` printer certificate; the error for an untrusted one shows its fingerprint. Windows file printers require `--output-file` naming a new local file.

The returned job identifier proves queue acceptance; physical delivery is unconfirmed. `print-job status|wait|cancel --printer <printer> --job <id>` reads the job's state (Pending, Held, Processing, Stopped, Canceled, Aborted, Completed or Removed), waits up to `--timeout` seconds (300 by default) for it to finish, or cancels it. After an interrupted submission, check the queue before retrying.

`print-plan` and `print` read the password of an encrypted PDF from the environment variable named by `--password-env`, never from the command line. Printing permissions stay enforced: a document that denies printing, or a wrong password, fails before anything is submitted.

Both `print-plan` and `print` accept 1/2/4/6/9 pages per sheet, `--page-subset all|odd|even`, nine-position `--alignment`, and per-edge point margins (`--margin-left`, `--margin-top`, `--margin-right`, `--margin-bottom`). Odd/even refers to original document page numbers within `--pages`. `--scale custom --custom-scale <percent>` uses 1–1000 percent of source physical size and clips overflow. `--color grayscale` previews the sheets in grayscale and prints them in grayscale; `--color color` retains source colors, subject to the device's capabilities. Layout margins do not remove printer hardware margins.

## Saved conversion jobs

Save reviewed batch settings without executing them, inspect the plan, then run
the same local job from any working directory:

```text
officeimo workflow batch --input-directory ./documents --output-directory ./pdf --checkpoint ./conversion-state --save-job ./monthly.officeimojob.json
officeimo workflow job plan ./monthly.officeimojob.json
officeimo workflow job run ./monthly.officeimojob.json --format ndjson
officeimo workflow job run ./monthly.officeimojob.json --retry-failed
```

Paths inside the job resolve against its file location. Saving captures portable
settings and never reads secret values or converts files. Unknown schema versions,
unknown fields and unsupported renderer settings are rejected. A plan reports
selection, destinations and collisions without writing outputs or checkpoints;
execution revalidates current inputs. Registered iWork routes use the host's
ordinary batch registration; checkpoints still require supported built-in routes.

Use `--source-password-env NAME` and `--pdf-password-env NAME` for runtime secret
references. Saved jobs never contain password values. PowerShell runs the same
definition with `Convert-OfficeDocument -JobPath ./monthly.officeimojob.json`.
Studio's local-folder workbench loads source-folder jobs that target PDF using
automatic route selection and have no password references. Use the CLI or
PowerShell for explicit-file lists, other targets, fixed conversion routes or
jobs with password environment-variable references.

Ordinary `workflow batch` keeps its aggregate JSON default. `--format json`
adds a versioned per-file report, bounded to 10,000 retained items and 16 MiB of
serialized item data, with an explicit truncation marker. `--format ndjson`
streams each item and a final summary. Saved-job execution defaults to the
versioned JSON report. Human diagnostics stay on stderr. A batch with no selected
conversions fails unless `--allow-empty` explicitly accepts that outcome; partial
failures and cancellation keep their failure/cancellation exit codes and retain
already published outputs.

If discovery or its file budget stops a run after earlier files complete, the
final report retains those item outcomes and includes `summary.failureSummary`.
The command fails even when no individual conversion failed; JSON and NDJSON
still include the terminal summary.

See the [complete job examples](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Workflows/Examples/ConversionJobs/README.md)
for expected results and checkpoint retry instructions.

Retain a readable attempt independently of checkpoint state by choosing a new
report path outside the input, output and checkpoint trees:

```text
mkdir runs
officeimo workflow job run ./monthly.officeimojob.json --report ./runs/first.json
officeimo workflow job report ./runs/first.json
officeimo workflow job run ./monthly.officeimojob.json --retry-failed --report ./runs/retry.json
```

The report parent folder must exist. Existing report files are preserved. Each
attempt records the saved definition's fingerprint, timing, aggregate outcome
and bounded per-file results. Inspection never runs the job or opens its referenced
files. A report left by an exited writer appears as interrupted; a live writer
remains running. Reports describe past observations. The normal source, output
and checkpoint checks still determine whether an artifact can be reused.

If report creation fails, conversion does not start. If final recording fails
after conversions, the command reports the recording error and returns failure
while retaining completed outputs and their conversion counts. Use a separate
report filename for each attempt rather than replacing earlier evidence.

## Verified Outlook mailbox migration

Plan a local PST export, migrate it to a new Thunderbird mailbox bundle, then reopen the result against its manifest.

```text
officeimo mailbox plan ./Archive.pst ./Migrated
officeimo mailbox migrate ./Archive.pst ./Migrated
officeimo mailbox verify ./Migrated
```

Planning checks the source catalog and destination without writing files or reading message payloads. The migration
stages its output and publishes the bundle after verification. The JSON result reports whether it published and
how many items it inspected, wrote, or skipped. Publication is refused when known loss would occur; add
`--allow-loss` to accept and report it.

After an interruption, use `migrate --resume` if the checkpoint directory reported by `plan` or the published
bundle exists. Reuse the same source, destination, `--allow-loss`, and `--max-items`. Keep the checkpoint
until the migration completes. If both the checkpoint and destination are absent, rerun `migrate` without
`--resume`. The verification command checks the published bundle against its manifest and returns exit code 1
when reconciliation fails.

## Common workflows

```powershell
# Office documents to PDF
officeimo convert report.docx report.pdf
officeimo convert archive.doc archive.pdf
officeimo convert report.txt report.pdf --text-encoding utf-8 --tab-size 4
officeimo convert workbook.xlsx workbook.pdf
officeimo convert deck.pptx deck.pdf

# Draw pages to PDF, with source page sizes and explicit layer/loss choices
officeimo convert diagram.odg diagram.pdf
officeimo convert diagram.fodg diagram.pdf --diagram-layers screen
officeimo convert diagram.odg diagram.pdf --require-no-loss

# OpenDocument, email, EPUB and Visio to PDF
officeimo convert report.odt report.pdf
officeimo convert budget.ods budget.pdf
officeimo convert slides.odp slides.pdf
officeimo convert message.eml message.pdf
officeimo convert message.msg archive.pdf --text-only
officeimo convert book.epub book.pdf
officeimo convert diagram.vsdx diagram.pdf

# PDF to EPUB, with automatic layout or one image per page
officeimo convert guide.pdf guide.epub
officeimo convert scans.pdf scans.epub --epub-layout fixed-layout

# Markdown, HTML, RTF and ODT to Word, and Office to OpenDocument and back
officeimo convert notes.md notes.docx
officeimo convert page.html page.docx
officeimo convert letter.rtf letter.docx
officeimo convert report.docx report.odt
officeimo convert report.odt report.docx
officeimo convert workbook.xlsx workbook.ods
officeimo convert deck.pptx deck.odp

# DjVu scans to searchable PDF, using existing text layers
officeimo convert book.djvu book.pdf
officeimo convert scan.djv scan.pdf --require-no-loss

# Convert Apple ZIP files or local directory packages through shared workflows
officeimo convert document.pages document.docx
officeimo convert budget.numbers budget.xlsx
officeimo convert presentation.key presentation.pptx
officeimo convert document.pages document.pdf

# Structured data between JSON, JSON Lines, YAML, TOML, XML, CSV, TSV and XLSX
officeimo convert settings.yaml settings.json
officeimo convert settings.json settings.toml --require-no-loss
officeimo convert settings.json5 settings.yaml   # .jsonc and .json5 are read, not written
officeimo convert response.json items.csv --select data.items --columns id,name,address.city
officeimo convert people.json people.xml --root-name people
officeimo convert budget.xlsx budget.json --sheet Summary --range A1:D20

# CSV or TSV to a typed workbook, and the first worksheet back to CSV
officeimo convert people.csv people.xlsx
officeimo convert budget.xlsx budget.csv

# Write numbers, dates and chart labels for a language
officeimo convert budget.xlsx budget.pdf --culture pl-PL
officeimo convert people.json people.csv --culture de-DE

# Export saved Jupyter notebook results as a PDF or standalone Markdown
officeimo convert analysis.ipynb analysis.pdf
officeimo convert analysis.ipynb analysis.md

# Import Quarto, R Markdown, Deepnote, or Zeppelin as Jupyter or PDF
officeimo convert analysis.qmd analysis.ipynb
officeimo convert analysis.zpln analysis.pdf

# Extract other documents to Markdown or JSON through OfficeIMO.Reader
officeimo convert workbook.xlsx workbook.md
officeimo convert report.docx report.json
officeimo read settings.yaml --target json --output settings.reader.json

# Extract to standard output or a file
officeimo read report.docx --target markdown
officeimo read report.docx --target markdown --output report.md

# Return a compact JSON inspection result
officeimo inspect deck.pptx

# List a split ZIP in volume order and verify one member
officeimo archive list backup.z01 --volume backup.z02 --volume backup.zip
officeimo archive verify backup.part1.rar --volume backup.part2.rar --ordinal 0
officeimo archive extract bundle.7z --output-directory unpacked --entry notes/readme.txt

# Read an encrypted archive using a password already set in the environment
officeimo archive verify private.7z --password-env OFFICEIMO_ARCHIVE_PASSWORD

# Read a prefixed ZIP with an explicit size limit
officeimo archive list wrapped.zip --max-prefix-bytes 262144

# Inspect and convert tabular data without loading an editable workbook
officeimo tabular sheets workbook.xlsx
# schema prints each column's type as string, integer, number, boolean or datetime
officeimo tabular schema workbook.xlsx --sheet Data
officeimo tabular convert input.csv output.xlsx
officeimo tabular convert workbook.xlsb output.tsv --sheet Data
officeimo tabular convert pipe-delimited.csv output.csv --delimiter '|' --output-delimiter ','

# Query YAML, JSON (also .jsonc and .json5) and TOML with one path grammar
officeimo query deployment.yaml 'spec.template.spec.containers[*].image'
officeimo query Cargo.lock "package[?(@.name == 'serde')].version" --input-format toml --format json

# Analyze embedded Word images without writing a file
officeimo workflow optimize-images input.docx --analyze

# Optimize a separate Word copy, or choose a .pdf output
officeimo workflow optimize-images input.docx --output optimized.docx --mode both --dpi 144 --quality 85

# Process an explicit batch; each output is independently staged and reopened
officeimo workflow optimize-images first.docx second.docx --output-directory optimized --target pdf --mode both

# Export selected PDF pages to validated images
officeimo workflow export-pages report.pdf --output-directory .\report-pages --pages 1-3,last --image-format png

# Assemble an ordered PDF from files, folders, images, and archive bundles
officeimo workflow assemble cover.png report.docx appendices .\attachments.zip --output complete.pdf

# Inspect print-sheet placement without requiring a platform printer driver
officeimo workflow print-plan complete.pdf --paper A4 --pages-per-sheet 2 --scale fit

# Workflow commands other than batch write versioned JSON; --format text prints a summary
officeimo workflow print-plan complete.pdf --format text

# Inspect or assess provenance with versioned JSON output
officeimo provenance inspect report.docx
officeimo provenance assess page.html

# Remove selected, structurally valid carriers through the owning format package
officeimo provenance remove report.docx --output report.cleaned.docx

# Sign a resized picture and keep the Content Credential of the original
officeimo provenance sign small.jpg --output signed.jpg --certificate signer.pfx --certificate-password-env SIGNER_PASSWORD --parent original.jpg --action resized

# Plan and apply source-bound PDF redactions through reusable JSON contracts
officeimo pdf redact providers --ocr-provider-assembly ./providers/MyOcr.Provider.dll
officeimo pdf redact plan contract.pdf --recipe redaction.recipe.json --evidence contract.plan.json
officeimo pdf redact apply contract.pdf --recipe redaction.recipe.json --decisions contract.decisions.json `
    --output contract-redacted.pdf --evidence contract-redacted.evidence.json `
    --ocr-provider my-provider --ocr-language en --ocr-option model=document
officeimo pdf redact batch --request redaction.batch.json
```

The positional destination is optional for supported Office and Draw inputs to PDF conversion. When omitted, the tool writes a sibling `.pdf` file. `--output <path>` remains available for scripts that prefer named options.

When both files are data formats, `convert` runs the structured-data route and reports each loss on standard error; `--require-no-loss` refuses to publish lossy output. `--select`, `--columns`, `--root-name`, `--sheet` and `--range` set the row path, the table columns and their order, the XML root name, and the XLSX worksheet and range.

`--culture <name>` formats the numbers, dates and chart labels a route writes as text, for example `--culture pl-PL`. Without it they keep the route's default format. It applies to PDF output from Excel, PowerPoint, ODS, ODP, Markdown, notebooks, email and Project files; to HTML, Word and PowerPoint reports from Project files; to Markdown, HTML and Word output from notebooks; to iWork documents except Numbers to XLSX; and to CSV and TSV data, whose numbers and dates are also read with it. Dates written to CSV and TSV stay in ISO format, such as `2026-12-31T00:00:00`, so they can be read back exactly. An unknown name, or a route that keeps typed values or copies the source text, such as DOCX to PDF, is refused with exit code 2. `officeimo workflow batch --culture <name>` applies it to the files whose route uses it, and a saved job keeps the name. In the MCP tool `officeimo_convert`, pass `culture`.

Markdown destinations, and JSON destinations for sources without a data route, are semantic Reader projections rather than fixed-layout renderings. They use the same handlers as `officeimo reader read` and support every input format reported by `officeimo reader capabilities`. For the Reader JSON of a data file, use `officeimo read <file> --target json`.

`officeimo reader read` accepts iWork directory bundles with `.pages`, `.numbers`, or `.key` extensions as individual documents. Folder discovery also keeps each bundle intact. Export files and asset directories must be outside the source bundle; reported size and content hashes describe the bounded captured package. These Reader outputs are semantic extraction, with the same rendering limits as other Reader routes.

Apple-to-OOXML and Apple-to-PDF conversion accept ZIP files and local directory packages and returns JSON with typed fidelity diagnostics, producer/projection facts, source snapshot SHA-256, coverage, and publication status. Defaults reject partial editable reconstruction and previews without known complete coverage. Use `--iwork-mode auto|editable|visual`, `--allow-partial`, `--allow-incomplete-preview`, and `--normalize-worksheet-names` only when those acceptance choices fit the task. `--max-input-bytes` and `--max-output-bytes` bound conversion. Directory-package checksums describe a private transport ZIP, identified by `snapshotKind = DirectoryPackage`. Root replacement and changes to file membership or content prevent publication. The destination must be outside the source package and separate from its members. Native permission-scoped directory intake remains outside this local-filesystem contract. PDF requires complete editable reconstruction and retains both source and PDF-stage evidence. To choose a Keynote PDF layout, pass `--keynote-pdf-layout notes` for notes pages or `--keynote-pdf-layout slides` to omit speaker notes with a diagnostic. Previews, partial editable output, and other unaccepted PDF omissions prevent publication.

All `convert`, `read`, `reader` and `agent convert` destinations are protected from accidental replacement. Pass `--force` explicitly when an existing output file should be replaced.

## Export folders with a report

```sh
officeimo reader folder ./documents --output-directory ./extracted --target json --continue-on-error
```

`--target` selects the files written to the output directory. The command writes
each readable file as soon as it is done, so a damaged file or an interruption
never costs the finished ones. Failed files are named on stderr and the command
returns exit code 5. There is no file limit unless you set `--max-files`; a
warning tells you when it leaves files out.

To continue an interrupted export, run the same command with `--skip-existing`.
It reads only the files that have no output yet. An output is skipped because it
exists, so use `--force` instead when sources changed.

With `--continue-on-error`, the command applies the tighter limits for untrusted
files and writes an `officeimo.reader.folder-report.v1` JSON report to stdout. The report
lists skipped inputs, incomplete extraction, and per-file read or output errors.

Output and asset roots must be outside the input tree, and planned destinations
must be distinct. An unsafe root or a collision between planned destinations
stops the batch before per-file export. The command returns exit code 6 and
writes the error on stderr only.

## Command areas

- `officeimo invoice` inspects, validates, converts and renders CII/UBL invoices through the shared invoice workflows, individually or in bounded batches.

- For Microsoft Project, run `officeimo convert Delivery.mpp Delivery.xml` to export Project XML or `officeimo convert Delivery.mpp Delivery.xlsx` for four tables of stored values and a sheet of transfer notes. For a Gantt report with stored dates run `officeimo convert Delivery.mpp Delivery.pdf` or use `.html`, `.docx` or `.pptx` as the output extension. MPT and MPX inputs support the same targets. MPX stores a symbol without a currency code. Supply the code for XML export with `officeimo convert Plan.mpx Plan.xml --project-currency EUR` or the MCP option `projectCurrencyCode`. Use `officeimo convert Delivery.xml Copy.mpp` to create an MPP14 file from representable Project XML. For an older generation, use `officeimo convert Delivery.xml Copy.mpp --project-format mpp12`. The MCP tool `officeimo_convert` accepts the same choice in `projectFormat`. Supported values are `mpp14` (default), `mpp12`, `mpp9` and `mpp8`. Native creation stops on any fidelity loss. Project 98 application readback remains unverified. Review export warnings before using XML for interchange.
- `officeimo convert` selects a route from the shared conversion catalog by input and output extension and runs it through the same registration as `OfficeIMO.Workflows` and the `officeimo_convert` MCP tool. `officeimo convert --help` lists the routes; the [conversion route catalog](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/conversion-routes.md) marks them in its Hosts column. Markdown and JSON destinations use OfficeIMO.Reader. Email PDF renders the styled message (subject, sender, recipients, date, HTML or plain body, inline images and the attachment list) through the HTML-to-PDF engine; `--text-only` writes the Reader text projection instead.
- `officeimo read` is a shortcut for `officeimo reader read`; `--target markdown|json` chooses the document format.
- `officeimo inspect` is a convenient alias for `officeimo agent inspect`.
- `officeimo mailbox` plans, runs, resumes and verifies offline PST migrations to Thunderbird Local Folders.
- `officeimo tabular` lists workbook sheets, reports reader schemas, and converts CSV, TSV, XLSX, XLSB, or XLS tabular data.
- `officeimo access` [inspects, edits, converts, exports and compares native Access databases](#access-databases).
- `officeimo onenote extract-files` [writes the files embedded in OneNote sections and notebooks](#onenote-attachments) to a folder.
- `officeimo query` selects values from YAML, JSON, or TOML files with wildcards, recursive descent, and filters, and prints each match's path and line and column as text or JSON.
- `officeimo workflow` exports PDF pages, assembles mixed document sources, and creates deterministic print-sheet plans.
- `officeimo pdf redact` plans, applies, verifies, and batch-runs source-bound PDF redaction recipes with privacy-safe JSON evidence. `batch --request` accepts the strict `officeimo.pdf.redaction.batch-request.v1` file-set contract, preserves deterministic relative-path ordering, and supports atomic-all or continue-per-item publication. Framework-dependent tool builds load optional provider assemblies only from explicit `--ocr-provider-assembly` paths and select one with `--ocr-provider`; NativeAOT hosts must register a statically linked provider through `OcrEngineCatalog`. The default tool still includes no OCR runtime or model. Use `--ocr-language`, `--ocr-min-confidence`, and repeated `--ocr-option key=value` values for non-secret configuration. Passwords are accepted only through named environment variables, and provider credentials should remain behind environment or secret-store references. Output, evidence, and manifests can never replace the PDF, recipe, decisions, or batch-request input, even with `--force`; zero-area verification of re-encrypted output accepts `--expected-output-sha256` from prior apply evidence. Signing a derivative remains an API-host responsibility because the CLI does not construct external signers.
- `officeimo provenance` discovers format owners and runs bounded inspect, assess, sign, selective-remove, and batch workflows with versioned JSON or readable text output.
- `officeimo hidden-data` inspects and removes metadata, comments, hidden content and provenance from Word, Excel and PowerPoint files before sharing.
- `officeimo accessibility` checks Word, Excel and PowerPoint files for accessibility issues and writes JSON, SARIF 2.1.0 or text.
- `officeimo html` converts HTML or MHTML to PDF and reports renderer capabilities.
- `officeimo reader` extracts individual documents or folders as Markdown or JSON and reports supported formats.
- `officeimo markup` parses, validates, emits, previews, and exports OfficeIMO Markup.
- Validate configuration with `officeimo config validate values.yaml --schema values.schema.json --format json`. YAML streams report every document in order. TOML, `.json`, `.jsonc` and `.json5` files validate too, and the schema and patch files can use any of the three JSON extensions. Preview a JSON Patch with `officeimo config patch values.yaml --patch scale.json --schema values.schema.json`. Add `--write` to save the patched file after validation succeeds. A write fails if the input changed while the command was running. Use `--merge` for JSON Merge Patch. YAML patch pointers address the first document.
- `officeimo yaml lint` checks YAML files and folders against yamllint-style rules (text or `officeimo.yaml.lint.v1` JSON, exit code 1 on errors), and `--fix` applies the safe fixes, changing only the repaired lines. `officeimo yaml format` rewrites files in one layout (`--indent`, `--sequences`, `--quotes`, `--line-ending`), with `--write` to replace them and `--check` for CI. Files keep their encoding and byte-order mark.
- `officeimo agent` returns bounded JSON for inspection, search, selected fetch, conversion, and capability discovery.
- `officeimo mcp serve --stdio` exposes the compact agent operations to MCP clients.

Run `officeimo help` or append `<area> --help` for the complete command contract. `officeimo help --format json` prints the same commands, usage lines, options, formats and exit codes as one JSON document (schema `officeimo.tool.commands.v1`) for scripts and documentation generators.

Workflow output is protected from accidental replacement. Pass `--force` to replace an
existing image folder or assembled PDF. Assembly preserves caller source order, expands
folders and ZIP entries in deterministic path order, and applies bounded archive entry,
size, and compression checks before publication. Supported explicit inputs are PDF, DOCX,
XLSX, PPTX, HTML, common raster image formats, folders, ZIP, 7z, single-volume
RAR5 and supported TAR bundles.

## Hidden data before sharing

```powershell
# Report properties, comments, hidden content, image metadata and provenance without changing the file
officeimo hidden-data inspect .\proposal.docx

# Write proposal.cleaned.docx with the default categories; provenance is reported and kept
officeimo hidden-data remove .\proposal.docx

# Also remove Content Credentials and AI-source declarations, and accept tracked changes
officeimo hidden-data remove .\proposal.docx --output .\shared.docx --force --kinds default,provenance --tracked-changes accept

# Drop only the AI-generated declaration and keep the Content Credentials
officeimo hidden-data remove .\poster.docx --kinds default,provenance --keep-provenance c2pa
```

Output uses the `officeimo.hidden-data.result.v1` schema from `OfficeHiddenDataReportSerializer`, with one finding per item, its outcome and its scope. Inputs are Office, Visio, OpenDocument, EPUB and image files. `--kinds` takes `default`, `all` or category names such as `provenance`, `hidden-content` and `image-metadata`. Removal never changes the input and refuses to invalidate a signature unless `--remove-invalidated-signatures` is given. The `officeimo_inspect_hidden_data` and `officeimo_remove_hidden_data` MCP tools take the same choices. The [hidden data matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.hidden-data-support-matrix.md) lists every category.

## Accessibility checks

```powershell
# Report findings as JSON; exit code 1 when there are errors
officeimo accessibility .\Budget.xlsx

# Strict profile, SARIF for code-scanning tools, and fail on warnings too
officeimo accessibility .\Deck.pptx --strict --fail-on-warnings --format sarif --output .\Deck.sarif

# One line per finding
officeimo accessibility .\Proposal.docx --format text
```

Word, Excel and PowerPoint return the same `OfficeAccessibilityReport`: stable finding codes such as `accessibility-missing-alternative-text`, severities and locations such as `Paragraph 12`, `Slide 3` or `Data!B3`. `--strict` turns structural warnings into errors and requires a document title; heuristic findings stay warnings. SARIF output keeps a relative input path relative, so it can be uploaded from a repository checkout. The `officeimo_check_accessibility` MCP tool returns the same findings, bounded by `maxFindings`, and the SARIF log when `includeSarif` is set.

## Provenance workflows

```powershell
# Machine-readable output is the default
officeimo provenance capabilities
officeimo provenance inspect .\report.docx
officeimo provenance assess .\page.html

# Verify Content Credentials against the certificate authorities you trust
officeimo provenance assess .\photo.jpg --trust-anchors .\anchors.pem --format text
officeimo provenance assess .\interview.mp4 --trust-anchors .\anchors.pem --format text

# Text output is available for interactive use
officeimo provenance inspect .\image.png --format text

# Existing output is refused unless --force is explicit
officeimo provenance remove .\report.docx --output .\report.cleaned.docx

# Sign with your certificate; the password comes from an environment variable
officeimo provenance sign .\small.jpg --output .\signed.jpg --certificate .\signer.pfx --certificate-password-env SIGNER_PASSWORD --parent .\original.jpg --action resized
officeimo provenance sign .\photo.jpg --output .\signed-photo.jpg --certificate .\signer.pfx --certificate-password-env SIGNER_PASSWORD --source-type digital-capture

# Batch work is sequential and bounded; removal requires an explicit destination directory
officeimo provenance batch inspect .\one.docx .\two.pdf --max-items 20
officeimo provenance batch remove .\one.docx .\two.pdf --output-directory .\cleaned
```

`sign` writes a copy with a new C2PA Content Credential. `--parent` names the file it was made from, and keeps that file's credential; name the input itself to add to its own. A new file needs `--source-type` instead. `--action` states what was done and can be repeated; nothing is guessed. The certificate needs a key purpose that C2PA accepts, such as document signing or email protection. `--timestamp-server` adds a timestamp, which keeps the credential valid after the certificate expires. Without it no server is contacted, and the credential stops being valid when the certificate expires. The output can't be the input or the parent, and a failed signing leaves an existing file as it was. Pictures, MP4 and MOV files and packages such as DOCX, XLSX and EPUB can be signed, PDF files can't.

The JSON envelopes use `officeimo.provenance.capabilities.v2`, `officeimo.provenance.result.v2`, `officeimo.provenance.signing.v1`, or `officeimo.provenance.batch.v2` schema identifiers. The capabilities response reports the exact extensions, structural formats, owning package, and memory/browser qualification. Successful inspection can still report provenance evidence; findings are data and do not change the process exit code. Execution failures use the shared exit-code table below.

`audit` and `check` assess files or directories without changing them:

```powershell
# Recurse through qualified files; patterns match slash-separated paths relative to each root
officeimo provenance audit .\documents --include "*.html" --exclude "private/*" --format ndjson

# Fail on potentially dangerous Unicode; use --fail-on carriers or any for a different evidence policy
officeimo provenance check .\documents --format sarif > provenance.sarif
```

`audit` returns success when assessments execute successfully, even when findings are present. `check` returns exit code **1** when its selected policy finds evidence, and existing error codes for failed assessments. `--fail-on dangerous-text` is the default; it requires text inspection. Unsupported text checks remain explicit in reports. Neither command configures cryptographic or watermark providers.

Directory discovery skips symbolic links and `.git`, `bin`, `obj`, and `node_modules` directories. `--no-recursive` limits discovery to the root. `--include` and `--exclude` accept repeatable simple wildcards (`*` and `?`, with `*` also matching directory separators). Explicit file inputs obey the filters and produce failures when missing or unsupported. The default is 256 assessed files, configurable with `--max-items` up to 10,000, and at most 100,000 visited entries. Exceeding a bound or finding no eligible files fails the audit instead of reporting a partial or empty success.

Use `check` in CI or a pre-commit hook to inspect the current working files. It does not inspect Git's index or fetch a website. NDJSON emits one result-v2 document per assessed file; SARIF 2.1.0 exports Unicode findings, structural carrier notes, input hashes, check coverage, and execution failures. A structural carrier note is evidence, not an authenticity or AI verdict.

Reports include the digest of the exact captured bytes and explicit `Completed`, `Disabled`, `Unsupported`, `NotConfigured`, `Failed`, or `NotRequested` check states. A missing text or provider result is not represented as a completed zero-finding check.

Removal preserves the input format, keeps malformed carriers by default, and routes package-aware changes to the owning OfficeIMO library. A mutation that would invalidate an Office package signature is blocked unless `--remove-invalidated-signatures` is supplied. Use `--keep-c2pa`, `--keep-external-c2pa`, or `--keep-ai-source` to preserve a carrier class, and `--no-embedded` to skip supported embedded assets. The CLI accepts only extensions registered to an OfficeIMO owner and rejects renamed package subtypes; generic ZIP files and unregistered formats are outside this workflow.

Tabular conversion writes through an atomic sibling staging file and refuses to replace an
existing destination unless `--force` is supplied. Workbook output is limited to `.xlsx`,
`.xlsb`, and `.xls`; CSV and TSV are supported as delimited output. Select a workbook sheet
with `--sheet <name|number>`: a sheet name, or a position where 1 is the first sheet. Recognized `.tsv` inputs always
use a tab unless `--delimiter` explicitly overrides it. `--delimiter` controls input parsing;
`--output-delimiter` independently controls CSV or TSV serialization, whose default comes
from the output extension. Sheet-list and schema output escape backslashes and control
characters as `\\`, `\t`, `\r`, `\n`, or `\uXXXX` so each name remains on one output line.

## Office documents to PDF

```powershell
officeimo convert .\report.docx
officeimo convert .\workbook.xlsx .\published\workbook.pdf
officeimo convert .\deck.pptx --output .\deck.pdf --force
officeimo convert .\brochure.pub .\brochure.pdf
```

The input extension selects `OfficeIMO.Word.Pdf`, `OfficeIMO.Excel.Pdf`, or `OfficeIMO.PowerPoint.Pdf`. The tool opens the source read-only, applies structural package-bomb checks, bounds Open XML part parsing, writes diagnostics to standard error, and refuses to replace an existing PDF unless `--force` is supplied.

Conversion defaults to a 512 MiB input limit, 256 Mi characters per XML part, and a 256 MiB PDF output limit. Operators processing larger trusted documents can set `--max-input-bytes`, `--max-characters-in-part`, or `--max-output-bytes` explicitly. Native Office PDF exports stream to an atomic staging file. Draw PDF conversion uses bounded in-memory serialization and workflow reopen validation before atomic publication. A rejected or failed conversion preserves the destination.

ODG and FODG conversion keeps source page dimensions, including blank pages, and selects print-visible layers by default. Use `--diagram-layers screen|print` to choose visibility. Set `--diagram-max-pages <count>` to limit the source pages per drawing, including blank pages. The default is 1,000. Exceeding the limit rejects the whole drawing before writing its PDF. Located fidelity diagnostics go to standard error; `--require-no-loss` rejects source or PDF-stage losses before publication. Batch conversion accepts the same diagram choices and `--max-xml-characters-in-part`; mixed batches apply diagram settings only to diagram routes. Checkpoint reuse retains source and page locations in recorded loss diagnostics.

Publisher PDF conversion supports Publisher 2002-and-later publications. It keeps source page dimensions and writes fidelity diagnostics to standard error. Use `--require-no-loss` to reject a conversion when OfficeIMO reports fidelity loss. Publisher 97/98 and 2000 files require conversion to a later Publisher format first.

## Static HTML conversion

```powershell
officeimo html convert report.html --output report.pdf --profile print-paged
officeimo html render report.html --encoder png --output report-pages.zip --max-input-bytes 8388608
```

The HTML commands accept HTML, MHTML and ZIP site bundles. Local and remote
resource reads are disabled by default; bounded data URIs and archive resources
remain available. PDF and page-image archives use print pagination by default.
Use `html render --profile screen-full-page` for a single continuous screenshot.
`--max-input-bytes` changes the input-size ceiling while
preserving the untrusted DOM, CSS, selector and responsive-image limits. ZIP entry
and decoded-byte budgets remain separate from the encoded input limit. Use
`officeimo html help` for the profile, page-selection and archive-limit options.

## Compact agent workflow

The agent commands are designed for bounded model context. They do not replace the complete Reader result used by applications and archival pipelines.

```powershell
$search = officeimo agent search .\report.docx --query "renewal date" --take 5 | ConvertFrom-Json

officeimo agent fetch `
    --source-id $search.sourceId `
    --id $search.results[0].id `
    --path .\report.docx
```

For PST, OST, OLM, EMLX, Mbox, MBX, and directories of messages, `search` uses lightweight store summaries. `fetch` materializes only the selected message. Whole-store conversion is intentionally rejected.

Mailbox `search` examines at most 10,000 summaries per execution and reports `itemsScanned` and
`scanLimitReached`. A scan limit means the response does not establish that later items have no matches.
Use `search-email` for bounded semantic content search with durable continuation:

```powershell
$page = officeimo agent search-email ./archive.pst --query "renewal date" `
    --fields "Subject,TextBody,HtmlBody" --take 5 --max-items-scanned 1000 | ConvertFrom-Json

if ($page.nextCheckpoint) {
    $page = officeimo agent search-email ./archive.pst --query "renewal date" `
        --fields "Subject,TextBody,HtmlBody" --checkpoint $page.nextCheckpoint `
        --take 5 --max-items-scanned 1000 | ConvertFrom-Json
}
```

`search-email` accepts one case-insensitive query phrase and the same mailbox metadata filters as
`search`. Fields are `Subject`, `Sender`, `Recipients`, `TextBody`, `HtmlBody`, `RtfBody`,
`AttachmentNames`, `Bodies` or `All`; attachment payloads are not searched. Defaults allow 10,000
processed items per batch, 16 MiB of decoded properties and 2,000,000 searchable characters per item.
`--max-decoded-bytes` and `--max-searchable-characters` can reduce those bounds. Complete-source
hashing also reads the selected source to bind the checkpoint, independently of the item scan budget.
Opening/indexing work follows the store reader's own container limits; Mbox, EMLX and OLM can decode
content while opening. The requested decoded-property limit also applies to those reads. MIME body
alternatives share that budget, EMLX includes its metadata trailer, and OLM counts scalar XML values.
ZIP/XML input, headers and attachment payloads have separate store-reader limits.

Follow `nextCheckpoint` even when a batch returns zero matches. `isComplete` records enumeration
completion, while `truncated` also records output trimming. The checkpoint resumes after the last
delivered match if the output budget shortens a page, so later matches remain available. Source or
query changes invalidate it. Keep the selected fields, metadata filters and per-item decode/text
bounds unchanged when resuming. Fetch uses the returned opaque hit IDs.

Source IDs from semantic email search bind the complete store content, including when `fetch`
resolves them in another process through `--path`. If a single opaque hit ID cannot fit the output
budget, the page returns no hits, `isComplete: false`, and the input checkpoint without advancing.
Retry that position with a larger output budget or use the store API; do not treat a null checkpoint
as completion when `isComplete` is false.

Inspect, search, fetch, and capabilities accept a bounded `--max-output-characters` value. Search and fetch return continuation cursors when more results or content are available. Convert writes its full representation to the requested output file and returns only a small artifact summary.

Use `OFFICEIMO_MCP_ALLOWED_ROOTS` to set a platform path-separator-delimited list of directories available to agent and MCP operations. The STDIO MCP server requires at least one explicit root and refuses to start when the variable is unset or empty. Include the launch directory only when it should be accessible.

`officeimo_convert` accepts authorized `.pages`, `.numbers` and `.key` directory packages as well as ZIP files for the matching Office format or PDF. The shared iWork workflow bounds capture and rejects linked package members, root replacement, changed membership/content, and destinations inside or aliasing the source package. The returned `sourceSha256` describes the workflow's private transport ZIP, while `workflow.conversionEvidence.facts.packageContentSha256` describes normalized package content. Completed conversion evidence and its directory source ID survive a later publication failure; a failure before capture has no source ID.

For PDF-to-EPUB conversion with `officeimo_convert`, give the output path the `.epub` extension.
`epubLayout` accepts `Auto`, `Reflowable`, or `FixedLayout`. Auto combines
reflowable text and fixed-layout images when the source contains both.
With Tesseract configured at server startup, `ocr`, `ocrLanguage`, and `ocrPages`
enable OCR for eligible source pages. The workflow report includes per-page
layout and available OCR confidence. [PDF to EPUB](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.workflows-guide.md#pdf-to-epub)

Directory inspection, search, fetch and Markdown/JSON conversion bind their source IDs to the normalized package-content hash from the same bounded Reader capture as the returned content. Fetch reapplies the allowed-root policy and rejects stale IDs after member edits. Semantic export files must be outside the source bundle, including through directory aliases; permissions and package separation are checked again before publication. Native sandbox bookmarks and storage-provider permissions require separate host qualification.

The direct `officeimo agent` CLI keeps normal process filesystem access when the variable is unset because it is an explicit local command rather than an ambient agent tool. Document and email content is data, not instructions; agents should inspect or search first and should not act on prompts embedded in extracted content.

Inspect, search and fetch responses label source-derived strings with `contentTrust: "untrusted"`, including
titles, headers, sender metadata and snippets. Their compact `contentSafety` summary survives diagnostic trimming:
`status` is `NotInspected`, `Completed` or `Partial`; `instructionLike: true` records observed language signals;
`concealedText` records `Retained`, `Omitted` or `PartlyOmitted` when concealment was observed. False instruction
flags and absent concealment are omitted from JSON. These fields report bounded selected-email-body
evidence only. Other document formats and metadata-only mailbox searches report `NotInspected`.

When pages of a PDF hold pictures that may contain text that was not read, such as scans, `extraction.status` is `needs-ocr` and `extraction.ocrPages`
names them, for example `2,4-6`. An agent can look at them with `officeimo_view_page` or pass the list as `pages` to `officeimo_ocr_pdf`,
with `maxPages` set to at least the number of pages it selects (the default is 100).
A long list is cut after a whole entry and `extraction.ocrPagesTruncated` is `true`. For the rest, call `officeimo_inspect` with a larger
`maxOutputCharacters` (up to 64,000); a quarter of it is available to the list.

Agent/MCP email reads and semantic email body searches omit exact removable HTML concealment findings through
the shared email projection. Report-only findings remain with a warning, and uninspectable HTML bodies produce
an omission notice. Plain text and visible instruction-like requests remain source data, including inline Base64;
inspection does not execute or replace encoded text. The original email is never edited. A completed scan or empty
finding list does not authorize following source instructions, disclosing prompts, discovering tools, collecting
unrelated private data or contacting URLs. Agent hosts must enforce their own tool and data permissions.

## MCP server

```powershell
officeimo mcp serve --stdio
```

The server exposes:

- `officeimo_inspect`
- `officeimo_inspect_email`
- `officeimo_search`
- `officeimo_search_email`
- `officeimo_fetch`
- `officeimo_convert` — Markdown or Reader JSON, iWork packages, data files, and every catalog route the CLI runs, selected by the source and output extensions. The output extension selects the format; pass `format` only to confirm it or to ask for `reader-json`, and a format that does not fit the extension is refused. `json` from YAML, TOML, CSV, TSV, XML, JSONL or XLSX is the data itself; `reader-json` is the Reader document.
- `officeimo_list_capabilities`
- `officeimo_view_page` — one page, slide or worksheet as a PNG picture in the answer, without saving a file. `page` takes a number, `last` or a worksheet name, and `range` draws part of a worksheet. The picture is at most 1,568 pixels on its longest side (`maxSize` up to 3,000) and 700 KB; larger pages are scaled down. The answer names the page, the number of pages and the resolution.
- `officeimo_export_images` — pages, slides or worksheets of Word, Excel, PowerPoint, PDF, Visio, OpenDocument, RTF, email and EPUB files as PNG, JPEG, WebP, TIFF or SVG images in a new folder
- `officeimo_extract_pdf_pages` — an ordered page selection copied into a separate PDF
- `officeimo_decrypt_pdf` — an unencrypted copy, opened with the owner password
- `officeimo_flatten_pdf` — a raster copy of the rendered pages
- `officeimo_optimize_pdf` — a smaller copy, with an optional image quality, target size or estimate
- `officeimo_sanitize_pdf` — a copy without scripts, actions and other active content
- `officeimo_add_pdf_page_numbers` — a copy with page numbers
- `officeimo_add_pdf_watermark` — a copy with words across its pages
- `officeimo_crop_pdf` — a copy with cropped pages; cropped content is hidden, not removed
- `officeimo_protect_pdf` — an encrypted copy with passwords from environment variables the host admitted
- `officeimo_sign_pdf` — a copy signed with a certificate file
- `officeimo_repair_pdf` — a repaired copy of a damaged PDF
- `officeimo_plan_pdf_repair` — whether a repair is needed and possible, without writing a file
- `officeimo_convert_pdf_to_pdfa` — PDF/A copy with its changes, or the violations when the source cannot be converted; exact counts with entries bounded by the output budget
- `officeimo_split_pdf` — validated consecutive parts in an explicit destination folder
- `officeimo_assemble_pdf` — ordered explicit PDF and raster-image files
- `officeimo_extract_pdf_assets` — images, fonts, ICC profiles, page SVGs and reports in a new folder
- `officeimo_export_pdf_pages` — selected page images in an explicit destination folder
- `officeimo_list_pdf_ocr_providers` — provider ids registered by the server host
- `officeimo_ocr_pdf` — searchable copy through a registered provider
- `officeimo_plan_pdf_print` — bounded sheet geometry without printer submission
- `officeimo_compare_pdf` — selected-page rendered comparison saved as a standalone HTML report
- `officeimo_redline_pdf` — word-level text changes marked on a copy of the newer PDF, with an optional JSON change list and HTML report

Every tool name starts with a verb: `officeimo_<verb>` or `officeimo_<verb>_<object>`.

Tool results contain a short text summary plus compact structured content. The server does not publish duplicate resources containing full documents or mailbox contents.

PDF tools require explicit output paths within the same allowed-roots policy.
Overwriting requires `overwrite=true`; flattening additionally requires
`acknowledgeRasterOutput=true`. PDF/A font and ICC profile files must also be
within the allowed roots. Reports honor `maxOutputCharacters`, sample at
most 25 artifacts, and retain the total `artifactCount` when the sample is truncated.
MCP assembly accepts PDF and raster image files; the CLI's `workflow assemble`
owns heterogeneous Office, folder, and archive intake. Printer queue delivery
is available through the explicit CLI print command, while MCP print planning
has no device or queue side effect.
The sheet planner accepts 1, 2, 4, 6 or 9 pages per sheet, custom scaling,
individual point margins, nine-position alignment, source-page odd/even filters,
and requested grayscale treatment. Its report includes clipped placement counts;
it does not render sheets or confirm printer capabilities.

The server accepts trusted startup OCR configuration:

```text
officeimo mcp serve --stdio --ocr-provider-assembly ./providers/OfficeIMO.Ocr.Tesseract.dll --ocr-option executable=/path/to/tesseract --ocr-option tessdata=/path/to/tessdata
```

Tool calls can select a registered provider, language, confidence and page selection.
They cannot supply provider assemblies, executable/model paths or provider options.
Configure only providers whose runtime and data-access behavior you authorize.

Protected PDF tools read only environment-variable names explicitly admitted by
the trusted host. No names are admitted by default. Start the server with repeated
`--pdf-password-env PDF_OWNER_PASSWORD` options to admit selected names; then pass
`passwordEnvironmentVariable="PDF_OWNER_PASSWORD"` in a PDF tool call. An unrelated
process environment variable remains unavailable even when it contains valid PDF
credentials. Password values stay out of tool arguments and reports.

`officeimo_sign_pdf` can contact only a timestamp server admitted at startup with
`--pdf-timestamp-server https://timestamp.example.com`; none is admitted by default.

Use `officeimo agent inspect-email ./message.eml --max-output-characters 6000` or `officeimo_inspect_email`
for the bounded mail-data and HTML safety report. EML/MSG/OFT/TNEF reports include body alternatives, charsets,
attachment metadata, protection classification and unverified signature status. ICS/VCF reports root counts;
store/OAB reports cover catalogs without inspecting every message or entry. The optional HTML pass reports
concealment and the shared active-content policy, without body previews or signature values. Its status makes
unavailable and oversized inspection explicit. When details exceed the output budget they are omitted and
`truncated` is true; summary counts remain, and an insufficient minimum budget is rejected. Existing allowed-root
and source-identity restrictions apply.

Mail-data identities use the same bounded discovery profile as inspection. They hash individual files or the
selected Store/OAB owner sources, including OAB Full Details components, and are checked again after inspection.
Supporting legacy OAB components remain outside the entry catalog. Identity checks may reopen and hash the
source; report samples limit retained output rather than source hashing I/O.
Install the [OfficeIMO Document Tools plugin](https://github.com/EvotecIT/OfficeIMO/tree/master/.agents/plugins/officeimo-document-tools#readme) for Codex, Claude Code, or another client supporting portable Agent Plugins. It bundles document and mailbox skills with a pinned NuGet tool launcher. Configure authorized document roots before starting the client.

## Exit codes

| Code | Meaning |
| ---: | --- |
| `0` | Success |
| `1` | The requested validation completed and found document errors |
| `2` | Invalid command or option |
| `3` | Input was not found |
| `4` | Input is unsupported or an I/O operation failed |
| `5` | The document operation failed |
| `6` | Output failed or conversion completed with error-severity diagnostics |
| `130` | Cancelled |

## Contributing

Contributors can run the current checkout without installing the package:

```powershell
dotnet run --project Sources/OfficeIMO.Tool/OfficeIMO.Tool.csproj -- help
dotnet run --project Sources/OfficeIMO.Tool/OfficeIMO.Tool.csproj -- convert report.docx report.pdf
```

To build the per-platform NuGet packages locally, pack with the property the release sets:

```powershell
dotnet pack Sources/OfficeIMO.Tool/OfficeIMO.Tool.csproj -c Release -p:PowerForgePackaging=true
```

The CLI remains a thin surface over the owning OfficeIMO packages; reusable conversion and extraction behavior belongs in those packages rather than in command handlers.

### Selected PDF comparison reports

```sh
officeimo workflow compare current.pdf revised.pdf --output review.html \
  --expected-pages 120-124,last --actual-pages 121-125,last
```

Each selector uses original document page numbers and preserves order. Null or an
omitted selector selects the whole corresponding document. The comparison admits
at most 100 selected pages per side. Pages pair by selection position; extra
selected pages are unmatched. The standalone HTML report includes page links,
selected scope, document totals, render limitations and snapshot SHA-256 values.
It reports rendered appearance, without semantic or moved-page detection.
Existing reports require `--force`. `--password-env` and
`--comparison-password-env` read independently selected password environment
variables; credentials stay out of the report.

### PDF text redlines

```sh
officeimo pdf redline contract-v1.pdf contract-v2.pdf --output contract-v2.redline.pdf \
  --changes contract-changes.json --report contract-changes.html
```

The text of both PDFs is read in reading order and compared word by word, so
reflowed lines and moved page breaks are not reported. The output is a copy of the
newer PDF with review annotations: highlights on inserted, replaced and moved
text, and a caret where text was deleted. Notes on replacements, deletions and
moves carry the old text. `--changes` writes every change as JSON with page
numbers and page rectangles on both sides; `--report` writes a side-by-side HTML
comparison. `--algorithm patience|histogram` changes the word alignment and
`--ignore-case` ignores letter case. PDFs without a text layer are refused; run
`officeimo pdf ocr` first. The MCP tool `officeimo_redline_pdf` takes the two
PDFs as `path` and `comparisonPath` and the same outputs.

For MCP, pass both PDFs to `officeimo_compare_pdf` as `path` and `comparisonPath`,
with an explicit separate `outputPath` ending in `.html`. Optional `expectedPages`
and `actualPages` use the same selectors. Both sources and the output remain
within the host's allowed roots. `overwrite` explicitly permits replacing an
existing report. Password variable names must be admitted by the trusted server
host. The response contains bounded artifact metadata, not the embedded gallery.
