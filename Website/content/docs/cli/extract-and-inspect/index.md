---
title: "Extract and Inspect Documents"
description: "Extract Markdown or JSON from documents, inspect files and workbook schemas, query structured data, and validate or patch YAML and TOML."
layout: docs
---

The extraction commands turn documents into Markdown or structured JSON for search indexes, review tools, diffs and language models. They use OfficeIMO.Reader, which handles Office, OpenDocument, PDF, email and mailboxes, web formats, EPUB, Visio, OneNote, CSV, YAML, TOML and more.

## Extract one document

`officeimo read` is a shortcut for `officeimo reader read`; `--target markdown|json` chooses the document format. Output goes to standard output unless you pass `--output`; an existing output file is refused unless you add `--force`:

```shell
officeimo read report.docx --target markdown
officeimo read report.docx --target markdown --output report.md
officeimo read handbook.pdf --target json --output handbook.json --assets handbook-assets
```

Read from standard input with `-`, and give the stream a name so the reader can pick the right handler:

```shell
cat report.docx | officeimo read - --name report.docx --target markdown
```

`--max-input-bytes` bounds the input size. `--assets <directory>` writes embedded images and other assets to a folder.

## Extract a folder

```shell
officeimo reader folder ./contracts --output-directory ./contracts-md --target markdown
officeimo reader folder ./archive --output-directory ./archive-json --target json --concurrency 4 --skip-existing
```

Each source becomes `<file name>.md` or `<file name>.reader.json` in the output folder, for example `report.docx.md`. Files are written as they are finished, and a damaged source is reported without stopping the others. Existing files in the output folder are refused unless you add `--force` to replace them or `--skip-existing` to continue an interrupted run. Use `--no-recursive`, `--max-files`, `--max-total-bytes` and `--max-input-bytes` to bound the run. Apple `.pages`, `.numbers` and `.key` directory packages are read as single documents.

## Inspect and extract archives

`archive list` prints the archive inventory as JSON, including each member's source ordinal. `archive verify` checks readable members and reports their integrity status. Supply `--ordinal` repeatedly to verify a selection. `archive extract` verifies selected files before publishing them. The destination must be absent or empty. Supply exact, case-sensitive relative names with `--entry`, or omit it to select every file.

```shell
officeimo archive list documents.tar.bz2
officeimo archive verify documents.7z --ordinal 0
officeimo archive extract documents.zip --output-directory ./unpacked --entry reports/summary.pdf
```

For an ordered set, give the first volume as the input path and add each later volume with `--volume`. The format is detected from the volumes: ZIP, 7z, CAB, legacy RAR or RAR5.

```shell
officeimo archive verify backup.z01 --volume backup.z02 --volume backup.zip --ordinal 0
officeimo archive extract bundle.7z.001 --volume bundle.7z.002 --output-directory ./unpacked
officeimo archive list wrapped.zip --max-prefix-bytes 262144
```

`archive extract --unsupported-members rename` extracts repeated names, and names your platform does not allow, under changed names. `skip` leaves them out. The JSON result lists them in `adjustedMembers`.

`--max-prefix-bytes` opts into supported single-disk ZIP and ZIP64 layouts after up to that many prepended bytes. The archive engine treats the prefix as opaque data.

For supported encrypted ZIP, 7z, RAR5 and legacy RAR archives, set the password in an environment variable and pass its name with `--password-env` to `list`, `verify` or `extract`. This also works with ordered volumes. A variable set to an empty value supplies an empty password where the format supports it.

```shell
officeimo archive verify private.7z --password-env OFFICEIMO_ARCHIVE_PASSWORD
officeimo archive extract backup.part1.rar --volume backup.part2.rar --password-env OFFICEIMO_ARCHIVE_PASSWORD --output-directory ./unpacked
```

## See which formats are supported

```shell
officeimo reader capabilities
officeimo reader capabilities --format json
```

The text form prints one line per handler with its identifier and extensions. The command-line tool does not configure OCR or hosted providers, so scanned PDFs without a text layer return little text; see [searchable scans](/docs/cli/pdf/#searchable-scans-with-ocr).

## Reader JSON

JSON output, from `read --target json`, `reader folder --target json` or `convert <input> <output>.json` for a source without a data route, uses one versioned envelope. For YAML, TOML, XML, CSV and other data files, `convert` writes [converted data](/docs/cli/convert/#structured-data) instead, so use `read --target json` for their Reader JSON:

```json
{
  "schemaId": "officeimo.document.read-result",
  "schemaVersion": 18,
  "kind": "Word",
  "source": { "path": "...", "sourceId": "src:...", "sourceHash": "...", "lastWriteUtc": "...", "lengthBytes": 12478 },
  "markdown": "...",
  "chunks": [], "blocks": [], "tables": [], "pages": [], "metadata": [],
  "assets": [], "links": [], "forms": [], "visuals": [], "diagnostics": [], "nestedDocuments": []
}
```

Check `schemaId` and `schemaVersion` before parsing. `chunks` carry text, Markdown, a location, a token estimate and hashes for incremental indexing. `tables` carry columns, column profiles and rows, with `totalRowCount` and `truncated` when rows were limited. The [Reader guide](/docs/reader/) describes the model in detail.

## Inspect a file

`officeimo inspect` returns one compact JSON object, sized for a script or a model context rather than a full extraction:

```shell
officeimo inspect deck.pptx
officeimo inspect report.docx --max-output-characters 4000
```

```json
{
  "contentTrust": "untrusted",
  "contentSafety": { "status": "NotInspected" },
  "sourceId": "officeimo:f03752ed0b321dd92b95d277",
  "kind": "Word",
  "title": "", "author": "...",
  "preview": "Testing Tables on Load ...",
  "chunkCount": 4, "blockCount": 6, "pageCount": 0, "tableCount": 2,
  "metadata": [ { "name": "SectionCount", "value": "1" } ],
  "diagnostics": [],
  "truncated": false
}
```

`inspect` is a shortcut for `officeimo agent inspect`. The other `agent` commands search and fetch inside documents and mailboxes; see [MCP and agents](/docs/cli/mcp-and-agents/#agent-commands).

## Inspect and export reports

`report inspect` checks a Crystal `.rpt`, RDL or RDLC file and returns its source hash, feature counts and a code for each output, without running the report.

```shell
officeimo report inspect RegionalSales.rdlc
```

`REPORT_DEFINITION_SUPPORTED` means the report can be saved in that format once it has rows. Any other code names what is missing. [What renders today](/docs/reporting/#what-renders-today) describes the supported set.

`report export` saves the report. The output's extension selects PDF, XLSX, DOCX, HTML, RTF, CSV, JSON or XML. For a report with a `Sales` dataset that has `Region` and `Amount` fields, save this as `sales.json`:

```json
{ "datasets": { "Sales": [{ "Region": "North", "Amount": 42 }] } }
```

```shell
officeimo report export RegionalSales.rdlc sales.pdf --data sales.json
officeimo report export RegionalSales.rdlc pages.xlsx --data sales.json --excel-layout pages --force
officeimo report export Orders.rpt orders.pdf --saved-data --format-key-file crystal-format.key
```

| Option | Use |
| --- | --- |
| `--data <file>` | Rows from a JSON file. It can also hold a `parameters` object. |
| `--parameter <name>=<value>` | Set a report parameter. Repeat it for several. |
| `--saved-data` | Use the rows stored in a Crystal report. |
| `--format-key-file <file>` | File with the 16-byte key that decrypts Crystal reports, as raw bytes or 32 hexadecimal digits. The tool doesn't include the key; [this section](/docs/reporting/#crystal-reports-and-the-format-key) explains it. |
| `--dataset <name>` | Dataset to write to CSV when the report has several. |
| `--excel-layout data\|pages` | Rows as tables, or one worksheet per page. |
| `--html-layout pages\|responsive` | Printed pages, or content that adapts to the window. |
| `--require-no-loss` | Stop instead of listing differences from the report. |
| `--force` | Replace an existing file. |

The command prints a JSON summary. It never runs a report's queries.

## Access databases

`officeimo access` leaves the source MDB or ACCDB unchanged. Use it to see which tables, forms, reports, macros and modules the file contains, recover one local table or attachment column, or compare the decoded inventories of two copies.

```shell
officeimo access inspect inventory.accdb
officeimo access convert inventory.accdb --output inventory.mdb --dry-run
officeimo access edit inventory.accdb --changes edits.json --output revised.accdb --dry-run
officeimo access export-table inventory.accdb --table Items --output items.csv
officeimo access export-attachments inventory.accdb --table Assets --column Files --output-directory attachments
officeimo access compare original.accdb edited.accdb --table Items
```

For a conversion, review the reported omissions and blockers before creating a new file in the other format. For edits, use a new file in the same format. For example, save this array in `edits.json` to change the name of the item with integer primary key 1.

```json
[
  { "table": "Items", "operation": "update", "key": 1, "values": { "Name": "Desk" } }
]
```

Remove `--dry-run` to write the copy after reviewing the result. The whole batch must pass validation. Saved queries, macros and VBA stay inert.

Each command writes JSON to standard output. With `--table`, comparison includes the keys of added, removed and modified rows for a table with a compatible single-column primary key. The command exits with code 0 when comparison completes, including when it finds differences.

Use a new destination for an export. CSV escapes formula-like fields, and XLSX stores text as literal cells. Attachment filenames in the export directory are generated. Use the JSON result to match each file to its source row, original name and SHA-256 hash. `--max-rows` bounds selected table scans, and `--max-attachment-bytes` bounds the total decoded attachment bytes. `--max-input-bytes` sets the byte limit and adjusts the page allowance for each input database.

## OneNote attachments

`officeimo onenote extract-files` writes the files attached to OneNote pages to a folder. It reads a section (`.one`), a notebook (`.onetoc2` with the sections beside it) or a notebook package (`.onepkg`) and never changes it.

```shell
officeimo onenote extract-files Notes.one --output-directory attachments
officeimo onenote extract-files Notebook.onepkg --output-directory files --include all
```

Each file is named by its SHA-256 and keeps its extension, so a file attached on several pages is written once. `--include` takes `attachments` (the default), `images`, `media` or `all`. The JSON result lists each file's recorded name, original path, size, hash, section and page, and gives a reason for any file that was skipped.

## Workbook sheets and schemas

```shell
officeimo tabular sheets workbook.xlsx
officeimo tabular schema workbook.xlsx --sheet Data
officeimo tabular schema export.csv --delimiter ';'
```

`sheets` prints one sheet name per line. `schema` prints a tab-separated `ordinal`, `name` and `type` table for each column, with types such as `string`, `integer`, `number`, `boolean` and `datetime`. Names escape backslashes and control characters as `\\`, `\t`, `\r`, `\n` or `\uXXXX`, so each stays on one line and is safe to split in a script.

## Query YAML, JSON and TOML

```shell
officeimo query deployment.yaml 'spec.template.spec.containers[*].image'
officeimo query values.json '..image'
officeimo query Cargo.lock "package[?(@.name == 'serde')].version" --input-format toml
officeimo query manifests.yaml '$[?(@.kind == "Service")].metadata.name' --format json
```

One query grammar reads all three formats. A path such as `spec.replicas` or `package[0].name` selects one value; `*` and `[*]` select every value or item, `..name` finds a key at any depth, `[-1]` counts from the end, and `[?(...)]` keeps the items whose condition holds: `==`, `!=`, `<`, `<=`, `>`, `>=` between `@` paths and literals, a bare `@.key` to test that a key exists, and `&&`, `||`, `!` and parentheses. Numbers compare as numbers, so `@.port == 8080` matches `port: 8080` but not `port: "8080"`. In a multi-document YAML stream, `$[*]` or `$[?(...)]` picks documents.

The text output has one line per match: the path, the `line:column` where the value starts, and the value, with collections as compact JSON. `--format json` writes an array of `path`, `line`, `column`, `kind` and `value`. Every path selects the same node again with `YamlDocument.Select` or `TomlDocument.Select`. The format follows the extension (`.yaml`, `.yml`, `.json`, `.jsonc`, `.json5`, `.toml`); `--input-format` overrides it. A `.json` file must be strict JSON, a `.jsonc` file can have comments and trailing commas, and a `.json5` file uses JSON5.

## Validate and patch configuration

Use a local JSON Schema to check a TOML or JSON file, or every document in a YAML stream. JSON files, schemas and patches can be `.json`, `.jsonc` or `.json5`.

```shell
officeimo config validate values.yaml --schema values.schema.json --format json
officeimo config validate settings.toml --schema settings.schema.json
officeimo config validate settings.jsonc --schema settings.schema.json
```

To change a value in a YAML or TOML file, put an RFC 6902 JSON Patch in a file. For example, `set-port.json` can contain `[{"op":"replace","path":"/server/port","value":8443}]` for a TOML file with an existing `port` under `[server]`.

```shell
officeimo config patch settings.toml --patch set-port.json --schema settings.schema.json
officeimo config patch settings.toml --patch set-port.json --schema settings.schema.json --write
```

The first command prints a unified diff without writing. Add `--write` to save the change after validation. The write fails if the input changed after the command read it. Use `--merge` for JSON Merge Patch. Patch paths address the first document in a YAML stream. When you supply `--schema`, every resulting document must pass validation before the command shows or saves the patch.

## Mail data

```shell
officeimo agent inspect-email message.eml --max-output-characters 6000
officeimo agent search archive.pst --query "renewal date" --take 5
```

`inspect-email` reports body alternatives, charsets, attachment metadata, protection and signature status, and an HTML safety pass, without body previews. Mailbox search and fetch are covered in [MCP and agents](/docs/cli/mcp-and-agents/#agent-commands).

## Migrate an Outlook mailbox

Use a local PST file and a new destination directory to create a verified Thunderbird mailbox bundle.

```shell
officeimo mailbox plan ./Archive.pst ./Migrated
officeimo mailbox migrate ./Archive.pst ./Migrated
officeimo mailbox verify ./Migrated
```

`plan` reports the source folder count and checkpoint location without writing files. `migrate` publishes after
checking the staged output. After an interruption, use `migrate --resume` if the checkpoint directory or the
published bundle exists. Reuse the same source, destination, `--allow-loss`, and `--max-items`. If both the
checkpoint and destination are absent, rerun `migrate` without `--resume`. Known fidelity loss blocks publication
by default. Add `--allow-loss` to accept and report omissions. `verify` reports whether the published
bundle matches its manifest.

The commands return JSON with `schema` and `result` fields. PowerShell exposes the same operations through
`Get-OfficeEmailMigrationPlan`, `Convert-OfficeEmailStore`, and `Test-OfficeEmailMigration`.

## Related

- [Convert documents](/docs/cli/convert/#markdown-and-json-output)
- [Reader guide](/docs/reader/)
- [Scripting and CI](/docs/cli/scripting-and-ci/)
