# Real-world corpus evidence

OfficeIMO uses a bounded external-corpus lane to discover parser and routing failures that curated regression fixtures may not expose. The lane exercises the public `OfficeIMO.Reader.All` normalized-read contract across content-detected Word, Excel, PowerPoint, PDF, HTML, and RTF inputs. Selected PDFs additionally exercise the canonical PDF inspection, semantic recovery, font, image, managed-rendering, mutation-planning, and declared-compliance claim APIs.

This is discovery evidence, not a compatibility percentage. The source corpus is a convenience sample, related files may share producers or templates, and a successful normalized read does not prove visual fidelity or lossless editing.

## Evidence source and provenance

The scheduled lane uses one checksum-pinned [Govdocs1 ZIP chunk](https://digitalcorpora.org/corpora/file-corpora/files/) as a repeatable baseline. Govdocs1 contains files collected from public `.gov` web servers and explicitly warns that file extensions are only suggestions. The runner therefore requires medium- or high-confidence content evidence before assigning a format stratum; an extension alone cannot make a file eligible.

Each report records:

- the corpus identifier, source URL, and downloaded archive SHA-256;
- the runtime, operating system, limits, selection algorithm, and operation;
- every discovered file's size, extension, content hash when read, content kind and confidence, effective kind, stable detection evidence, and separate classification/read timings;
- exact eligible, duplicate, selected, completed, diagnostic, failure, timeout, and oversize counts;
- stable diagnostic codes and exception types, without extracted document content or exception messages.
- per-PDF stage results and timings, logical paragraph and table counts, cross-page continuation counts, font and image facts, first-page managed-render evidence, every mutation plan mode, and declared compliance claim states.

Raw corpus files and generated document content are never uploaded. Source names are withheld by default. The maintained Govdocs1 workflow opts in to its public numeric corpus paths so an observation can be reproduced without rescanning every hash. Reports are retained as workflow artifacts for 30 days.

Treat every corpus file as untrusted. The archive may contain malformed content, scripts, macros, embedded objects, or other active material. The lane does not launch Office, LibreOffice, browsers, scripts, or embedded payloads.

## Why 100 files per format

The monthly target is up to 100 unique files in each available format stratum, capped at 600 selected files in total. Exact duplicates are counted but sampled once. Selection sorts unique content by SHA-256 and then takes files round-robin across strata, so the same archive and settings select the same content on every platform.

One hundred observations is a practical defect-discovery budget. If observations were independent and randomly sampled, zero failures would put the familiar approximate 95% upper bound near 3% under the rule of three. Govdocs1 does not satisfy those assumptions, so the calculation explains the budget rather than proving a reliability rate. Reports show underfilled strata instead of padding denominators or borrowing files from another format.

The fixed chunk and its expected SHA-256 keep the monthly input population stable; code, runtime, and runner changes still matter when comparing results. Manual runs can select another three-digit chunk for broader discovery only when its expected SHA-256 is supplied. Results from different chunks must not be presented as a trend without accounting for the changed population.

## Isolation and outcomes

Classification and normalized reading each run in a separate child process per file. The coordinator applies a 50 MiB input cap, a 30-second timeout per stage, a bounded traversal count, and limited parallelism. Before Word, Excel, or PowerPoint opens a package, the shared package-security inspector caps it at 4,096 parts, 64 MiB per expanded part, 32 MiB of XML text per metadata part, 256 MiB expanded in total, and a 500:1 compression ratio. The maintained workflow limits traversal to 1,000 entries and selection to 600 files: at four workers, the worst-case classification and read deadlines consume 3 hours 20 minutes. The complete download, including retries, has a 30-minute wall-clock limit, leaving more than two hours of the six-hour job budget for checkout, build, hashing, extraction, process overhead, reporting, and upload. A timeout kills the worker process tree so one malformed input cannot stall the complete measurement.

For a selected PDF, the read worker runs seven independently reported stages: document inspection, logical semantics and cross-page continuations, fonts, images and placements, one bounded SVG page render, the complete mutation portfolio, and declared compliance claim assessment. A failed deep stage remains visible even when the normalized Reader envelope completed. The first-page render proves that the managed renderer produced bytes and reports capability diagnostics; it is not a visual-fidelity score.

The report keeps outcomes factual:

| Outcome | Meaning |
| --- | --- |
| `completed` | The normalized read returned without warning or error diagnostics. |
| `completed-with-warnings` | The read returned and OfficeIMO emitted at least one warning but no error diagnostic. |
| `completed-with-errors` | The read returned an envelope containing at least one error diagnostic. |
| `rejected-by-policy` | OfficeIMO deliberately rejected the input under an explicit permission or bounded-resource policy. |
| `failed` | The selected file caused an exception or worker failure. |
| `timed-out` | The selected file exceeded its isolated probe deadline. |
| `classification-failed` / `classification-timed-out` | The file could not be assigned to a sample stratum. |
| `skipped-oversize` | The file exceeded the byte cap before parsing. |
| `duplicate` | The same SHA-256 content was already eligible for sampling. |
| `not-selected` | The file was eligible but outside the deterministic sample budget. |
| `not-eligible` | Medium-confidence content evidence did not place the file in a requested stratum. |

The workflow is intentionally non-gating: its successful status means measurement completed, not that every selected file completed. Failures and timeouts produce workflow warnings and remain explicit in the JSON and Markdown reports. A download or archive-validation failure makes the job fail as `not-measured`; it cannot masquerade as clean evidence.

## Running the evidence lane

Use the **Real-world corpus evidence** workflow for the maintained download, provenance, extraction, reporting, and artifact-retention path. It runs monthly and accepts manual chunk, expected-checksum, sample-size, and timeout inputs. Chunk `000` is always checked against the maintained baseline checksum; another chunk is recorded as not measured unless its expected SHA-256 is supplied.

To measure an already extracted local corpus:

```powershell
dotnet run --project Build/RealWorldCorpus/OfficeIMO.RealWorldCorpus.Tool.csproj `
  --framework net10.0 --configuration Release -- run `
  --input C:\corpora\govdocs1-000 `
  --json artifacts\real-world-corpus\report.json `
  --markdown artifacts\real-world-corpus\report.md `
  --corpus-id govdocs1-000 `
  --source-uri https://downloads.digitalcorpora.org/corpora/files/govdocs1/zipfiles/000.zip `
  --archive-sha256 <verified-archive-sha256> `
  --max-per-format 100 `
  --max-total 600
```

Keep both report paths outside the input directory so evidence from an earlier run cannot become part of a later inventory.

The strict release gate uses 15 redistributed fixtures from checksum-pinned Open Preservation Foundation and veraPDF commits. Each case binds its source path, license, SHA-256, byte length, expected semantic facts, render diagnostics, and mutation mode. It runs the same deep API stages in isolated processes, adds a 1 GiB peak-working-set budget, rejects unproven compliance claims, and writes atomic JSON and Markdown scorecards:

```powershell
pwsh -NoProfile -File Build/Test-PdfQualityCorpus.ps1 `
  -Configuration Release `
  -Framework net10.0 `
  -OutputDirectory artifacts/pdf-quality-corpus
```

The `PDF quality corpus` workflow runs this strict gate on Windows, Linux, and macOS. Its elapsed, CPU, and peak-memory values are operational evidence for the recorded artifact and runtime; BenchmarkDotNet remains the owner of comparative microbenchmark claims.

The repository contract check uses small project-owned fixtures to exercise all six normalized-reader formats, plus synthetic inputs for routing, policy, privacy, and reporting edge cases:

```powershell
pwsh -NoProfile -File Build/Test-RealWorldCorpusContract.ps1
```

## Open XML differential

OfficeIMO is moving its Word, Excel and PowerPoint reads off the Open XML SDK part by part, and each part must produce what the SDK path produces. The differential lane checks that on third-party test files rather than on our own fixtures. With `--operation openxml-differential`, the runner reads every file that claims an Open XML format (by extension, or by content when the extension says nothing) through both readers and keeps the SDK as the reference:

| Lane | Files | OfficeIMO side | Reference |
| --- | --- | --- | --- |
| `package` | all | the owned package layer: parts with a content type, every relationship | `System.IO.Packaging` |
| `word-body-paragraphs` | Word | the owned paragraph text read | the SDK's body paragraph `InnerText`, markup compatibility processed as Office 2007 |
| `word-text-projection` | Word | the Reader's text projection (streamed, falling back to the model) | the Reader's SDK-backed text-and-metadata projection |
| `slide-paragraphs` | PowerPoint | the owned slide paragraph read | the SDK's DrawingML paragraph `InnerText`, slide by slide |
| `powerpoint-text-projection` | PowerPoint | the Reader's text projection | the Reader's SDK-backed text-and-metadata projection |
| `excel-cell-values` | Excel | the forward-only workbook reader (`ExcelDocument.OpenReader` with its defaults, apart from the header row and date conversion), placed at each worksheet's first cell | the SDK's cell values: string text without phonetic runs, numbers, booleans, error text; date formats not applied |

Each lane is a `match`, a `mismatch` with its first difference and its class (for example `relationship-target`, `missing-lines`, `whitespace`), `our-error` when only OfficeIMO throws, `sdk-error` when only the reference throws, or `both-reject`. The match rate counts files the reference read. A checkout without the owned package layer builds the same runner and reports those lanes as `unavailable`. For Word, the report also says how often the streamed text pass read the document itself and why it declined otherwise.

Malformed packages are compared on purpose. Packages over a size, count or expansion limit of the package inspector are still rejected before either reader opens them.

The corpora are listed in `Build/RealWorldCorpus/openxml-corpus-sources.json`: currently the Open XML SDK test assets (MIT), the Apache POI test data (Apache 2.0), the ClosedXML, ExcelDataReader, python-docx, python-pptx and calamine test files (MIT) and the Mammoth test documents (BSD 2-Clause), 2,371 files together. Each source pins a repository commit, the folders and extensions taken, the file count and a SHA-256 over the sorted list of file hashes and paths. `fetch-sources` checks out only those folders at that commit and copies nothing unless the count and digest match. The files are never committed to this repository and the reports never include them. Adding a source means adding an entry and its pins, which `fetch-sources --print-pins` prints.

The `Open XML differential corpus` job in the corpus workflow runs monthly, on demand, and on pull requests that change the Open XML readers or the runner. It is non-gating: differences become warnings, and only a failed fetch or verification fails the job. It uses four workers with a 3 GiB heap limit each, a 30-second per-file timeout and a one-hour run deadline that stops new work while still writing the report. The report includes the difference text, since both corpora are public test data.

To run it locally, outside the repository:

```powershell
pwsh -NoProfile -File Build/Run-OpenXmlCorpus.ps1 -OutputDirectory <scratch>/openxml-corpus
```

Add `-SaveRoundTrip` (`--save-round-trip` on the runner) to also save every package unchanged. The `save-round-trip` lane loads each file into its Word, Excel or PowerPoint document, saves it to a new file with the same extension, and compares the result with the input: parts, content types and relationships through System.IO.Packaging, by hash every part that isn't `.xml` or `.vml` and every XML part a strict reader rejects (a DTD, for example), so any change in those is reported, and in each other XML part the number of elements per namespace, `mc:AlternateContent` blocks, `extLst` extensions by URI and the number of `customXml` and `customXmlPr` elements. Text and attribute values inside XML parts are not compared, apart from extension URIs, so a match doesn't prove that custom XML data or text survived unchanged. An internal relationship whose target is only a fragment (`#name`) names no part, so a change from one fragment to another isn't reported either. When the runner is built with the owned package layer, as it is by default, namespaces and relationship types compare in their Transitional spelling, so saving a Strict package in its Transitional form, as Word does, isn't reported as a difference. Differences a save makes on purpose show up too, as far as these counts can see them: Word adds section properties to a body without them and normalizes nested-table cells, PowerPoint adds missing properties to `docProps/app.xml` and `docProps/core.xml` (refreshing an existing value, such as a stale slide count, changes only text and isn't reported), and a package whose main part does not match its extension is converted where the engine allows it (a workbook with macros is not saved as `.xlsx`, so that shows up as an error). Signed documents are reported as errors because saving them is blocked by default. The lane is not part of the workflow job; run it before a release and after changes to a package writer.

## Word fidelity against Microsoft Word

[neurotic_docx_bench](https://github.com/jandira-tech/neurotic_docx_bench) scores Word tools against what Microsoft Word itself produces from the same documents. Its documents come from a public Hugging Face dataset (ODC-By 1.0); the harness is AGPL-3.0. Neither is copied into this repository: `Build/Run-WordFidelityBenchmark.ps1` checks out the harness at a pinned commit into the output directory, and the harness's fixture set `v1` pins the dataset revision and checks every file against its SHA-256 manifest.

The runner builds `Build/WordFidelityBenchmark` against this checkout and runs one of four tests:

| `-Test` | OfficeIMO does | Reference | Measures |
| --- | --- | --- | --- |
| `Pdf` | `WordDocument.Load`, then `SaveAsPdf` with its defaults, on a document set (`convert_1000` by default) | Word's PDF export | the PDF engine |
| `Redlines` | `WordDocumentComparer.Compare` on each base and edited pair, written as tracked changes | Word's Compare, rendered by the same renderer | the document model |
| `AcceptAll` | `AcceptRevisions` on 400 Word redlines | Word's Accept All of the same redlines | the document model |
| `RejectAll` | `RejectRevisions` on the other 400 | Word's Reject All | the document model |

Each document gets 180 seconds. Failures and timings are recorded, and the ITT mean counts a document OfficeIMO could not produce as zero, so it measures fidelity and coverage together. The three DOCX tests render OfficeIMO's output with the renderer the references were made with: Microsoft Word on macOS when it is installed. With LibreOffice (`-Renderer soffice`) the numbers are only comparable between runs. Word rendering closes every open document and can restart Word, so the runner refuses to start while Word has documents open unless `-AllowWordRestart` is passed.

It needs `git`, `uv` and the .NET SDK, and downloads about 2.5 GB of fixtures on its first run. Scoring takes most of the time, around half an hour for 1000 documents with six jobs; `-Limit` runs the first few documents only:

```powershell
pwsh -NoProfile -File Build/Run-WordFidelityBenchmark.ps1 -OutputDirectory <scratch>/word-fidelity -Test Pdf
pwsh -NoProfile -File Build/Run-WordFidelityBenchmark.ps1 -OutputDirectory <scratch>/word-fidelity -Test AcceptAll
```

## Multilingual native and OCR reconstruction

The [multilingual layout corpus](../Sources/OfficeIMO.TestAssets/MultilingualLayout/README.md) provides eight independently produced Pango/Cairo cases: Polish/German/English and Hebrew/Arabic/English pages at four quarter-turn rotations. Labels specify paragraph order, table cells, and a figure caption. Each native PDF has a corresponding full-page scan. Recognition uses Tesseract with the recorded language models and labelled rotation; canonical reconstruction does not use expected text to repair OCR output.

The [8 September 2026 measurement](quality/multilingual-layout/2026-09-08-linux-net8.json) records source revisions, assembly and fixture hashes, runtime, provider models, token recognition evidence, and separate native, OCR, and searchable-readback scores. Ranges below cover these eight controlled cases; CER includes ordering errors as well as wrong or missing characters.

| Observation | Baseline | Reconstructed |
| --- | --- | --- |
| Native whole-document CER | 44.38–93.44% | 0% |
| OCR whole-document CER | 45.94–59.15% | 2.81–5.63% |
| Searchable readback CER | 24.38–82.39% | 2.81–4.23% |
| Native correctly ordered labelled pairs | 86/728 | 728/728 |
| Exact table rows, native / OCR / readback | 0 / 4 / 0 of 32 each | 32 / 32 / 32 of 32 each |
| Native caption classification | 0/8 | 8/8 |

Provider-token recall is 90–95.83%, with precision of 86.54–90.20%. These order-independent values retain provider spelling, diacritic, and figure-text errors. Exact segment and pair counts remain lower in the OCR modes because an incorrectly recognized segment cannot establish a correct labelled pair. Table scoring requires one table with the expected row count and compares cells at their labelled row and column positions. The report preserves per-case results, including extra or fragmented tables.

Searchable outputs match the corresponding source scans pixel-for-pixel when rendered with Poppler at 96 DPI. The evidence also records this bounded visual check; it does not prove all renderers or resolutions. Full-page scans have no separate figure region, so OCR and readback do not classify their caption even when its text survives. Broader producers, scripts, paragraph-direction metadata, vertical writing, and scan figure segmentation remain open in [the roadmap](ROADMAP.md).

## Turning discovery into regression proof

An external-corpus observation is a lead, not a permanent test by itself. Reproduce the issue, identify the owning format contract, minimize the input without removing the defect, verify redistribution terms and provenance, and add the smallest useful fixture to that owner's curated corpus. The focused test should assert the affected semantic, diagnostic, security, or round-trip contract—not merely that a historical file opens.

The open roadmap item to expand cross-producer fixture corpora remains the long-term owner for that promotion work. This lane supplies repeatable discovery and accounting; curated owner tests supply durable release evidence.
