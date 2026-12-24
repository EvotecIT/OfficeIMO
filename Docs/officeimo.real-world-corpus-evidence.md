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

OfficeIMO reads Word, Excel and PowerPoint files with its own package and XML layer. The differential lane compares those reads with the Open XML SDK, as an independent reference, on third-party test files rather than on our own fixtures. Only this runner references the SDK; the OfficeIMO packages don't. With `--operation openxml-differential`, the runner reads every file that claims an Open XML format (by extension, or by content when the extension says nothing) through both sides:

| Lane | Files | OfficeIMO side | Reference |
| --- | --- | --- | --- |
| `package` | all | the owned package layer: parts with a content type, every relationship | `System.IO.Packaging` |
| `word-body-paragraphs` | Word | the owned paragraph text read | the SDK's body paragraph `InnerText`, markup compatibility processed as Office 2007 |
| `word-text-projection` | Word | the Reader's text projection (streamed, or through the Word model) | the Reader's text-and-metadata projection, always through the Word model |
| `slide-paragraphs` | PowerPoint | the owned slide paragraph read | the SDK's DrawingML paragraph `InnerText`, slide by slide |
| `powerpoint-text-projection` | PowerPoint | the Reader's text projection (streamed, or through the PowerPoint model) | the Reader's text-and-metadata projection, always through the PowerPoint model |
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

## Excel formula results

With `--operation excel-formulas`, the runner measures how often recalculating a workbook gives the results Excel saved in it. For each workbook it reads every formula cell's saved result straight from the worksheet XML or BIFF records, loads the workbook, discards the saved results, calculates, and compares each formula cell with its saved result.

| Outcome | Meaning |
| --- | --- |
| exact match | The same kind and the same value: equal numbers, identical text (case included), the same error, the same Boolean. |
| match with tolerance | Numbers that differ by at most 1E-9 of the larger one, or by at most 1E-9. Reported next to the exact matches, never merged with them. |
| mismatch | A different value or a different kind. A number never matches text, and an empty text is not a missing value. |
| no value | The engine left the cell without a result. |
| unsupported function | The engine doesn't have a function the formula calls. OfficeIMO leaves such a cell without a result, so this is a missing result of a formula that calls a documented Excel function outside its list. OneDocument answers with `#NAME?`, so there it is every `#NAME?` that isn't the saved result, whatever caused it. |
| formula not loaded | The engine has no formula in that cell, for example because it imported only the saved result. It counts as a failure even though the cell shows the right number. |

A saved result is **not testable**, and left out of the denominator, when the file alone can't reproduce it:

- the file doesn't record Excel as the application that last saved it (another producer, or none recorded), a recalculation is pending, or calculation is manual and not run on save;
- the formula has no saved result, whatever else applies to it;
- it uses `NOW`, `TODAY`, `RAND`, `RANDBETWEEN`, `RANDARRAY`, `CELL` or `INFO`, reads another workbook, needs external data (`RTD`, cube functions, `WEBSERVICE` and similar), or calls a macro or add-in function;
- it is part of a circular reference in a workbook that iterates;
- Excel saved `#NAME?` for a function newer than the version that saved the file, or a newer error type the file can only store as an older one;
- it reads, directly or through other formulas, a cell left out for one of these reasons. A missing saved result alone doesn't spread, but a `NOW()` saved without one still does;
- it may read such a cell, because the file doesn't tell which cells an `INDIRECT`, an `OFFSET` or a relative reference in a defined name points at.

`OFFSET` and `INDIRECT` are recalculated often, but their results depend only on the workbook, so they are tested unless they read, or may read, a cell left out above. The runner works out their targets from literals, single cells, joined text, sums and defined names, with the values saved in the file. The cell an `OFFSET` starts from doesn't count as read once its target is known, and neither does the argument of `ROW`, `ROWS`, `COLUMN` or `COLUMNS`, unless the formula also reads it elsewhere. When that isn't enough to find the target, the formula is left out only if the workbook (for `OFFSET`, the sheet it starts on) has a cell that is left out. Formulas with `#REF!` in them are tested too: Excel defines their result. Cells an array formula or data table fills are discarded with the others but only the first one is compared; a formula that reads any of them depends on the array formula or data table. A data table depends on the formulas and input values along its top and left edges. Defined names are followed as the formula's sheet sees them, so a sheet's own name hides the workbook's name of the same spelling, and a table column such as `Table1[Amount]` is never taken for a name. Neither is a variable of `LET` or a parameter of `LAMBDA`. A sheet can be called `Budget.xls`: a reference to it is not a reference to another workbook. `.xlsb` files are not covered, and appear under workbooks whose saved results were not read.

The list of results to discard comes from the file, not from the engine, and is the same for every engine. When an engine loses a formula on load and keeps its saved result as an ordinary value, that value is cleared too: the cell counts as not loaded, and the formulas that read it find it empty instead of finding Excel's answer. The engines need different calls for this. OfficeIMO's `ClearCachedFormulaResults` covers formulas and the cells their arrays fill, so the runner clears the remaining cells with `Clear(ExcelClearOptions.Values)`, which keeps the label of a table's header cell. OneDocument has no call for the whole workbook, so the runner calls `ClearValue` on every cell in the list.

The report has three rates. Exact, and exact or with tolerance, count the testable formulas of the workbooks that finished. The overall rate adds every saved result of workbooks that failed, timed out or hit a limit, counted as wrong. That includes workbooks the package limits reject before any engine loads them. A second worker counts those results. When it fails or times out too, or a run's `--deadline-seconds` has passed before it starts, the results are missing from the overall rate and the workbook is listed with the ones whose saved results were not read, so check that list as well.

Failures are grouped by cause. A failure starts at a formula whose own inputs were right, and the failed formulas that read it are counted with it, so one broken cell at the top of a model doesn't look like a thousand bugs. Causes are described by functions, kinds of value and formula features. File names, formulas and values stay out of the report unless `--include-source-names` and `--include-difference-text` ask for them.

To fetch the corpora and measure them, outside the repository:

```powershell
./Build/Run-ExcelFormulaCorpus.ps1 -OutputDirectory <scratch>/excel-formulas
```

`-Corpus` selects some of them and `-SkipFetch` reuses what is already there. `-Engine officeimo,onedocument` also measures the published `RecursiveAI.OneDocument.Spreadsheets` package on the same formulas under the same rules; only this opt-in build of the runner references it. Discarding the saved results is stricter than recalculating on top of them, as published accuracy figures often do: an engine that calculates `INDIRECT` before the cells it points at then reads an empty cell instead of the saved value.

| Corpus | Contents |
| --- | --- |
| `govdocs1-xls` | 201 `.xls` files from Govdocs1 chunks 000 to 004, pinned by archive SHA-256: government documents, mostly from 1997 to 2009. |
| `govdocs1-xlsx` | The 37 `.xlsx` files Govdocs1 publishes as one archive. |
| `apache-poi`, `libreoffice`, `closedxml`, `exceldatareader`, `calamine`, `openxml-sdk` | Those projects' test files, pinned by commit, file count and content hash in `Build/RealWorldCorpus/excel-formula-corpus-sources.json`. |

Each corpus has its own report and the rates must not be averaged. Test files collect edge cases and past bugs on purpose, so their rates say which cases fail, not how an ordinary workbook fares. The Govdocs1 rates are closer to that, but they are weighted by formula: one large workbook can hold a third of a corpus. Read them with the number of workbooks where every testable formula matched, exactly or with tolerance; such a workbook can still hold formulas that were left out.

The saved results are only as good as the file. A few workbooks hold results Excel itself never refreshed, and results of `TEXT` and similar functions follow the regional settings of the computer that saved them, which the file doesn't record. Both count as mismatches here. A match on these files says nothing about functions they don't use; the oracle workbooks made with `Build/Verification/New-Excel*Oracle.ps1` check functions one at a time.

The lane is not part of a workflow and has no threshold. Timeouts are wall-clock time, so run it on a machine that isn't busy.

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

### December 2026 DOCX to PDF sample

This comparison uses published Microsoft Word PDFs from [the December fixtures](https://huggingface.co/datasets/arthrod/neurotic_docx_bench-fixtures/tree/eca24929304bc2194fa3bc8db66e63cf3fefa2a0/editions/2026-12) (ODC-By) and the [pinned scorer and published results](https://github.com/jandira-tech/neurotic_docx_bench/tree/c68704cee03558c7d5da37354b025a63b375a131/results). It measures 199 of the 1,000 documents. It does not update the full benchmark or the published 3.6.2 result.

Within each `state` in `convert_1000.csv`, sort by numeric page count and then DOCX SHA-256. Number each group from zero. Select positions where `index % 5 == 2` and reserve those where `index % 20 == 7` for the holdout. The development set has 707 Word pages across 66 clean documents, 65 with tracked changes, four with comments and 14 with both. The holdout has 219 pages across 22, 22, one and five documents respectively. Row numbers below count data rows from one in the original fixture list.

The PDF run used a local copy of `Build/Run-WordFidelityBenchmark.ps1` with the two CSV subsets and only the selected files downloaded. Each DOCX and PDF matched its manifest hash. Both builds used Release on .NET 10, the same installed fonts on macOS, the default `WordDocument.Load` and `SaveAsPdf` options, one process per document, a 180-second limit, two scoring jobs and the NumPy scorer at 144 dpi. The second run converted every file again. The scorer checked its saved results against the reference and output hashes, resolution and scorer version. Missing conversions count as zero.

| Revision | Sample | Scored | Mean | Median | Documents with a page-count mismatch |
| --- | --- | ---: | ---: | ---: | ---: |
| Master `82864cfe` | Development | 149/149 | 69.86 | 76.01 | 16 |
| Updated export `e6c19508` | Development | 149/149 | 70.30 | 76.01 | 13 |
| Master `82864cfe` | Holdout | 50/50 | 71.11 | 75.61 | 4 |
| Updated export `e6c19508` | Holdout | 50/50 | 71.78 | 76.83 | 4 |

The original comparison used master `8ea3a060` and export `90c9d95f`. Corrections for CRLF pairs and visible deleted text left all 199 PDFs unchanged. After the PDF engine changed on master, both builds in the table converted the full sample again. All 199 PDFs on each side matched the corresponding original output byte for byte, including the holdout. The page comparisons and score changes below apply to both runs.

#### What changed on the page

The first comparison grouped errors by the number of documents affected and the sum of their shortfalls from 100. Groups overlap. The shortfalls include all errors on those documents, so they give upper bounds on what a single fix could recover.

| Observation on master | Documents out of 149 | Total points below 100 |
| --- | ---: | ---: |
| Median vertical offset of at least one point on matched lines | 52 | 2,486 |
| Fewer than 85% of Word's text lines found | 37 | 1,468 |
| Different page count | 16 | 910 |
| Different most frequent font family | 9 | 442 |
| Median horizontal offset of at least one point on matched lines | 5 | 251 |

The line check compares the text extracted by PyMuPDF with whitespace removed and repeated lines counted. The offset check aligns those sequences in reading order and compares the absolute differences in left edges and first baselines for same-page matches longer than five characters. Three files had no such match. Font names ignore common style and PostScript suffixes. These diagnostics are separate from the benchmark score.

The mean rose by 0.44 points on the development set and 0.67 on the holdout, below the 15-point target. Across both sets, 16 scores went up, five went down and 178 stayed the same. The total absolute page-count error fell from 30 pages to 23. The largest improvements were concentrated in a few documents.

- Mixed-font line spacing changed 10 development documents and seven holdout documents. On row 0712, the tallest face had stretched unrelated lines, pushing a four-page document onto five pages. The updated export uses four.
- The horizontal and typographic font metrics agree on a smaller line box than the Windows clipping bounds in the Palatino face used by row 0567. Using that box reduced 16 pages to Word's 11.
- Literal tabs and line endings inside text nodes changed rows 0220 and 0318. Explicit tab stops and breaks still advance the text.
- Deleted fields with cached results had moved all notes to the end of row 0628. Keeping notes on the reference pages restored the page count from 51 to 52.

The table includes every score change. All 199 documents converted on both builds. Of 38 changed PDF files, 21 had different pages when rendered at 144 dpi. For those 21, a control build with only the paragraph line-height change reverted reproduced the original pages in all 17 mixed-font cases and the updated pages in the other four. The remaining cases were classified from their markup, font metrics and rendered differences.

| Sample | Fixture row | Master | Updated | Change |
| --- | ---: | ---: | ---: | ---: |
| Development | 0628 | 41.826 | 60.436 | +18.611 |
| Development | 0567 | 38.847 | 52.786 | +13.939 |
| Development | 0712 | 42.181 | 54.871 | +12.690 |
| Development | 0220 | 48.720 | 59.105 | +10.385 |
| Development | 0443 | 46.661 | 52.982 | +6.321 |
| Development | 0453 | 78.283 | 81.522 | +3.238 |
| Development | 0318 | 37.293 | 38.273 | +0.980 |
| Development | 0669 | 47.957 | 48.066 | +0.109 |
| Development | 0022 | 37.407 | 37.420 | +0.013 |
| Development | 0472 | 41.378 | 41.349 | -0.028 |
| Development | 0618 | 41.115 | 41.074 | -0.041 |
| Development | 0095 | 65.309 | 65.220 | -0.089 |
| Development | 0746 | 79.894 | 79.796 | -0.098 |
| Development | 0808 | 81.987 | 81.739 | -0.248 |
| Holdout | 0694 | 66.113 | 78.823 | +12.710 |
| Holdout | 0444 | 67.455 | 78.975 | +11.521 |
| Holdout | 0152 | 85.270 | 89.303 | +4.033 |
| Holdout | 0577 | 77.648 | 80.755 | +3.107 |
| Holdout | 0777 | 81.401 | 83.109 | +1.708 |
| Holdout | 0958 | 78.511 | 78.919 | +0.408 |
| Holdout | 0369 | 55.506 | 55.523 | +0.017 |

Even a perfect result on all 44 documents with a page-count difference or low line overlap could add only 12.63 points to the development mean. Table widths, wrapping around floating objects, heading indents, font substitutions and header placement need different fixes. The 33 documents containing body anchors accounted for 1,318 points below 100, the 17 with header anchors for 716 and the four with floating tables for 239. Presence of an object alone does not establish that it caused the difference.

After the changes, 49 development documents still had a median vertical offset of at least one point, 37 had low line overlap and 13 differed in page count. The 41 with low overlap or a page-count difference accounted for 1,693 points below 100. Even perfect scores on those 41 documents would add only 11.36 points to the updated mean.

Review colors also differ. In 53 of the 79 development documents with tracked changes, the dominant text colors differed by at least 64 levels in one RGB channel. This check counted non-whitespace characters in PDF text spans and required one color to cover more than half of them in each PDF. It does not isolate a score penalty. Word can assign different colors to the same reviewer across sessions. The converter keeps its stable first-appearance order.

The side-by-side review compared selected Word pages with both exports. Row 0220 no longer has the extra vertical gaps before the main text. Rows 0567 and 0712 keep the correct page count, but revision colors and page numbers still differ. On pages 2 and 17 of row 0628, the notes appear below the corresponding text again. On page 6 of row 0095 a line moves to the preceding page, despite a small change in the document score. Row 0022 still leaves too much room above a table, 0415 lacks the page border, 0443 loses the watermark and 0746 places a logo over text. On page 4 of holdout row 0444 the table now ends at the same row as in Word. Holdout row 0515 still fits on three pages instead of four. These checks cover selected pages only.

#### Resource checks

Both revisions processed all 60 generated fixtures from the pinned benchmark under local process guards. On each, 32 outputs contained the expected control text according to `pdftotext` and 28 inputs stopped with diagnostics. Neither run crashed or hit a guard. The same inputs stopped both times.

- B4, B5, B10, X1, X2, X3 and X5
- D_sdt200, D_sdt300, D_sdt600, D_tbl200 and D_tbl300
- E2 through E6, Z2, Z3, Z5 and Z6
- Q1 through Q5, S6 and S9

Each worker had networking and child processes disabled, writes restricted to its own directory, a 5 GiB managed heap limit and guards at 6 GiB sampled resident memory, 512 MiB of PDF output and 300 seconds. Peak sampled resident memory was 2,353 MiB on master and 1,688 MiB after the change, both on B1. S8 contains 10,000 sections. Footnote width checks now run only for documents with notes and scan the sections once. The three paragraph-budget controls used the converter defaults. This local check does not exercise a custom three-paragraph policy, monitor loopback requests or reproduce the official hostile-input score.

#### Conversion time

The single timing run used `8ea3a060` and `90c9d95f`, before the two whitespace corrections and the later PDF engine update. In this interleaved comparison on Apple silicon with macOS 27.2.1, the .NET 10.0.404 SDK and 10.0.15 runtime, both builds used Core, Word, Word.Pdf and Pdf 4.0.0 from source. Eight [example templates](../Sources/OfficeIMO.Examples/Templates) produced identical PDF bytes, page counts and extracted text on both builds before timing. The inputs were BasicDocument, BasicDocumentWithBookmarks, BasicDocumentWithImages, DocumentWithFields, DocumentWithFootNotes, DocumentWithSection, DocumentWithTables and ListsCreatedByWord. Four rounds alternated which build ran first per file. The 32 fresh worker processes per revision took 14.016 seconds on master and 13.933 seconds after the change, including startup. The median paired time ratio was 1.000. This comparison covers unchanged output only.

<details>
<summary>Published converters on the same document IDs</summary>

The means below include zeros for failures. They use the published per-document results, which reflect the original hosts, fonts, converter options and scoring backends. The local comparison used the same conditions for both builds.

| Published converter | Development mean | Holdout mean |
| --- | ---: | ---: |
| docx-editor-2.42.1-best-effort | 79.76 | 83.09 |
| jubarte-0.21.0-python | 78.71 | 78.70 |
| jubarte-0.21.0-mcp-rust | 78.71 | 78.70 |
| jubarte-0.21.0 | 78.71 | 78.70 |
| jubarte-0.21.0-mcp-python | 77.24 | 77.40 |
| carbone-5.18.0-onlyoffice | 67.40 | 66.39 |
| onlyoffice-docs-10.0.0.1 | 67.11 | 64.64 |
| jubarte-0.21.0-wasm-node | 66.94 | 64.95 |
| jubarte-0.21.0-wasm-browser | 66.94 | 64.95 |
| docx4j-17.3.7 | 64.78 | 64.41 |
| euro-office-9.3.8 | 64.02 | 62.22 |
| ranuts-document-0.0.9 | 63.74 | 61.98 |
| carbone-5.18.0 | 62.52 | 61.89 |
| f-office-core-0.4.2-node | 61.83 | 61.39 |
| f-office-core-0.4.2-browser | 61.83 | 61.39 |
| docxide-pdf-0.23.0-markup | 61.68 | 63.34 |
| ibisoffice-0.8.10 | 61.66 | 60.71 |
| collabora-code-26.04.6.2 | 61.15 | 59.09 |
| wordcraft-cli-0.19.1 | 61.13 | 62.07 |
| f-office-0.4.2-mcp | 60.98 | 59.32 |
| f-office-0.4.2 | 60.98 | 59.32 |
| gotenberg-9.11.1-markup | 60.23 | 58.24 |
| stirling-pdf-3.5.0 | 60.22 | 59.25 |
| libreoffice-wasm-2.7.2 | 60.08 | 58.86 |
| docxodus-17.1.0 | 58.98 | 54.60 |
| soffice-26.8.3 | 58.84 | 57.64 |
| libreoffice_convert_rust-0.1.0 | 58.84 | 57.64 |
| vibeoffice-2026.11.22 | 58.73 | 58.20 |
| folio-react-0.42.8 | 58.66 | 54.46 |
| docx-editor-2.42.1 | 58.53 | 58.24 |
| carbone-5.18.0-ice | 56.77 | 54.50 |
| convertx-0.20.0 | 56.48 | 55.61 |
| genoffice-0.14.96 | 56.12 | 52.90 |
| docxodus-17.1.0-docxodus-style | 55.68 | 51.40 |
| rdocx-0.17.0-markup | 55.68 | 53.59 |
| jodconverter-5.1.1 | 54.79 | 53.83 |
| jubarte-js-0.2.0-mcp | 54.59 | 53.47 |
| jubarte-js-0.2.0 | 54.59 | 53.47 |
| jubarte-js-0.2.0-browser | 53.83 | 51.83 |
| gotenberg-9.11.1 | 53.45 | 51.58 |
| docx2pdf-converter-2.1.1-linux | 52.93 | 51.89 |
| moalhaddar-docx-to-pdf-b532f3a | 52.65 | 51.98 |
| docxide-pdf-0.23.0 | 52.48 | 53.81 |
| docboss-0.3.0 | 51.84 | 50.72 |
| docxodus-viewer-0.8.0 | 51.36 | 50.09 |
| officeimo-3.6.2 | 50.91 | 50.41 |
| superdoc-editor-2.37.0-default | 49.57 | 48.07 |
| superdoc-editor-2.37.0 | 49.57 | 48.07 |
| rdocx-0.17.0 | 48.78 | 47.94 |
| office2pdf-0.11.1 | 48.52 | 45.77 |
| docxodus-viewer-0.8.0-default | 47.85 | 46.64 |
| pymupdf-pro-1.28.2 | 45.11 | 44.91 |
| calligra-26.08.3 | 42.82 | 42.99 |
| calibre-9.19.0 | 41.58 | 39.73 |
| xdocreport-2.2.0 | 41.37 | 39.29 |
| edentext-0.16.0-vector | 41.28 | 40.95 |
| dxpdf-0.8.1 | 39.92 | 40.12 |
| abiword-3.0.8 | 39.68 | 39.07 |
| calibre-9.19.0-default | 39.67 | 36.98 |
| minipdf-0.43.2 | 38.80 | 38.56 |
| weavon-0.2.0-mcp | 38.01 | 37.83 |
| weavon-0.2.0 | 38.01 | 37.83 |
| doc-ops-mcp-0.3.8 | 36.42 | 35.21 |
| docx-preview-0.4.1 | 36.35 | 36.23 |
| pandoc-3.14 | 36.31 | 36.92 |
| pdfitdown-4.2.0 | 35.96 | 34.78 |
| phpword-1.4.0-mpdf | 35.76 | 34.53 |
| edentext-0.16.0 | 30.70 | 28.93 |
| shiva-1.4.9 | 16.77 | 15.51 |
| doxx-0.1.4 | 0.00 | 0.00 |

</details>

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
