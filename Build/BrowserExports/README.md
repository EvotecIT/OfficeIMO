# Browser export verification

## CanopyX captures

The optional CanopyX adapter is qualified against an explicitly selected native source checkout. It introduces no CanopyX package into normal builds or shipped artifacts:

```powershell
dotnet run --project Build/BrowserExports/OfficeIMO.Browser.Interop.csproj -c Release -- . "$evidence/canopy" "--canopy=$canopySource"
# Opt-in native paging: 10,000/100,000 rows, four/twenty columns; --full also adds 250,000/1,000,000 rows at four columns.
dotnet run --project Build/BrowserExports/OfficeIMO.Browser.Interop.csproj -c Release -- . "$evidence/canopy-scale" "--canopy=$canopySource" --canopy-scale --full
# Native paged PDF: 10,000/100,000 rows, four/twenty columns, plain and styled.
dotnet run --project Build/BrowserExports/OfficeIMO.Browser.Interop.csproj -c Release -- . "$evidence/canopy-pdf-scale" "--canopy=$canopySource" --canopy-pdf-scale
npm --prefix OfficeIMO.JavaScript --script-shell pwsh run test:canopy-types -- "$evidence/npm" "$canopySource"
# Supply the native npm archive as the final argument to qualify both installed packages.
npm --prefix OfficeIMO.JavaScript --script-shell pwsh run test:canopy-types -- "$evidence/npm" "$canopySource" "$canopyNpmArchive"
```

The normal lane reads actual ordinary and reporting assets, records their hashes, and rejects a candidate that changes during the run. Each browser qualifies raw/display values, column order and visibility, filtered and selected-query captures after UI changes, unknown-count cursors, revision mismatch, in-flight source cancellation, grid disposal, the prepared host callback capture, a clicked export button and explicit diagnostics for custom renderers and relative links. Classic, compression-fallback and bounded worker paths produce independently read CSV/XLSX/PDF artifacts. XLSX validation checks schema, typed values, formats, tone precedence and hyperlinks; PDF validation checks ordered resolved text and link actions. Wide and compact screenshots complement the assertions.

The opt-in scale lanes generate native source pages on demand and await a 64 KiB file bridge. CSV/XLSX qualification checks every cell through 100,000 rows with four/twenty columns; `--full` also covers 250,000 and 1,000,000 rows with four columns. PDF qualification checks every resolved cell and ordered row ID at 10,000 and 100,000 rows with four/twenty columns in plain and styled tables. Ten-thousand-row cases use offset pages, a delayed sink and compression fallback; larger cases exercise unknown-count cursors and offset pages. Large completed files are removed after independent readback, retaining compact reports. Native source ID/cursor bookkeeping still grows with the record count. Diagnostic durations include native capture and acknowledged file delivery; they are not controlled performance comparisons. Rich PDF report preservation also uses the separate format qualification lane.

PDF table qualification uses the same HtmlTinkerX browser owner and a separate managed PDF reader:

```powershell
dotnet run --project Build/BrowserExports/OfficeIMO.Browser.Interop.csproj -c Release -- . "$evidence/pdf" --pdf "--comparison-assets=$assets"
# Use --stack=bundled for the older installed DataTables/Buttons pair.
# Opt-in scale adds 10,000/100,000-row plain/styled tables, four/twenty columns.
dotnet run --project Build/BrowserExports/OfficeIMO.Browser.Interop.csproj -c Release -- . "$evidence/pdf-scale" --pdf --scale
```

Qualify composed PNG, tagged PDF and portable drawing output against the current ES modules and classic bundle:

```sh
npm --prefix OfficeIMO.JavaScript run build
npm --prefix OfficeIMO.JavaScript run test:browser -- "$evidence/pdf-rich" --pdf-rich
```

This route serves modules over loopback HTTP and runs the same contracts against the classic bundle in each of the three engines. It checks exact RGB/alpha samples, every PNG filter, unsupported color profiles, resource ceilings, native-inflater cancellation, tagged paragraphs, figures and tables, ordinary row objects with string-tag getters, and oversized image fitting. A portable drawing checks overlapping paths, rectangular clipping, line caps and an explicitly embedded static TrueType face. Every emitted PDF opens without repair through the separate managed reader. Reports record browser versions and module/bundle hashes. Build intermediates stay in the requested evidence directory's `build` folder; rendered PDF and assistive-technology acceptance remain separate qualification.

The PDF lane checks Chromium, Firefox and WebKit, native/uncompressed/fallback streams, Polish text, Japanese text, supplementary symbols, repeated and spanned headings, multirow footers, totals, oversized text, paged input, slow sinks, cancellation and resource ceilings. Worker output transfers byte chunks to avoid WebKit worker Blob-read restrictions. Every document must open without repair in `OfficeIMO.Pdf`; ordered row IDs, complete long text, headings and expected values are independently checked. DataTables button scenarios run when verified comparison assets are provided. The ordinary workflow runs both installed pairs without host-timing gates. `--scale` records diagnostic durations and validates every cell in plain/styled tables at 10,000 and 100,000 rows with four/twenty columns; large PDFs are deleted immediately after readback. Rendered-page inspection with an independent PDF application remains separate visual proof.

## Professional PDF report qualification

`--pdf-professional` exercises the [executable service report](../../Sources/OfficeIMO.JavaScript.Examples/report-engine-job.mjs) over real filtered/selected DataTables and CanopyX captures. It runs Chromium, Firefox and WebKit with fresh sources for Blob and awaited sink delivery, producing twelve reports. The report uses a portrait summary/findings section, a captioned ChartForgeX-produced figure, a landscape inventory appendix and a portrait closing section. Summary metadata is supplied before the single-use inventory stream; the report does not enumerate that stream to compute its opening summary.

Serve the repository root through one loopback HTTP origin, including the current `Sources/OfficeIMO.JavaScript/dist` modules and `Sources/OfficeIMO.JavaScript.Examples/report-engine-job.mjs`. Run the interop entry directly with that origin, the [verified DataTables assets](#datatables-integration-and-comparisons) and the selected CanopyX source checkout:

```powershell
$origin = 'http://127.0.0.1:8765' # Existing server serving this repository root.
dotnet run --project Build/BrowserExports/OfficeIMO.Browser.Interop.csproj -c Release --artifacts-path "$evidence/pdf-professional/build" -- . "$evidence/pdf-professional" --pdf-professional "--module-url=$origin/OfficeIMO.JavaScript/dist" "--example-url=$origin/OfficeIMO.JavaScript.Examples/report-engine-job.mjs" "--comparison-assets=$assets" "--canopy=$canopySource"
```

Both URLs must use the same loopback HTTP authority. The lane records and rechecks the module graph, classic bundle, executable example, fixture and native grid hashes. DataTables uses the current installed stack and classic writer; CanopyX uses the module writer. Both profiles retain their real filter, selection, column order, typed values and resolved display contract. A delayed destination verifies backpressure, and cancellation during appendix enumeration must return the active source and release the stream lock.

The separate `OfficeIMO.Pdf` reader checks every selected cell and ordered ID, excludes hidden/unselected values, opens each file without repair, and verifies portrait/landscape page boxes, repeated headings, running section context, continuous page totals, bookmark hierarchy/destinations, finding links and list/caption ownership. Repeated visual headings and running decorations are inspected with artifact text enabled; logical reading order is checked without those artifacts. `professional-pdf-interop.json` and each browser/profile directory retain the compact reports and PDFs for independent inspection.

Run independent PDF syntax/text tools and inspect rendered opening, list continuation, caption/figure, first/continued appendix and closing pages separately. Reader success does not establish visual quality, assistive-technology behavior or PDF/UA conformance. This qualification lane and its native grid/browser dependencies remain opt-in and test-only.

## Semantic analytical PDF qualification

`--semantic-report` produces tagged analytical PDFs from an HFX-shaped host report through the actual export worker, both installed DataTables stacks, and native CanopyX offset/cursor captures. The default matrix runs these five profiles in Chromium, Firefox and WebKit. It exercises complex column headings, four-level group sections, ancestor subtotals, wide column bands, continued detail, repeated identifiers, bookmarks and links. The HFX-shaped profile qualifies the worker contract; it does not establish adoption by an HFX product.

Build the current JavaScript modules and serve the repository root through an existing loopback HTTP origin. Supply the [verified comparison assets](#datatables-integration-and-comparisons) and a selected CanopyX asset directory containing `canopyx-reporting.js`, `canopyx-reporting.css`, `canopyx-filter-editor.js`, `canopyx-filter-editor.css` and `canopyx-export.js`:

```powershell
npm --prefix OfficeIMO.JavaScript run build
$origin = 'http://127.0.0.1:8765' # Existing server serving this repository root.
$assets = "$evidence/comparison-assets" # Populated by fetch-comparison.mjs.
$canopyAssets = '/path/to/selected/canopy-assets'
dotnet run --project Build/BrowserExports/OfficeIMO.Browser.Interop.csproj -c Release --artifacts-path "$evidence/semantic/build" -- . "$evidence/semantic" --semantic-report "--module-url=$origin/OfficeIMO.JavaScript/dist" "--comparison-assets=$assets" "--canopy-assets=$canopyAssets"
# Separate readback requires a Python environment with pypdf and an installed qpdf.
python3 Build/BrowserExports/verify-semantic-report.py "$evidence/semantic"
```

Use `--engine=Chromium`, `--engine=Firefox` or `--engine=WebKit` to select one engine. `--semantic-profile` accepts `hfx-worker`, `datatables-bundled`, `datatables-current`, `canopyx-offset` or `canopyx-cursor`. Reports default to English; `--semantic-language=pl` requires `--semantic-profile=hfx-worker`. The independent verifier accepts one generated PDF or its evidence directory, and `--qpdf=/path/to/qpdf` when qpdf is not on `PATH`.

The producer records and rechecks module, bundle, fixture, font and native asset hashes. It retains each PDF with an expected-contract `.pdf.json` sidecar, browser errors and source/projection/cancellation results, plus the aggregate `semantic-report-interop.json`. These sidecars belong to this fixture route; the verifier is not a general validator for arbitrary PDFs.

The separate qpdf/pypdf readback writes `semantic-independent-report.json`. It checks structure ownership, marked-content and annotation associations, header identities/spans and explicit cell associations, logical source order exactly once across bands, source-derived summary values, bookmarks and link targets. Physical checks separately verify repeated IDs and authored ancestor-context lines in the expected order; repeated visual context must not duplicate the logical report content.

Structural and physical-text success does not establish rendered quality, native-reader selection or navigation behavior, assistive-technology acceptance, or PDF/UA conformance. Inspect representative rendered pages and qualify heading/table/link navigation in a named reader and assistive-technology version separately. The browser producer and independent readers remain opt-in verification tools, outside shipped runtime requirements and timing-based correctness gates.

## Build and package checks

The verification runner uses the repository's pinned .NET SDK, Node 18 or newer and PowerShell 7 for the wrapper commands. Browser installation, sessions and captures use the existing test-only HtmlTinkerX/Playwright package. The runner is outside the normal solution and is not packable; neither distributed OfficeIMO package acquires browser tooling. Excel and LibreOffice spot checks remain optional independent application proof.

The `--links` correctness lane qualifies portable cell links in all three browser engines. It checks numeric/date XLSX values and relationship coordinates through both managed readers and the Open XML SDK, then reads PDF URI actions, Unicode tooltips and page-fragment rectangles independently. Classic and compression-fallback lanes produce Blobs; the worker lane writes to a byte destination and transfers chunks to avoid host-specific worker Blob read limitations. Each lane also checks raw/display CSV semantics. Use `--validate-links <fixture-directory>` to read the captured small link fixtures without launching a browser.

Build and run the TypeScript package before the C# tests:

```powershell
$evidence = '/path/to/task-evidence'
npm ci --ignore-scripts --prefix OfficeIMO.JavaScript
npm --prefix OfficeIMO.JavaScript --script-shell pwsh test
npm --prefix OfficeIMO.JavaScript --script-shell pwsh run test:consumer
dotnet test Sources/OfficeIMO.JavaScript.Assets.Tests/OfficeIMO.JavaScript.Assets.Tests.csproj -c Release
# The CSV contract is also part of the ordinary CSV suite.
dotnet test Sources/OfficeIMO.Csv.Tests/OfficeIMO.Csv.Tests.csproj -c Release --filter FullyQualifiedName~CsvBrowserExportVectorsTests
npm --prefix OfficeIMO.JavaScript --script-shell pwsh run test:browser -- "$evidence/browser"
./Build/BrowserExports/Test-NpmConsumer.ps1 -EvidenceDirectory "$evidence/npm"
dotnet run --project Build/BrowserExports/OfficeIMO.Browser.Interop.csproj -c Release -- --validate-directory "$evidence/npm"
./Build/BrowserExports/Test-NugetConsumer.ps1 -EvidenceDirectory "$evidence/nuget"
npm --prefix OfficeIMO.JavaScript --script-shell pwsh run sizes -- "$evidence/sizes.json"
```

`npm test` runs the strict compilation, committed-bundle check and Node tests. The separate consumer check imports every public subpath with strict compiler options and positive/negative type contracts. The npm consumer installs the real archive into an isolated application, uses the package's pinned test compiler, executes all subpaths and checks that no runtime dependencies were installed. The NuGet consumer restores the actual asset archive into a task-local package directory and verifies all fourteen byte/hash contracts on .NET 8 and .NET 10.

The shared XLSX manifest is `Sources/OfficeIMO.TestAssets/JavaScript/xlsx-writer.json`; CSV vectors are in `Sources/OfficeIMO.TestAssets/CSV/browser-exports.json`. A C# test invokes the Node fixture producer and validates every generated file using the shared `JavaScriptWorkbookContract`. Both OfficeIMO.Excel and OfficeIMO.Reader.Excel open the workbooks, expected cells/styles/parts are checked, and the Open XML SDK validates each document. The CSV contract compares TypeScript bytes with independently generated OfficeIMO.Csv bytes.

The report PNG fixture comes from the published MIT-licensed ChartForgeX 1.8.2 package: `Chart.Create().WithTitle("Report latency").WithSize(420, 240).WithTheme(ChartTheme.ReportLight()).WithXAxis("Sample").WithYAxis("Milliseconds").AddBar("Latency", new[] { new ChartPoint(1, 12), new ChartPoint(2, 8), new ChartPoint(3, 15) }).ToPng()`. The manifest records its producer and SHA-256. Verification consumes those fixed bytes; it does not install ChartForgeX. The browser report lane places two native report tables, free-form merged regions and the chart worksheet in one workbook, in both Blob and streamed output and both compression modes. Independent ZIP traversal compares the embedded PNG with the producer bytes.

The browser command owns a temporary server bound to `127.0.0.1` for the actual ESM graph. It waits for its child verification process and closes the server in `finally`. Classic scripts and report downloads are tested through `file://`. Chromium, Firefox and WebKit cover public layers, shared fixtures in both compression modes, escaping, worker exports, cancellation, limits and the two existing offline examples. Append `--engine=WebKit` for a focused browser reproduction. The command's normal lane always runs all three engines and the row-limit checks.

Every browser-produced XLSX, including worker and example downloads, is opened and SDK-validated. Every positive Node test artifact can also be captured and qualified:

```powershell
$env:OFFICEIMO_JS_TEST_OUTPUT = "$evidence/node-workbooks"
npm --prefix OfficeIMO.JavaScript --script-shell pwsh test
dotnet run --project Build/BrowserExports/OfficeIMO.Browser.Interop.csproj -c Release -- --validate-directory "$evidence/node-workbooks"
```

`OFFICEIMO_JS_EVIDENCE_DIR` optionally retains the ordinary C# test's generated corpus beneath a caller-owned evidence directory. Without it, the test uses and deletes a unique temporary directory. Browser reports record engine/version, layer assertions, workbooks, CSV counts, worker/limit coverage and runtime errors. Example screenshots capture wide/compact states; screenshots complement the download assertions, and `--no-screenshots` leaves them out where nobody looks at them. `--ordinary-output` builds the runner into the projects' own `bin` and `obj` folders, so that later commands can use `--no-build`.

Host-dependent measurements stay explicit. Comparison runs require the native baseline and at least one OfficeIMO lane; select `-Qualification` for OfficeIMO-only measurements:

```powershell
node Build/BrowserExports/measure.mjs "$evidence/measurements"
dotnet run --project Build/BrowserExports/OfficeIMO.Browser.Interop.csproj -c Release -- . "$evidence/scale" --scale
```

The measurement script compares actual inline-string worksheet XML with an equivalent shared-string representation using the same compressor, and measures the generated bundles. The scale runner writes 100,000 rows by 20 columns for XLSX/CSV, validates output and records responsiveness and available heap metrics. These timing/memory measurements do not become ordinary CI correctness envelopes.

`Check-Excel.ps1` and `check-libreoffice.py` preserve optional application spot checks. They do not install, ship or invoke either application as a product dependency.

## Worker execution and report workbench

The optional execution entry has a focused three-engine lane for projected rows, portable cells and Dates, acknowledged output, cancellation, disposal, limits and reuse:

```sh
npm --prefix OfficeIMO.JavaScript run build
npm --prefix OfficeIMO.JavaScript run test:browser -- "$evidence/execution" --execution
```

The website workbench uses the shared executable `Sources/OfficeIMO.JavaScript.Examples/report-engine-job.mjs` for its Excel, PDF and CSV exports. Serve the built website over loopback HTTP, then exercise actual controls and downloads:

```sh
dotnet run --project Build/BrowserExports/OfficeIMO.Browser.Interop.csproj -c Release -- . "$evidence/workbench" --report-engine --site-url=http://127.0.0.1:51381/report-engine/
```

This lane independently reads empty and populated exports, checks typed numbers and explicit UTC dates, and verifies chart formulas/caches. It also checks cancellation after progress, retry after font or module loading fails, keyboard navigation, compact/wide layouts, both themes and links from the neighboring converter. Captures still need visual inspection. Website build/deployment and assistive-technology acceptance are separate from these browser checks.

## Image and font resource measurements

Use a separately compiled baseline `dist` tree from a known source revision:

```powershell
./Build/BrowserExports/Run-ResourceComparison.ps1 -BaselineDist /path/to/baseline/dist -OutputRoot "$evidence/resources" -Plan
./Build/BrowserExports/Run-ResourceComparison.ps1 -BaselineDist /path/to/baseline/dist -OutputRoot "$evidence/resources" -WarmupCount 1 -IterationCount 3
```

The opt-in runner delegates repetitions and rotated ordering to PSPublishModule/PowerForge. It requires Node, qpdf and Poppler's `pdftotext` for validation; these are not product dependencies. PNG cases measure complete uncompressed PDF Blob generation from deterministic filter-0, 8-bit RGBA inputs at 2048 and 4096 pixels square. Font cases measure intake of the supplied Carlito and Japanese TrueType files; their PDF generation is outside the measured interval. Complete PDF hashes, independently inspected image planes and extracted font text must pass for every sample, including warmups. Large PDFs are removed after successful validation.

Results record the source graph and fixture hashes, raw samples, Node process peak RSS, memory snapshots, CPU time, timer gaps and host load/CPU context. Peak RSS includes process startup and native allocations, and is not JavaScript heap or whole-system memory. Timings on a busy, unpinned host describe that run; preserve losses and variation, and do not generalize this PNG profile to all images, font scripts or document formats. These measurements do not run as ordinary correctness gates.

## Complete report workload comparison

`Run-ReportWorkloads.ps1` compares an immutable standalone OfficeIMO module with the current module through the shared PowerForge benchmark runner:

```powershell
./Build/BrowserExports/Run-ReportWorkloads.ps1 -BaselineBundle /path/to/baseline/officeimo.mjs -OutputRoot "$evidence/reports" -Plan
./Build/BrowserExports/Run-ReportWorkloads.ps1 -BaselineBundle /path/to/baseline/officeimo.mjs -OutputRoot "$evidence/reports" -WarmupCount 1 -IterationCount 3
```

Named reference modules can share one rotated cohort instead of separate pair runs:

```powershell
$references = @{ m8 = '/path/to/m8/officeimo.mjs'; m9 = '/path/to/m9/officeimo.mjs' }
./Build/BrowserExports/Run-ReportWorkloads.ps1 -BaselineBundles $references -OutputRoot "$evidence/references" -Cases tagged-pdf-10000-sink,tagged-wide-inventory-pdf-10000-sink -EquivalentBaselineCases tagged-wide-inventory-pdf-10000-sink -Engine m8,m9,current -Plan
```

Declare a wide baseline equivalent only when it implements the same complete bands, repeated identifiers and ordered values. The runner checks actual output in every lane. Each sample uses a fresh Node process, with imports before engine timing and fresh JIT state. PowerForge warmup children exit before measured children; this is module-preloaded export latency, rather than persistent warm-session latency.

The six-column inventory/assessment corpus contains literal identifiers, asset names, report statuses, numbers and UTC dates. Cases cover CSV, plain/styled XLSX, compressed PDF, and tagged reports at 10,000 and 100,000 rows. Sink and Blob cases have separate delivery contracts. Lazy input construction is included; module loading and independent validation are excluded from engine time. Every measured and warmup artifact must pass independent value readback; PDFs also pass qpdf and tagged-cell checks. Successful bulky outputs are removed after validation, while failures and their measurements remain visible.

Reports retain source/input hashes, all rotated samples, time to first sink acceptance, completion time, output bytes, process-lifetime peak RSS, sampled JavaScript heap and timer gaps. Peak RSS includes native/runtime/startup memory; sampled heap can miss synchronous peaks. Blob output retains the completed document, and compression can retain native working memory. These opt-in observations apply to the declared workload and host, rather than ordinary CI timing thresholds or a constant-memory guarantee.

The editable service-analysis case calls the shared report example with 100,000 rows, live status rules, three numeric formulas and a chart bound to the visible summary. Run it separately as current-only diagnostics; an older snapshot report performs different work and is not its comparison baseline:

```powershell
./Build/BrowserExports/Run-ReportWorkloads.ps1 -BaselineBundle /path/to/baseline/officeimo.mjs -OutputRoot "$evidence/editable-analysis" -Cases editable-analysis-xlsx-100000-sink -Engine current -Compare:$false -WarmupCount 1 -IterationCount 3
node Build/BrowserExports/report-workloads.mjs contracts --manifest "$evidence/editable-analysis/workloads.json" --case editable-analysis-xlsx-100000-sink --output "$evidence/editable-analysis/functional.xlsx" --python python3
```

Independent readback checks every source cell, finite formula/cache ranges, validation and chart references, and the two visible sheets. The separate functional run checks slow stored output, cancellation and source release, plus a held compressed-data write. Native compression can buffer input while a compressed write awaits acknowledgement; the functional observation checks that source consumption stops before the complete input drains rather than assuming that every compressed write stops it immediately. Keep these observations outside throughput measurements.

## Independent table-engine measurements

`Run-TableEngineComparison.ps1` measures a common flat CSV/XLSX/PDF contract through supported public APIs. It uses an explicit private dependency directory outside the checkout, with exact installed versions, a lockfile and a reviewed test-only license receipt. It never installs packages or adds dependencies to the product. The receipt contains `testOnly: true`, `reviewed: true`, and a `packages` array of exact `name`/`version` pairs; retain the inspected license files and artifact hashes with it.

```powershell
./Build/BrowserExports/Run-TableEngineComparison.ps1 -OfficeImoModule ./Sources/OfficeIMO.JavaScript/bundles/officeimo.mjs -Dependencies /path/to/private/dependencies -LicenseReceipt /path/to/license-review.json -Binary /path/to/OfficeIMO.Browser.Interop.dll -OutputRoot "$evidence/table-plan" -Engine officeimo,papaparse,exceljs,exceljs-stream,pdfkit,pdfmake,jspdf -Mode fresh -Plan
# Use a fresh output root, omit -Plan, and start with the three bootstrap cases for a smoke run.
```

Select only exact available engines; unavailable packages must be reported rather than substituted. `exceljs` uses its document workbook; `exceljs-stream` uses the Node-only streaming workbook with committed rows. Both include completion and materialization of the entire output buffer, so the streaming lane does not establish constant-memory file delivery. PDFKit uses its public table API and page callback, with space reserved for repeated headings before continuation rows are measured. The separate `probe` operation helps qualify an adapter before starting a cohort.

CSV uses quoted fields, comma delimiters, CRLF and no BOM. XLSX keeps numbers numeric and strings literal, with fixed column widths; both standard inline and shared strings are accepted. PDF uses the same frozen Carlito files, A3 landscape page, six-point text, repeated headings and fixed column positions. The common values, fonts and public geometry settings do not make the engines' pagination identical: retain actual page counts with the results, without claiming identical physical layout or pixel work. All PDF file intake and per-document font parsing occur inside generation; operating-system file caches apply. Each operation includes complete binary-buffer materialization, including UTF-8 encoding, Blob reads or stream concatenation. Later file writing and independent validation are excluded.

`fresh` uses a new process with its module preloaded and fresh JIT state. `cold` reports public import plus the first completed export separately; the OfficeIMO lane imports its complete root bundle, so it does not measure narrower `/csv` startup. `warm` preserves one engine/case process across PowerForge's actual warmups and measured requests, while creating a fresh document each time. Warm process-lifetime RSS includes earlier exports and cannot be compared as a per-export peak. PowerForge controls rotated ordering, repetitions and statistics; every successful measured and warmup output requires independent readback, including XLSX schema and PDF qpdf checks. Failed lanes and incomplete artifacts remain visible, and the wrapper closes its own sessions on all exit paths.

The common flat profiles do not establish equivalence for hierarchical summaries, formula editing, tagging, wide-band context, worker cancellation or native grid paging. Keep those real-consumer qualification contracts separate. Results describe the declared workloads and host; they do not establish a universal fastest-engine claim.

## Grouped analytical report qualification

The `--grouped-report` profile consumes real filtered/selected DataTables captures from both pinned version pairs and a native CanopyX capture. The host explicitly orders by the grouping field and supplies stable column IDs, renamed/reordered headings and display labels. The shared executable report job writes XLSX and PDF; the adapters retain grid capture ownership.

```powershell
$origin = 'http://127.0.0.1:8765' # Existing server serving this repository root.
dotnet run --project Build/BrowserExports/OfficeIMO.Browser.Interop.csproj -c Release --artifacts-path "$evidence/grouped/build" -- . "$evidence/grouped" --grouped-report "--module-url=$origin/OfficeIMO.JavaScript/dist" "--example-url=$origin/OfficeIMO.JavaScript.Examples/report-engine-job.mjs" "--comparison-assets=$assets" "--canopy=$canopySource"
# Re-read retained files without another browser run.
dotnet run --project Build/BrowserExports/OfficeIMO.Browser.Interop.csproj -c Release -- --validate-grouped "$evidence/grouped"
```

The three-engine profile checks Blob and slow-sink exports, a bounded worker handoff, empty captures, cancellation and recurrence rejection. XLSX readback validates typed data, finite formula ranges/caches and native outlines. PDF readback validates every source record, group/grand averages, continuation labels and explicit page-counter labels. A host-authored footer is checked separately from the table body margin. Native Excel edit, recalculate, collapse and save/reopen evidence remains a separate application check.

The canonical ReportWorkloads runner includes opt-in `grouped-analysis-xlsx-100000-sink` and `grouped-analysis-pdf-5000-sink` cases. They measure the OfficeIMO grouped workflow with independent content validation; there is no equivalent earlier grouped writer to use as a speed baseline. Keep timing and memory observations outside ordinary correctness gates and report the captured host load and source hashes. A separate equivalent flat-report comparison can detect overhead in unchanged default paths.

## Composable hierarchical report qualification

The `--analytical-report` profile exercises the shared `analytical-report-job.mjs` against real filtered and selected DataTables and CanopyX captures. Three hidden grouping keys produce nested portfolio, environment and owner summaries without becoming visible columns. XLSX combines context, editable grouped details and an overview chart in one workbook. PDF combines an introduction, optional host overview/figure, landscape grouped details and portrait next actions in one document.

```powershell
dotnet run --project Build/BrowserExports/OfficeIMO.Browser.Interop.csproj -c Release --artifacts-path "$evidence/analytical/build" -- . "$evidence/analytical" --analytical-report "--module-url=$origin/OfficeIMO.JavaScript/dist" "--example-url=$origin/OfficeIMO.JavaScript.Examples/analytical-report-job.mjs" "--comparison-assets=$assets" "--canopy-assets=$canopyAssets"
dotnet run --project Build/BrowserExports/OfficeIMO.Browser.Interop.csproj -c Release -- --validate-analytical "$evidence/analytical"
```

`$canopyAssets` identifies the directory containing the existing CanopyX browser assets. Each engine/profile checks Blob and awaited-sink output, a host-owned worker, selected-row totals, hidden/reordered columns, original-source cancellation and destination backpressure. Independent readers validate all selected values, parent/grand aggregates, worksheet coordinates, detail-only formatting/validation, native chart references, complete PDF ancestor context and printable bounds. Running page decorations are checked separately from body margins. Native Excel recalculation and outline behavior remain separate application evidence.

The opt-in `analytical-xlsx-60000-sink`, `analytical-xlsx-100000-sink` and `analytical-pdf-10000-sink` workloads use the same executable composition job. They are current-only diagnostics because the older flat report performs different work:

```powershell
./Build/BrowserExports/Run-ReportWorkloads.ps1 -BaselineBundle /path/to/baseline/officeimo.mjs -OutputRoot "$evidence/analytical-workloads" -Cases analytical-xlsx-60000-sink,analytical-xlsx-100000-sink,analytical-pdf-10000-sink -Engine current -Compare:$false -WarmupCount 1 -IterationCount 3
node Build/BrowserExports/report-workloads.mjs contracts --manifest "$evidence/analytical-workloads/workloads.json" --case analytical-xlsx-100000-sink --output "$evidence/analytical-workloads/functional.xlsx" --python python3
```

The independent workload verifier reads every source value and all hierarchy/formula/chart/editing ranges, or reconstructs PDF records and repeated ancestor labels with Poppler. Font intake is setup outside PDF engine timing. Raw rows remain single-pass; the XLSX overview uses the bounded returned group metadata after details, while any PDF overview before details is supplied explicitly by the host. The worker transfers flat projected rows plus declared hidden grouping values through the existing bounded protocol. This qualification does not claim PDF/UA, screen-reader acceptance or constant memory.

## DataTables integration and comparisons

The optional grid integration is qualified against the version pairs in `comparison-assets.json`. The downloaded MIT-licensed assets are test-only and hash-checked; they never enter npm, NuGet or product build dependencies. The `bundled` pair identifies the assessed HtmlForgeX asset versions, while `current` identifies the pinned current comparison pair. Updating this manifest is an intentional comparison-input change.

```powershell
node Build/BrowserExports/fetch-comparison.mjs "$evidence/comparison-assets"
dotnet run --project Build/BrowserExports/OfficeIMO.Browser.Interop.csproj -c Release -- . "$evidence/datatables" --datatables "--comparison-assets=$evidence/comparison-assets"
npm --prefix OfficeIMO.JavaScript --script-shell pwsh run test:datatables-types -- "$evidence/npm"
```

The interoperability lane covers actual search/order/selected-row defaults, hidden and reordered columns, grouped headings, footers, presentation, button delivery/completion, server-side loaded scope, cancellation and bounded host-owned workers in Chromium, Firefox and WebKit. Workers request at most 64 portable rows at a time and acknowledge output chunks of at most 64 KiB with a delayed sink; auto/stored compression and cancellation run separately. Every completed workbook is opened by both C# readers and the Open XML validator. Wide/compact captures and runtime errors are retained. Type consumers install the actual npm archive and upstream declarations in isolated folders; newer upstream declaration errors are recorded separately from strict consumer assignability.

The comparison suite uses PSPublishModule/PowerForge for warmups, rotated ordering, measurements and JSON/CSV/Markdown artifacts. Build the runner first and supply its DLL. The default uses the normal development host. A separate controlled-host experiment can select an affinity mask for a discovered processor domain; record that boundary and compare the complete selected matrix on each tested domain. Setup, grid creation, output transfer and validation are excluded. Each measured operation completes one Blob export. The inner `BrowserExportMs` metric excludes the small control roundtrip. `GatherMs` measures calls to Buttons' `exportData()` only: batched mode gathers headings there and includes its later body projection in `BrowserExportMs`, so `GatherMs` is not a comparable measure of all data collection. Host process allocation/working set metrics describe PowerShell, not the browser.

```powershell
./Build/BrowserExports/Run-DataTablesComparison.ps1 -Binary /path/to/OfficeIMO.Browser.Interop.dll -Assets "$evidence/comparison-assets" -OutputRoot "$evidence/comparison" -Rows 10000 -Columns 20,100 -Plan
./Build/BrowserExports/Run-DataTablesComparison.ps1 -Binary /path/to/OfficeIMO.Browser.Interop.dll -Assets "$evidence/comparison-assets" -OutputRoot "$evidence/comparison" -Rows 10000,100000 -Columns 20 -WarmupCount 1 -IterationCount 3
# XLSX qualification produces diagnostic timings and no cross-library ratios.
./Build/BrowserExports/Run-DataTablesComparison.ps1 -Binary /path/to/OfficeIMO.Browser.Interop.dll -Assets "$evidence/comparison-assets" -OutputRoot "$evidence/xlsx-qualification" -Rows 10000,100000 -Columns 20 -Formats xlsx -Lanes compatibility,batched -Qualification
# A full-table width scan is required for comparative XLSX measurements.
./Build/BrowserExports/Run-DataTablesComparison.ps1 -Binary /path/to/OfficeIMO.Browser.Interop.dll -Assets "$evidence/comparison-assets" -OutputRoot "$evidence/xlsx-comparison" -Rows 1000,10000 -Columns 4,20 -Formats xlsx -Lanes native,batched -FullWidthScan
./Build/BrowserExports/Run-DataTablesComparison.ps1 -Binary /path/to/OfficeIMO.Browser.Interop.dll -Assets "$evidence/comparison-assets" -OutputRoot "$evidence/pdf-comparison" -Rows 1000,10000 -Columns 4,20 -Formats pdf -Lanes native,batched
```

Cross-library comparisons accept CSV and PDF; XLSX additionally requires an explicit `-FullWidthScan`. Native Buttons, OfficeIMO compatibility and OfficeIMO batched lanes use the same grid and ordered values: typed numbers and repeated literal Unicode strings, no title/footer and quoted CSV. `-Unique` selects unique strings. PDF comparisons use the same supplied Carlito fonts, A3 landscape pages, font size, column widths, grid and repeated headings. `-Styled` adds alternating body bands to PDF. Completion waits for the actual PDF Blob; validation reconstructs wrapped cells across lines and pages and checks every value, heading, font size and printable boundary. PDF comparison workloads support up to twenty readable columns.

Native Excel scans the complete table for approximate column widths. Comparative XLSX therefore asks OfficeIMO to sample every data row and explicitly raises its cell and serialized-character buffer budgets for that workload. Both exporters clamp widths to 54; their approximate sizing algorithms can produce different widths. Validation checks full-table sizing and readable bounds. This opt-in comparison retains the serialized sample in memory and does not measure OfficeIMO's default bounded leading sample or streamed memory behavior. Fixed-width XLSX is available through `-Qualification` with explicit OfficeIMO lanes and no comparison ratios; it validates width 20, no filter, every value, cell type, coordinate and count. XLSX styles are SDK-validated at every size; workbooks up to 10,000 rows additionally use both C# readers and the full SDK validator when styles conform, with an explicit 128 MiB per-part XML character budget for the bounded 100-column workload. Larger worksheets use forward-only validation rather than a whole-document DOM.

The default `-TextProfile unicode` includes supplementary emoji. `-TextProfile bmp` keeps accented Unicode text without supplementary characters and records that distinct input contract in the metadata. Run both when assessing interoperability; an invalid output in one profile remains a failure, even when the other profile passes. PDF uses text supported by the supplied fonts in either profile.

Every actual warmup and measured export is independently validated before the next preparation can replace its Blob. PDF comparisons require `qpdf` on PATH; the runner checks each retained PDF outside export timing. It keeps each operation's measurement, content hash and validation result, qualified PDF artifacts, and the first style-invalid workbook up to 64 MiB. Other validated large outputs are deleted. Any conformance failure leaves its lane failed and the wrapper exits with an error after collecting all cases. A native exporter may preserve values while failing the schema check: its retained timings are diagnostic, not a qualified speed ranking. Do not suppress that failure or repair the baseline's generated document to improve its status. Responsiveness is the largest sampled timer gap; sampled Chromium JavaScript heap excludes native/browser-process memory and is unavailable in Firefox/WebKit. Keep environment, source/binary/asset hashes, affinity, browser versions and failed lanes alongside any interpretation.

For bottleneck investigation, the JSON-line `--datatables-session` protocol accepts `"profile": true` on a `run` request after `prepare`. Chromium writes the native DevTools CPU profile to `export.cpuprofile` in the session's evidence directory and detaches the profiling session before returning. Deliver and validate that export through the usual `validate` request. Profiling perturbs timing; keep these captures separate from controlled comparison runs and copy a profile before another capture replaces it.

`"diagnosticYields": true` instruments fallback timer delays and public cell-render/index/text-stripping calls in the same isolated browser session. The profile reports native task-scheduler availability. Instrumentation perturbs timing and is excluded from controlled rankings. Browser globals and API methods are restored after the operation, and output follows the same independent validation route.

## Representative export qualification

The opt-in matrix crosses plain/styled XLSX and CSV at 10,000, 100,000, 250,000 and 1,000,000 rows with four/twenty columns and repeated/unique strings. It exercises the shared table writers and nested-object column getters, checking one projection per selected cell, completion counts, typed numeric/boolean/date values throughout and long Unicode in the 10,000-row matrix. Sources fetch and consume bounded 256-row pages. Additional 10,000-row cases exercise delayed page delivery, cancellation while a second page fetch is pending, workers, stored compression fallback, slow sinks, a hung sink cancelled through the export signal, source cancellation and row ceilings. Worker and worker/fallback cases also export 100,000 rows by twenty columns. Every case runs in Chromium, Firefox and WebKit; execution modes are these targeted lanes, rather than a full cross-product with every matrix size. `--columns=4` or `--columns=20` narrows the main matrix; targeted cases keep their stated widths.

```powershell
dotnet run --project Build/BrowserExports/OfficeIMO.Browser.Interop.csproj -c Release -- . "$evidence/qualification" --qualify --full
# A smaller reproduction; --keep retains artifacts deliberately.
dotnet run --project Build/BrowserExports/OfficeIMO.Browser.Interop.csproj -c Release -- . "$evidence/smoke" --qualify --rows=10000 --keep
```

The caller-owned sink sends at most 64 KiB to the host per delivery. Each artifact is independently checked before removal: CSV uses `CsvDocument.OpenReader`; XLSX uses forward-only ZIP/XML traversal to verify every typed cell, coordinate, count and cached total. Preservation chunks reconstruct the complete source text. The 10,000-row XLSX cases additionally run the Open XML SDK validator and both OfficeIMO readers; the rich adapter uses an explicit 64 MiB per-part XML budget. Larger cases avoid whole-worksheet DOM validation and report that distinction. Failure cases must leave an unfinished archive, with partial bytes owned by the destination. Reports retain hashes, browser versions, validation results, output bytes, first-byte/source counts, timer gaps and heap samples where the engine exposes them.

Artifacts are deleted after successful validation unless `--keep` is selected; compact JSON reports remain. `--matrix-only` omits the extra failure/worker cases. These are qualification runs with diagnostic durations, not controlled cross-library speed rankings. CPU placement, warmup and rotated comparison policy belong to the shared PowerForge benchmark runner; sampled Chromium JS heap excludes native compression/browser allocations, and missing Firefox/WebKit heap metrics are recorded as unavailable. No measurement becomes an ordinary CI correctness threshold.

Add `--conditional` to qualify live XLSX conditional formats across the same row sizes and four/twenty-column plain/styled layouts. This lane selects XLSX with repeated strings in the main matrix and retains unique-string worker/paged cases from the targeted lanes. Every completed workbook must contain exactly four rules over its final data rows and two differential styles, independent of row count; the streaming validator checks their types, priorities, range boundaries and bounded XML size alongside every typed value. Slow sinks, compression fallback and cancellation use the same rules. The shared `conditional-report` corpus separately qualifies two/three-color scales, formula thresholds, explicit font resets, partial borders, format overrides, empty data ranges and report layout through the SDK and readers. Native Excel edit/recalculate/render evidence remains a separate application check.

```powershell
dotnet run --project Build/BrowserExports/OfficeIMO.Browser.Interop.csproj -c Release -- . "$evidence/conditional" --qualify --full --conditional
```
