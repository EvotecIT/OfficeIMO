# OfficeIMO.Html.Benchmarks

`OfficeIMO.Html.Benchmarks` measures the shared HTML renderer and its first-party Drawing and PDF projections. It is a non-packable developer project and adds no dependency to shipped OfficeIMO packages. BenchmarkDotNet is already used by the repository's benchmark projects.

## Run

Run the complete suite from the repository root:

```powershell
dotnet run --project Sources/OfficeIMO.Html.Benchmarks/OfficeIMO.Html.Benchmarks.csproj -c Release -f net10.0
```

Run the stage or output lanes separately:

```powershell
dotnet run --project Sources/OfficeIMO.Html.Benchmarks/OfficeIMO.Html.Benchmarks.csproj -c Release -f net10.0 -- --filter *HtmlRenderingStageBenchmarks*
dotnet run --project Sources/OfficeIMO.Html.Benchmarks/OfficeIMO.Html.Benchmarks.csproj -c Release -f net10.0 -- --filter *HtmlRenderingOutputBenchmarks*
dotnet run --project Sources/OfficeIMO.Html.Benchmarks/OfficeIMO.Html.Benchmarks.csproj -c Release -f net10.0 -- --filter *HtmlPagedPurchaseTableBenchmarks*
dotnet run --project Sources/OfficeIMO.Html.Benchmarks/OfficeIMO.Html.Benchmarks.csproj -c Release -f net10.0 -- --filter *HtmlLongDocumentBenchmarks*
dotnet run --project Sources/OfficeIMO.Html.Benchmarks/OfficeIMO.Html.Benchmarks.csproj -c Release -f net10.0 -- --filter *HtmlStaticStandardsBenchmarks*
```

For a quick harness and allocation smoke, use BenchmarkDotNet's dry job:

```powershell
dotnet run --project Sources/OfficeIMO.Html.Benchmarks/OfficeIMO.Html.Benchmarks.csproj -c Release -f net10.0 -- --job Dry
```

## Coverage

The deterministic corpus measures parsing, computed styles, layout from prepared styles, combined parse/style/layout, Drawing projection, PNG, SVG, and rendered searchable PDF. Output benchmarks cover both ordinary WinAnsi report text and multilingual Unicode text so managed-font fallback costs remain visible. The paged-purchase-table lane adds 250-row and 2,500-row documents with wrapped descriptions, repeated table headers, CSS page furniture, a one-time totals block, and forward-only PDF object serialization to a non-retained destination. The long-document lane uses deterministic 100-page and 1,000-page legal-style packets with page counters and forced article boundaries; each measured layout and PDF operation rejects output whose exact page count differs from the requested corpus. The static-standards lane measures strict two-page layout and tagged PDF output with running elements, row subgrid, clip paths, SVG, page counters, bookmarks, and PDF semantic roles; setup reopens the generated PDF and requires its page and searchable-text contract before timing begins.

Results are comparative evidence for regressions, not universal machine-independent pass/fail thresholds. Correctness stays protected by the end-to-end rendering corpus and focused contracts.

BenchmarkDotNet's allocation totals measure work performed, not maximum live heap. The paged-table lane therefore exposes scaling regressions while the PDF serialization report remains the authoritative evidence for completed page/object payload limits. Whole-document HTML layout is intentionally reported separately and is not described as forward-only.

Capture process-isolated whole-document layout memory without PDF work:

```powershell
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Html.Benchmarks -- --layout-evidence --repeat 3 --json .benchmark-artifacts\html\layout-evidence.json
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Html.Benchmarks -- --layout-verify-budgets --repeat 1
```

Each child validates the expected page and text-marker contract, then records
allocation, retained managed heap, sampled managed-heap peak, process peak,
input bytes, page count, and rendered text characters. The checked-in
`html-layout-performance-budgets.json` file gates allocations and memory growth
for all six workloads. Elapsed and absolute process-peak limits are deliberately
looser gross-regression guards; they are not portable throughput claims.

Capture every page's output fingerprint separately from timing when changing layout allocation:

```powershell
dotnet run -c Release -f net10.0 --project ./Sources/OfficeIMO.Html.Benchmarks -- --layout-fingerprint Purchase2500 > layout-fingerprint.json
```

The report records page dimensions and SVG hashes, the complete text hash, and diagnostics.
Compare it with the same workload on the previous revision so lower allocation cannot hide a
missing page or changed content. Fingerprint collection is outside the timed measurement.

## Review budgets

Use these allocation ceilings as regression-review budgets for the deterministic corpus. They deliberately leave headroom above the July 2026 net8 reference run; timing should be compared against the same machine's previous healthy commit and reviewed when a lane exceeds 2x its baseline mean.

| Document class | Parse | Styles | Prepared layout | Parse/style/layout |
| --- | ---: | ---: | ---: | ---: |
| Small report, 10 rows | 0.5 MB | 3 MB | 6 MB | 10 MB |
| Standard report, 100 rows | 2 MB | 15 MB | 40 MB | 60 MB |

| Standard 40-row output | Allocation ceiling |
| --- | ---: |
| Drawing projection | 2 MB |
| SVG | 4 MB |
| PNG at scale 1 | 64 MB |
| Searchable PDF, WinAnsi text | 32 MB |
| Searchable PDF, multilingual Unicode text | 256 MB |

These are review triggers, not flaky unit-test assertions. A change may intentionally exceed one when the corpus or fidelity contract grows, but the new baseline and reason should be recorded in the change.
