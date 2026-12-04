# HTML-to-PDF report performance

The [report-layout evidence](../../Build/Project/Evidence/2026-10-22/pdf-report-layout-performance.json)
and [reuse evidence](../../Build/Project/Evidence/2026-10-22/pdf-render-reuse.json)
record the dated source revisions, output checks and measurements below. Their
numbers describe those revisions; they are not speed claims for later source.
Open product work remains in the [roadmap](../ROADMAP.md#release-wide-quality).

## Reuse contracts

Built-in short-text measurements are reused within a conversion, keyed by the
complete font descriptor and invalidated when font definitions change, including
when installed host fonts may be selected: registering a host family starts a new
generation, and each family is attempted once per conversion. Caller shaping
providers keep their existing paths. Layout keeps the face metrics of registered faces until the face
collection changes, and sends text in a family with no registered candidate
face straight to the converter's metrics. The layout thread is kept for a short
time and reused by the next conversion.
Declaration, border and outline reuse retains its numeric, color, character and
inherited context; mutable used boxes are resolved for each occurrence.

Position-only shape projections share the captured private geometry. Public
`HtmlRenderShape.Shape` reads return detached copies, so editing a returned shape
does not modify retained paint or its siblings. The PDF writer copies cached
outlines into bounded private placement storage and allocates fresh storage
above its retention caps. Indexed extent traversal preserves its existing
ordering, clipping, transforms and floating-point arithmetic.

Paged slicing reads each container's scroll extent from its children once and
keeps the value on the immutable container. A table that spans hundreds of
pages no longer walks every row and cell again for each printed page. The
cached value is the same `Math.Max` over the same children, so page breaks and
saved geometry are unchanged.

A container with 32 or more children is also indexed once by the vertical
extent of each child. Each printed page then examines only the children that
can overlap it, plus children much taller than a row and collapsed rules that
start at the page top. The slice applies its original tests to those children
in source order. Pages with page floats still examine every child.

Forced-break cursors charge the layout operation budget for the break entries
they examine, not for every break in the container. A document of many
sections with `break-after: page` costs a constant number of operations per
page, so the default `MaxLayoutOperations` admits long documents while still
stopping runaway layouts.

Table-internal math uses the canonical parsed-length resolver with the current
font and numeric context. A bounded TrueType coverage record reuses only prior
successful printable-ASCII scalar diagnostics for the same immutable font
program. It retains neither error labels nor shaped glyphs and does not record
document glyph usage. Other diagnostic paths keep their original behavior.

These changes add no public API or runtime dependency. Exact saved output,
complete diagnostics, cancellation and resource limits remain the behavior to
preserve.

## Reproduce the measurements

Use the maintained BenchmarkDotNet projects and PowerForge comparison entrypoint:

```powershell
./Build/Run-LibraryComparisonBenchmarks.ps1 -Workload pdfhtmlpayload -Profile full -Framework net10.0 -OutputRoot <task-output> -BuildArtifactsPath <task-build>
```

The HTML benchmark project's `HtmlPagedPurchaseTableBenchmarks` separates prepared
layout from PDF export at 250 and 2,500 rows. The export starts with parsed HTML
and writes to `Stream.Null`; it excludes parsing and filesystem I/O. The shared
payload benchmark parses HTML and returns PDF bytes. Keep these contracts
separate when interpreting results.

Run the purchase-table cases through that project's maintained BenchmarkDotNet
entrypoint, using separate output directories for each baseline and candidate:

```powershell
$env:DOTNET_PROCESSOR_COUNT = '3'
dotnet build ./Sources/OfficeIMO.Html.Benchmarks/OfficeIMO.Html.Benchmarks.csproj -c Release -f net10.0 --artifacts-path <task-build> -m:3 -nodeReuse:false
dotnet <task-build>/bin/OfficeIMO.Html.Benchmarks/release_net10.0/OfficeIMO.Html.Benchmarks.dll --filter '*HtmlPagedPurchaseTableBenchmarks*' --inProcess --warmupCount 6 --iterationCount 12 --outliers DontRemove --exporters json --artifacts <task-output>/purchase
```

Replace the output placeholders before running. These are the filter and job
settings used for the purchase-table measurements below; the shared-payload
command above selects a different benchmark class.

The paired runs use the same inputs, fonts, page settings and benchmark drivers.
Complete content, saved-page geometry and independent rendering checks run
outside the timed section. Timing and allocation measurements stay opt-in.

## Report-layout measurements: 22 October 2026

Baseline: `0612ee6a8bd8a18ba13eb7c3b64fcb104d182945`.
Candidate runtime: `765057d2bdf16706be5e0cdec228fd541abf8ee8`.
The Apple M4 host has ten logical processors and runs .NET 10.0.13. Each measured
launch sets `DOTNET_PROCESSOR_COUNT=3`, overriding the processor count reported
to .NET rather than pinning execution to three cores. The evidence retains both
the hardware count and the child-process environment. Runs use normal development
activity and OS scheduling. This is not a quiet-host, cold-start,
peak-memory or portable ranking study. Each run has six warmup iterations, twelve measured
iterations and no outlier removal. Allocation is total managed allocation per
operation, not retained or peak memory.

The timing table describes the named runtime revision. The dated evidence also
records a separate check with later shared PDF text-rendering changes. That
combined-output check does not extend these timings or platform observations
to the later combination.

| Purchase-table workload | Baseline mean | Candidate mean | Baseline allocation | Candidate allocation |
| --- | ---: | ---: | ---: | ---: |
| 250 rows, prepared layout | 185.50 ms | 167.73 ms | 220.74 MiB | 187.04 MiB |
| 250 rows, PDF export | 224.50 ms | 177.29 ms | 325.80 MiB | 283.22 MiB |
| 2,500 rows, prepared layout | 1,961.32 ms | 1,833.98 ms | 2,716.72 MiB | 2,382.22 MiB |
| 2,500 rows, PDF export | 6,007.78 ms | 2,558.61 ms | 4,528.64 MiB | 3,354.34 MiB |

The selected 2,500-row export mean is 57.4% lower, with 25.9% fewer allocated
bytes. Both public purchase-report PDFs are byte-identical to the baseline:
42 and 417 pages, with every row marker present once. The 250-row layout runs
have roughly 46 ms standard deviations, so their mean difference is not a
reliable layout-speed claim.

Two shared-payload pairs ran in baseline/candidate/candidate/baseline order:

| Payload | Baseline means | Candidate means | Baseline allocation | Candidate allocation |
| --- | ---: | ---: | ---: | ---: |
| Plain text | 38.14–40.99 ms | 39.45–39.46 ms | 96.14–96.16 MiB | 93.81–93.97 MiB |
| Table | 117.21–118.25 ms | 104.95–107.06 ms | 222.31–222.45 MiB | 199.68–199.69 MiB |
| Multilingual | 33.29–34.45 ms | 33.68–33.75 ms | 96.98–96.99 MiB | 94.62–94.79 MiB |

All three OfficeIMO payload PDFs are byte-identical to the baseline. The table
improvement repeats in both pairs. Plain-text and multilingual timings overlap
or change direction; no throughput improvement is claimed for them.

## Coverage limits

Generated table text, printed link destinations, ordinary scroll-panel pagination
and nested preformatted text have saved-file controls. The frozen captured reports
still have named font/resource and layout differences. The RFC case retains all
3,600 lexical tokens over 13 pages and fixes footer-column spacing, but its vertical
spacing differs from the native reference. Successful conversion and syntax checks
do not establish full appearance or accessibility equivalence.

## Font, style and geometry measurements: 22 October 2026

Baseline: `7361ba1a3ca75c7efb0b551d2d51fa9185b57a57`.
Measured runtime: `b18a1c4181d238d69dee51a5f3f0b1bc8208d142`.
The [reuse evidence](../../Build/Project/Evidence/2026-10-22/pdf-render-reuse.json)
retains all 28 matched rows, round-specific errors and earlier source-bound
cohorts. The same maintained drivers run in baseline/candidate/candidate/baseline
order. The hardware, runtime and measurement limits above apply; no outliers
are removed. Allocation measures total managed bytes per operation.

| Workload | Baseline round means (ms) | Candidate round means (ms) | Baseline allocation (MiB) | Candidate allocation (MiB) |
| --- | ---: | ---: | ---: | ---: |
| Plain text | 53.82 / 47.56 | 35.32 / 46.72 | 94.31 | 47.24 |
| Table | 122.60 / 121.27 | 110.09 / 107.64 | 200.21 | 156.51 |
| Multilingual | 36.95 / 37.03 | 29.26 / 28.29 | 95.15 | 50.75 |
| 250 rows, prepared layout | 170.69 / 333.43 | 286.52 / 370.54 | 187.42 | 181.76 |
| 250 rows, PDF export | 189.41 / 487.08 | 303.80 / 468.35 | 284.32 | 270.93 |
| 2,500 rows, prepared layout | 2462.52 / 4167.55 | 3567.96 / 4040.27 | 2383.14 | 1783.38 |
| 2,500 rows, PDF export | 4672.48 / 5465.79 | 4769.81 / 4878.84 | 3364.08 | 2731.97 |

The plain-text, table and multilingual combined means are 19.1%, 10.7% and
22.2% lower. Both candidate round means are below both baseline round means for
these three payloads. Their managed allocation falls by 49.9%, 21.8% and 46.7%.
Plain-text errors overlap widely in the second pair; these are observed warm
workload results, without a portable or formal significance claim.

The purchase-report results remain mixed. The 250-row layout and export means
are 30.3% and 14.1% higher, and the 2,500-row layout mean is 14.8% higher. The
2,500-row export mean is 4.8% lower. Managed allocation falls across all seven
workloads, but does not erase slower timings. Baseline round means themselves
vary substantially, and paired contrasts change direction for the export and
large-layout paths. No throughput improvement or general no-regression claim is
made for these routes. The observations do not establish a cause for the
timing variation.

These measurements describe the named combined source, without isolating the
contribution of an individual cache, snapshot or traversal change.

In this cohort, all 13 matched saved reports preserved exact PDF bytes, text,
row markers and complete diagnostics, including the 42- and 417-page purchase
reports. Baseline and candidate PDFs passed fresh syntax checks. Eight existing
sample views were reused where PDF and image hashes matched.
These known report inputs do not establish engine-wide appearance, native or
accessibility equivalence.

The dated record also retains earlier `fc604c6f`, `e8b79548` and `2f76ef25`
cohorts, supplementary reverse-order rows, and their slower or inconclusive
results. Each keeps its own source and baseline. None of these measurements is
extended to later source combinations.

## Paged slicing measurements: 19 November 2026

Baseline: `f058e0a46e` (master). Candidate: the same source plus the cached
container scroll extent. Both run on the Apple M4 host described above with
.NET 10, `DOTNET_PROCESSOR_COUNT=3`, six warmup and twelve measured iterations
and no outlier removal, using the purchase-table command from
[Reproduce the measurements](#reproduce-the-measurements).

| Purchase-table workload | Baseline mean | Candidate mean | Baseline allocation | Candidate allocation |
| --- | ---: | ---: | ---: | ---: |
| 250 rows, prepared layout | 54.91 ± 10.85 ms | 47.53 ± 5.73 ms | 43.10 MB | 42.89 MB |
| 250 rows, PDF export | 84.87 ± 3.30 ms | 82.16 ± 3.73 ms | 74.88 MB | 75.21 MB |
| 2,500 rows, prepared layout | 773.59 ± 13.52 ms | 527.02 ± 4.31 ms | 415.93 MB | 413.91 MB |
| 2,500 rows, PDF export | 1,326.02 ± 7.23 ms | 1,142.33 ± 107.35 ms | 736.44 MB | 739.76 MB |

The 2,500-row prepared layout is 31.9% faster. Two interleaved warm runs of the
full conversion (parse, layout and PDF bytes) averaged 1,515 ms for the baseline
and 1,112 ms for the candidate. The 250-row cases, the 21 KiB plain-text, table
and multilingual payloads and the 40-row report stay within run-to-run noise:
those documents print too few pages for the repeated walk to matter. Allocation
is unchanged apart from one reference per visual.

All eight compared reports, including the 42- and 417-page purchase reports,
produce byte-identical PDFs and identical diagnostics on Windows and macOS.
The 1,000-page legal-document benchmark stopped at the layout operation limit on
both revisions; the long-document measurements below cover it.

## Paged row index and long-document budget: 19 November 2026

Baseline: `5e57ad7215` (master). Candidate: the same source plus the per-page
child index and the forced-break cursor charge. Both run on an Apple M5 Max
with .NET 10, `DOTNET_PROCESSOR_COUNT=3`, six warmup and twelve measured
iterations and no outlier removal. The host had other work running, so the
purchase-table rows were measured in two baseline/candidate rounds.

| Workload | Baseline means | Candidate means | Baseline allocation | Candidate allocation |
| --- | ---: | ---: | ---: | ---: |
| 250 rows, prepared layout | 40.29 / 43.57 ms | 50.46 / 45.46 ms | 42.98 MB | 43.21 MB |
| 250 rows, PDF export | 74.90 / 73.10 ms | 88.83 / 72.94 ms | 75.36 MB | 75.60 MB |
| 2,500 rows, prepared layout | 474.70 / 457.20 ms | 430.66 / 404.60 ms | 414.77 MB | 417.25 MB |
| 2,500 rows, PDF export | 859.33 / 878.73 ms | 817.20 / 810.22 ms | 741.32 MB | 743.77 MB |
| 100-page legal document, layout | 26.57 ms | 24.61 ms | 30.66 MB | 30.72 MB |
| 1,000-page legal document, layout | operation limit | 299.55 ms | — | 302.72 MB |
| 1,000-page legal document, PDF export | operation limit | 565.48 ms | — | 491.92 MB |

The 250-row cases overlap within their errors. A 7,000-row purchase table
(about 1,170 pages, with `MaxTableRows` and `MaxPageCount` raised) took
3,265 ms before and 2,863 ms after for the full conversion, averaged over two
warm rounds; from 2,500 to 7,000 rows the candidate grows in proportion to the
rows.

The smallest `MaxLayoutOperations` that admits the legal-document benchmark
grew from 579 operations per page at 100 pages to 1,495 per page at 1,000
pages before the change, so the 1,000-page document needed 1,494,600
operations against the default 1,000,000. After the change it needs 482 and
501 operations per page, 500,613 in total.

All nine compared reports, including the 7,000-row table, produce
byte-identical PDFs and identical diagnostics on Windows and macOS.

