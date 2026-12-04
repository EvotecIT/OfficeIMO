# Excel and CSV tabular data performance

## Workload and acceptance

I compare complete 50,000-row operations, with the same work for every engine.
Excel uses a unique name, integer ID, date and double; CSV uses the existing
mixed ten-column fixture. Reads return owned strings and consume typed values.
Object parsing constructs one record per row. Excel writer timing includes row
generation, serialization, finalization and the complete returned byte array.
CSV writer timing starts with prepared projected rows and ends with a finalized
UTF-8 MemoryStream; it reports the encoded length without an extra ToArray copy.
Setup checks every value: Excel writer output through ExcelDataReader, and CSV
writer output through `CsvDocument.ReadRowsReusable` against the prepared expected
headers and values. Measured reads check counts and checksums.
Invalid output has no usable timing. Third-party dependencies remain in the
opt-in comparison projects.

I target the largest avoidable costs first. I keep a change when correctness
holds and the affected comparison shows a material timing or allocation gain.
I stop after removing the demonstrated large costs and qualifying the stable
candidate; timing noise does not justify another API, dependency or speculative
fast path. These runs do not establish a portable ranking.

## Measurement cohort: 2 November 2026

The baseline is `3cc5e134b9`, after the omitted-reference fix and comparison
adapters. The starting integration revision is `3e805c1bcb`. I use BenchmarkDotNet
0.15.8 in process: eight warmups, twelve measurements, sixteen invocations,
unroll one, no outlier removal. Every build, test and benchmark uses the shared
heavy-run lock, with builds limited to two MSBuild workers.

The host is an Apple M4 with ten cores and 24 GiB RAM, macOS 27.0.1 (26A434),
Arm64 .NET 10.0.14, SDK 10.0.403, concurrent workstation GC. The ten cores
comprise four performance and six efficiency cores; AC low-power mode is off.
Process priority is normal: the attempted BenchmarkDotNet priority elevation is unavailable on this
host. No processor affinity is applied; the operating system schedules work
across the M4's heterogeneous cores. I retain variation and do not claim a quiet
host or equivalence from overlapping point estimates.

For reader comparisons I pin baseline-produced files and their SHA-256 hashes,
then use the same benchmark sources and options with baseline and candidate
engine DLLs. This avoids changing the input when the native writer improves. Writer and CSV
baselines use the original full matrix. The normalized evidence records the
package versions, source and assembly identities, input hashes, per-iteration
samples, medians, allocation and validation outcomes.

## Profile findings and changes

- The mapping fast path shared a method with a fallback lambda that captures the
  reader. The closure was allocated even when the fast mapper returned first.
  I reuse the existing slow helper, keeping the constructor/AOT fallback intact.
- The workbook reader entered its large lazy-open method on every accessor and
  repeated lifecycle/cancellation checks. I keep those checks in the accessor
  and call the lazy method only before the sheet has opened.
- Ordinary contiguous BIFF strings used a StringBuilder and a temporary decoded
  string before producing the owned result. I decode a fitting segment directly;
  strings crossing CONTINUE records retain the existing incremental decoder.
  BIFF compressed Unicode uses Latin-1, preserving byte-to-character semantics.
- Native XLS tabular writing rejected dates and expanded the entire table into
  editable Open XML cells. The baseline allocated about 582 MiB per export.
  I capture date serials with the workbook's date system, reuse the existing
  insertion date-style owner and carry the BIFF style through cached and
  uncached emission. Validation, mutable-source fingerprints, cancellation,
  Index/DBCell layout and fallback for unsupported workbook state remain intact.

CPU and allocation profiles are diagnostic runs, separate from the reported
measurement cohort. The separate XLSX profile did not establish a large cost in
the synchronous-to-asynchronous row adapter. I leave that path unchanged rather
than adding a second row loop for an unmeasured gain. Encoding, compression,
package buffering and row generation remain part of that complete export.

## Results

The [normalized evidence](excel-tabular-data-2026-11-02.json) contains all 36
before/after pairs, twelve samples per side, managed allocation, assembly hashes,
input hashes and exact third-party versions/licenses. It distinguishes the
fixed-input reader control from the initial writer and CSV baseline. Every lane
passes its preflight; no invalid package is ranked.

Native XLS date exports improve from 856.816 to 23.564 ms, about 36 times faster,
with allocation falling from 581.620 to 38.625 MiB. Materialized XLS reads fall
from 7.553 to 5.214 ms and 7.836 to 3.269 MiB; object parsing falls from 10.503 to
7.499 ms and 11.270 to 5.558 MiB. XLSX and XLSB object parsing each eliminate about
1.14 MiB per operation. Raw XLSX/XLSB read allocation was already close to the
matched owned-string comparison and stays essentially unchanged.

The XLSX writer is unchanged: 9.928 versus 9.884 ms, 9.066 MiB on both runs.
XLSB writing changes from 19.198 to 16.030 ms with identical 15.177 MiB allocation,
despite no change to that writer. That variation is a reason to avoid attributing
small timing differences to this patch. CSV allocation is unchanged; the complete
per-library results include those timing movements too. Initial and fixed-input
baseline reader launches are retained separately as evidence of launch variation.

## Follow-up cohort: 3 November 2026

The baseline is `9db3761b50`; the measured candidate is `e00a512a8a`, which also
merges the current performance base. Harness, options, pinned reader inputs and
host match the 2 November cohort. The [normalized evidence](excel-tabular-data-2026-11-03.json)
holds all 36 pairs with samples, allocation and assembly hashes. Other serialized
heavy runs shared the host between launches, so I treat movements under about 5%
in unchanged code as launch variation.

Profiles showed these hidden costs, and I removed them without changing the API,
the validation boundaries or the returned values:

- XLSB text decoded through `Encoding.Unicode`, whose character counting took
  about a seventh of a raw read. Text without surrogate code units now copies
  directly; any surrogate keeps the encoder's pairing and U+FFFD rules.
- XLSB discovery sent every inline string through the general cursor validator.
  A fitting `BrtCellSt` now passes the fused checks; other shapes keep the exact
  cursor errors.
- The XLS shared-string writer made several stream calls, limit checks and an
  encoder allocation per string; it took about a quarter of an XLS write. It now
  writes into one bounded buffer per record payload with the same segment limits.
  Cached rows no longer zero per-row stack buffers, and table entries are values.
- The XLSX string cache kept probing eight full slots for unique text. It now
  samples its hit rate and pauses lookups while fewer than one in sixteen repeat.
- The tabular readers reset small per-row arrays through the general
  `Array.Clear`; they now use typed span clears.

| Lane, median ms | Before | After | ExcelReader.NET |
|---|---:|---:|---:|
| XLSX read | 10.314 | 9.957 | 6.373 |
| XLSX typed parse | 11.987 | 11.278 | 8.083 |
| XLSB read | 8.058 | 6.101 | 4.764 |
| XLSB typed parse | 9.968 | 7.766 | 6.057 |
| XLS read | 5.387 | 5.244 | 4.627 |
| XLS typed parse | 7.569 | 7.527 | 7.519 |
| XLSX write | 9.924 | 9.924 | 7.974 |
| XLSB write | 16.380 | 16.214 | 5.448 |
| XLS write | 23.959 | 17.749 | 3.941 |

XLS write allocation falls from 38.622 to 36.194 MiB; every other OfficeIMO lane
keeps its allocation. Sylvan, ExcelDataReader, SpreadCheetah and all CSV lanes
stay within launch variation. In the XLBench shape comparison, edited-read moved
from 659.5 to 708.5 ms and calc from 43.6 to 45.8 ms; two interleaved
baseline/candidate reruns put both within 2% of each other. Every other category
moved by 4% or less.

## Typed mapping and compact numbers: 3 November 2026

The retained changes map typed rows through the active worksheet reader and write
only bit-exact RK numbers in XLS and XLSB. Binary readers retain complete validation
before row delivery, used-range widening and stale-dimension trimming. Excel typed
tables reject unsupported captions instead of silently discarding them.

The original baseline is `5d33057990`. The earlier mixed cohort does not isolate
these retained changes, so it cannot establish their independent throughput gain.
The direct mapper keeps per-cell compatibility checks and the outer-reader conversion
fallback. RK encoding is used only when decoding reproduces the original double bits.

## Compatible writer follow-up: 3 November 2026

Fresh synchronous direct-tabular XLS stream saves prepare the BIFF buffer and compound
layout before touching the destination, then use the existing compound serializer
to emit directly. Ordinary memory destinations reserve the exact serialized size,
as the previous single staged write did. Imported workbooks, asynchronous or
cancellable saves, and timing callbacks retain their existing staging boundary.
Source enumeration and selectors still run during `WriteData`; their values remain
buffered until saving.

The first 50,000-row measurement reduces XLS write allocation from 36.194 MiB at
`5d33057990` to 30.072 MiB. The initial direct-write attempt without the exact
reservation used 35.674 MiB: repeated destination growth consumed much of the saved
copy. That version is superseded by the exact reservation. Complete output is
validated by the strict reader and independently by ExcelDataReader.

The [normalized compatible cohort](excel-tabular-compatible-2026-11-03.json) records
all 25 ExcelReader.NET, Sylvan, ExcelDataReader and SpreadCheetah lanes in each of
two interleaved baseline/candidate pairs. The implementation is `40734fa5ac`.
The same baseline-produced files and SHA-256 hashes are used throughout. Each cell
below keeps the first and second launch separate; allocation is representative of
both pairs.

| Lane | Before ms, pair 1 / 2 | After ms, pair 1 / 2 | Before → after MiB |
|---|---:|---:|---:|
| XLSX read | 10.549 / 10.169 | 10.134 / 9.927 | 2.274 → 2.274 |
| XLSX typed parse | 12.701 / 11.465 | 11.021 / 10.858 | 4.562 → 4.562 |
| XLSB read | 6.434 / 6.323 | 6.380 / 6.743 | 2.284 → 2.285 |
| XLSB typed parse | 8.023 / 8.023 | 7.090 / 7.056 | 4.574 → 4.574 |
| XLS read | 6.091 / 5.353 | 5.829 / 5.533 | 3.268 → 3.269 |
| XLS typed parse | 8.245 / 7.427 | 6.769 / 6.639 | 5.558 → 5.558 |
| XLSX write | 10.220 / 9.912 | 10.086 / 9.933 | 9.065 → 9.066 |
| XLSB write | 16.458 / 16.064 | 16.683 / 16.687 | 15.173 → 15.470 |
| XLS write | 17.602 / 17.694 | 18.196 / 18.727 | 36.193 → 30.072 |

Typed parsing is 5–18% faster in both pairs. Raw reads have no consistent material
gain. XLS writes save 17% of managed allocation; their raw medians are 3–6% slower,
while the unchanged ExcelReader.NET XLS writer is 7–9% slower in those same pairs.
I retain the allocation reduction without claiming an XLS throughput gain. The
retained XLSB RK output adds about 0.30 MiB of writer allocation; the complete
writer still trails ExcelReader.NET.

All fifteen XLBench shapes complete their validation. Timing shifts in unchanged
paths remain visible in the evidence. Two targeted interleaved repetitions reverse
the direction of the calc difference: 103.0 → 112.3 ms, then 114.3 → 102.7 ms,
with 16.57 MiB in every run. Template allocation ranges from 7.88 to 7.90 MiB on
both sides. These runs do not establish a persistent timing regression or a quiet
host result.

The matrix uses the existing runner, with the pinned input root supplied through
`OFFICEIMO_EXCEL_GENERATED_INPUT`. Set `EVOTEC_SCRATCH_ROOT` to the local scratch directory:

```sh
lockf -k "${EVOTEC_SCRATCH_ROOT:?Set EVOTEC_SCRATCH_ROOT}/heavy-run.lock" \
  dotnet Sources/OfficeIMO.Excel.Benchmarks/bin/Release/net10.0/OfficeIMO.Excel.Benchmarks.dll \
  --filter '*ExcelReaderGenerated*' --inProcess --warmupCount 8 --iterationCount 12 \
  --invocationCount 16 --unrollFactor 1 --outliers DontRemove --artifacts <output>/bdn
lockf -k "${EVOTEC_SCRATCH_ROOT:?Set EVOTEC_SCRATCH_ROOT}/heavy-run.lock" \
  dotnet Sources/OfficeIMO.Excel.Benchmarks/bin/Release/net10.0/OfficeIMO.Excel.Benchmarks.dll \
  --compare-xlbench-shapes 9 2
```

Two read experiments are not retained:

- Inflating the same validated XLSB and XLSX parts into an existing buffer with
  81,920-byte, 256 KiB, 1 MiB and whole-part reads keeps allocation unchanged.
  Medians range from 2.127 to 2.142 ms for XLSB and 2.585 to 2.619 ms for XLSX.
  The chunk-size change does not earn a production change.
- A dedicated validated XLSB inline-text delivery branch avoids a general cell
  dispatch but shows no material read improvement or allocation reduction. The
  binary readers therefore remain byte-for-byte identical to the baseline source.

The existing RK boundary test checks decoded double bits across both binary formats
and resaves. An additional negative-zero control through `Cell.SetValue` returns
positive zero on the original baseline and the candidate, including XLSX. That
existing normalization is preserved rather than changing the cell-write contract.

## Shared-string storage follow-up: 3 November 2026

I profile the integrated implementation at `6c56a09f12` and compare it with
`5e87f1f784`, using the same benchmark sources, pinned reader inputs and settings
as the compatible cohort above. I retain two interleaved baseline/candidate
pairs for all 36 Excel and CSV lanes. Rebuilt assemblies stamp the Git revision
into their metadata; the evidence retains each actual assembly hash rather than
claiming byte-identical harness DLLs.

The read profiles still spend substantial time constructing owned strings and
mapping typed rows. A restarted XLSB row plan can recognize a stable suffix after
text lengths change, but its targeted runs do not show a repeatable material gain.
A part-wide XML normalization flag likewise does not improve XLSX reads. I remove
both experiments and their associated test extension. Complete binary discovery,
used-range handling, XML validation and the existing read implementations remain
unchanged.

The binary write profiles show source-row materialization, boxed selector values,
string generation, dictionary growth and shared-string storage. The direct XLS
builder keeps both a dictionary and a growing entry list for the same unique
strings. I use the dictionary's explicit numeric indexes to construct one exact
entry array instead. Newer targets also insert through one dictionary lookup;
netstandard2.0 and net472 retain ordinary dictionary operations. Entry order does
not depend on dictionary enumeration order. Duplicate strings still contribute
to the total count, while each distinct string has one entry.

The [normalized evidence](excel-tabular-direct-sst-2026-11-03.json) includes twelve
samples per launch, allocation, source and assembly identities, input hashes,
package versions and the rejected read experiments. The table keeps both launches
separate. Allocation uses the second pair; both pairs show the same XLS saving.

| Lane | Library | Before → after ms, pair 1 | Before → after ms, pair 2 | Before → after MiB |
|---|---|---:|---:|---:|
| XLSX read | ExcelDataReader | 62.486 → 63.749 | 62.185 → 62.624 | 33.881 → 33.881 |
| XLSX read | ExcelReader.NET | 6.322 → 6.370 | 6.667 → 6.406 | 2.217 → 2.217 |
| XLSX read | OfficeIMO | 10.145 → 10.147 | 10.146 → 10.120 | 2.274 → 2.274 |
| XLSX read | Sylvan | 29.660 → 29.140 | 29.418 → 29.130 | 2.546 → 2.546 |
| XLSX parse | ExcelReader.NET | 8.256 → 7.773 | 8.241 → 7.856 | 4.506 → 4.506 |
| XLSX parse | OfficeIMO | 10.963 → 10.977 | 10.966 → 11.065 | 4.562 → 4.562 |
| XLSX write | ExcelReader.NET | 7.946 → 8.096 | 8.019 → 8.028 | 9.008 → 9.008 |
| XLSX write | OfficeIMO | 9.857 → 9.902 | 9.939 → 9.867 | 9.066 → 9.066 |
| XLSX write | SpreadCheetah | 11.924 → 11.944 | 11.645 → 12.185 | 11.135 → 11.135 |
| XLSB read | ExcelDataReader | 23.578 → 23.053 | 23.660 → 22.601 | 18.702 → 18.702 |
| XLSB read | ExcelReader.NET | 4.765 → 4.708 | 4.878 → 4.797 | 2.217 → 2.217 |
| XLSB read | OfficeIMO | 6.539 → 6.359 | 6.246 → 6.106 | 2.285 → 2.285 |
| XLSB read | Sylvan | 5.943 → 5.716 | 5.812 → 5.680 | 2.464 → 2.464 |
| XLSB parse | ExcelReader.NET | 6.102 → 6.181 | 6.201 → 6.315 | 4.506 → 4.506 |
| XLSB parse | OfficeIMO | 6.806 → 7.186 | 6.824 → 6.852 | 4.574 → 4.574 |
| XLSB write | ExcelReader.NET | 5.486 → 5.436 | 5.404 → 5.438 | 8.829 → 8.829 |
| XLSB write | OfficeIMO | 15.972 → 16.142 | 16.125 → 16.986 | 15.469 → 15.470 |
| XLS read | ExcelDataReader | 43.766 → 43.492 | 48.549 → 42.723 | 50.960 → 50.960 |
| XLS read | ExcelReader.NET | 4.816 → 4.619 | 4.706 → 4.654 | 3.762 → 3.761 |
| XLS read | OfficeIMO | 5.215 → 5.464 | 5.680 → 5.224 | 3.269 → 3.268 |
| XLS read | Sylvan | 5.071 → 5.083 | 5.647 → 5.162 | 2.716 → 2.716 |
| XLS parse | ExcelReader.NET | 7.477 → 7.621 | 7.689 → 7.689 | 6.051 → 6.051 |
| XLS parse | OfficeIMO | 6.620 → 6.739 | 6.656 → 6.647 | 5.558 → 5.558 |
| XLS write | ExcelReader.NET | 4.241 → 4.258 | 4.098 → 4.218 | 17.074 → 17.074 |
| XLS write | OfficeIMO | 18.315 → 16.641 | 17.949 → 16.423 | 30.072 → 28.836 |
| CSV read | CsvHelper | 18.461 → 18.288 | 18.181 → 18.199 | 21.529 → 21.529 |
| CSV read | Dataplat.Dbatools.Csv | 11.258 → 11.478 | 11.203 → 11.061 | 21.514 → 21.514 |
| CSV read | ExcelReader.NET | 7.533 → 7.508 | 13.407 → 8.019 | 21.508 → 21.508 |
| CSV read | OfficeIMO | 7.989 → 8.083 | 8.097 → 8.052 | 21.511 → 21.511 |
| CSV read | Sep | 4.645 → 4.626 | 4.704 → 4.581 | 20.835 → 20.835 |
| CSV read | Sylvan | 8.825 → 8.908 | 11.895 → 8.836 | 21.542 → 21.542 |
| CSV parse | CsvHelper | 32.378 → 32.271 | 32.248 → 32.234 | 32.274 → 32.275 |
| CSV parse | ExcelReader.NET | 14.007 → 13.793 | 14.230 → 14.009 | 16.779 → 16.779 |
| CSV parse | OfficeIMO | 10.795 → 10.994 | 10.819 → 10.989 | 16.782 → 16.782 |
| CSV write | ExcelReader.NET | 6.642 → 6.691 | 6.482 → 6.509 | 15.961 → 15.960 |
| CSV write | OfficeIMO | 6.919 → 6.870 | 6.418 → 6.343 | 16.009 → 16.009 |

XLS writes save 1.236 MiB per operation, about 4.1%, and their medians improve
by 9.1% and 8.5% in the two pairs. The XLSB writer is unchanged; its medians move
from 15.972 to 16.142 ms and from 16.125 to 16.986 ms. I do not attribute those
movements, or the small read movements, to the shared-string change. The unchanged
ExcelReader.NET CSV reader moves from 13.407 to 8.019 ms in the second pair,
which demonstrates substantial launch variation even with serialized heavy work.

These are owned-string read comparisons: ExcelReader.NET also allocates about
2.217 MiB for the unique XLSX/XLSB names. The earlier few-kilobyte figures for
span-only scans do not describe this materialized workload. OfficeIMO's matched
raw reads allocate about 2.274 and 2.285 MiB respectively. Throughput parity is
still incomplete. Source materialization and selector invocation order, boxed
values, complete part validation, fixed reader schemas and binary compression
remain the principal constraints described below.

Excel builds for netstandard2.0, net8.0, net10.0 and net472 with no warnings or
errors. The net10.0 osx-arm64 NativeAOT publish and smoke pass. Final net10.0
correctness runs use `Category!=Performance`: Excel.Tests passes 7,751 with five
opt-in/platform skips, including all twelve omitted-reference cases; CSV.Tests
passes all 938. The hand-authored ZIP/XML fixture and grid loader are unchanged.
An independent read-only review finds no actionable issues in the retained writer
change. No additional test is needed for this storage change: existing binary
format and reader-boundary checks cover its values, indexes and duplicate strings.
The net472 result is a cross-build, without a Windows runtime run.

## XLSB source buffering and typed capture: 3 November 2026

I profile `3bd89bcafe` and retain two changes in `8b98201b4c` and `231694d85e`.
The XLSB selector profile spends its largest managed samples materializing source
rows and projecting boxed selector results. I replace growth copies of the private
source list with bounded chunks. Enumeration still completes and disposes before
selectors run. Projection reads each privately captured row once and releases it
after its final selector; caller-owned indexed sources keep their per-selector
reads. Values are still captured before `WriteData` returns.

The XLSB writer also passes typed worksheet-buffer cells through `GetValue`, which
boxes each integer, date, double and Boolean before the native plan unboxes it.
I capture those existing typed cells directly, including sparse coordinates and
explicit empty text. The native plan remains a separate validated snapshot before
any destination write. Its date system, styles, cancellation, fallback and pooled
buffer clearing remain intact. The worksheet grid and cell/range API are unchanged.

I keep typed and object-row capture in separate methods. Dispatch inside the large
object-row method shows a 5–7% slower selector lane in the earlier mixed runs;
that version is superseded. The [normalized evidence](excel-xlsb-buffering-2026-11-03.json)
retains those runs, the source-only experiment, exact source/assembly hashes and
the final qualification. Candidate assemblies were compiled before committing;
source-file hashes bind them to the retained implementation. Harness sources are
the same, and the actual rebuilt DLL hashes are recorded.

The final launch order is candidate, baseline, candidate, with twelve samples per
launch. This is one baseline bracketed by two candidates, not two independent
baseline pairs. Settings remain eight warmups, sixteen invocations, unroll one and
no outlier removal on the same M4 with ordinary OS scheduling. All eight cases
validate every header and value through the strict reader and independent
ExcelDataReader before timing. The buffered-cell diagnostic compares OfficeIMO
revisions separately; the engine comparison lanes retain their matched workload.
Every operation includes row generation, serialization, finalization and its
complete byte array. Each operation writes 50,000 rows with four typed columns.

| Write lane | Library | Baseline ms | Candidate 1 / 2 ms | Before → after MiB |
|---|---|---:|---:|---:|
| XLSB selectors | OfficeIMO | 16.215 | 16.069 / 16.120 | 15.469 → 14.875 |
| XLSB typed cells, diagnostic | OfficeIMO | 17.398 | 15.371 / 15.035 | 16.171 → 12.737 |
| XLSB | ExcelReader.NET 7.3.4 | 5.390 | 5.516 / 5.403 | 8.829 → 8.829 |
| XLS selectors | OfficeIMO | 16.282 | 15.165 / 15.053 | 28.834 → 28.241 |
| XLS | ExcelReader.NET 7.3.4 | 4.483 | 4.612 / 4.347 | 17.076 → 17.076 |
| XLSX streaming | OfficeIMO | 9.969 | 9.667 / 9.658 | 9.066 → 9.066 |
| XLSX | ExcelReader.NET 7.3.4 | 7.895 | 7.959 / 7.881 | 9.007 → 9.007 |
| XLSX | SpreadCheetah 1.28.0 | 11.207 | 11.479 / 11.438 | 11.135 → 11.135 |

Typed-cell XLSB exports allocate 3.43 MiB less, about 21%, and their medians are
11.7–13.6% faster. The selector route saves about 0.59 MiB, or 3.8%; its final
medians differ by less than 1%, so I claim an allocation reduction without a
material selector throughput gain. Initial selector timings range from a faster
source-only experiment to slower mixed runs. Those movements and the unchanged
peer lanes remain visible in the evidence; this is no portable ranking.

The public `Func<T, object?>` selectors still box value-type results. I reduce the
source-buffer growth and overlapping source-row lifetime, and remove the later
reboxing of already typed worksheet cells. I retain captured selector values and
the separate native snapshot rather than borrowing mutable inputs during writes.

The focused final run passes 318 cases. The new public-boundary test passes both
against the baseline engine and this implementation: enumeration/disposal precedes
row-major selectors across 4,097 rows, post-call mutations do not alter captured
values, and repeated XLSB saves never invoke selectors again. Existing indexed
source, scalar/date, sparse/blank, cancellation, failure and pool-clearing tests
remain intact. Final net10.0 correctness runs pass 7,752 Excel tests with five
opt-in/platform skips and all 938 CSV tests, including the twelve omitted-reference
cases. All four framework builds have zero warnings/errors; NativeAOT publish and
smoke pass. An independent read-only review finds no actionable issues. The net472
result is a cross-build without a Windows runtime run.

## Compressed XLSB snapshots: 3 November 2026

The baseline is `cc1dd3e42e`; `11d6fff204` replaces the native cell snapshot for
privately captured flat values exported to an ordinary empty `MemoryStream`.
I validate and serialize those values once into an owned compressed package,
then publish it after styles, shared strings and ZIP finalization succeed.
Fixed pooled chunks avoid growth copies, and the destination reserves the exact
completed package length. Every chunk is cleared and returned. Other destinations,
cancellable saves and timing callbacks retain their existing path. Selector timing,
the public API, worksheet grid and runtime dependencies are unchanged.

The profile still shows source materialization, boxed selectors, string generation
and memory-stream growth. Managed sampling does not isolate native DEFLATE CPU
time, so I make no compression-algorithm throughput claim. Compression remains
`Fastest`. For the selector workload, the worksheet stays 5,127,936 bytes before
compression and 841,866 bytes after compression; the whole package stays 845,732
bytes. Its worksheet SHA-256 is identical in the baseline and both candidate
launches. The allocation reduction does not trade compression ratio or data.

The first compressed-staging experiment uses a growing `MemoryStream` and raises
XLSB allocation from 14.875 to 16.515 MiB without a material timing improvement.
I discard that storage choice. The [normalized evidence](excel-xlsb-compressed-snapshot-2026-11-03.json)
retains that result, the pooled trial, profiles, actual assembly/source hashes,
package/worksheet sizes and all samples. The final runs use the exact same
benchmark binary with candidate, baseline, candidate ordering: one baseline
bracketed by two candidates. Each launch keeps twelve samples, eight warmups,
sixteen invocations and all outliers. Package generation, row generation,
serialization, finalization and the complete byte array remain inside the
50,000-row operation. Every lane passes strict and independent all-value checks.

| Write lane | Library | Baseline ms | Candidate 1 / 2 ms | Before → after MiB |
|---|---|---:|---:|---:|
| XLSB selectors | OfficeIMO | 16.957 | 16.184 / 15.280 | 14.874 → 13.368 |
| XLSB typed cells, diagnostic | OfficeIMO | 16.040 | 15.621 / 14.637 | 12.737 → 12.737 |
| XLSB | ExcelReader.NET 7.3.4 | 5.531 | 5.598 / 5.489 | 8.829 → 8.829 |
| XLS selectors | OfficeIMO | 16.111 | 14.466 / 14.314 | 28.241 → 28.242 |
| XLS | ExcelReader.NET 7.3.4 | 5.136 | 5.006 / 4.486 | 17.075 → 17.076 |
| XLSX streaming | OfficeIMO | 10.200 | 10.544 / 9.761 | 9.066 → 9.066 |
| XLSX | ExcelReader.NET 7.3.4 | 8.178 | 8.061 / 8.046 | 9.007 → 9.007 |
| XLSX | SpreadCheetah 1.28.0 | 11.510 | 11.634 / 11.367 | 11.135 → 11.135 |

The retained XLSB selector route saves about 1.51 MiB per operation, or 10.1%.
Its medians improve by 4.6–9.9%, but unchanged XLS code also moves by about 10–11%.
I therefore keep the allocation result without attributing all timing movement
to the snapshot change. The typed-cell route is unchanged in this pass. The
benchmark preflight records package size, worksheet size, compressed length and
worksheet hash; these checks run outside the timed operation.

The existing late-overlong-text test now also exercises a bounded flat snapshot
through public `WriteData` and `Save`. The fresh destination keeps zero length,
position and capacity after failure. All four cases pass against the baseline
engine too. Final validation passes 182 focused cases, 7,754 net10.0 Excel tests
with five opt-in/platform skips, and all 938 CSV tests. All twelve omitted-reference
cases pass. netstandard2.0, net8.0, net10.0 and net472 builds have zero warnings/errors;
osx-arm64 NativeAOT publish and smoke pass. Independent read-only review finds
no actionable issues. net472 remains a cross-build without a Windows runtime run.

## XLSB discovery after a row-layout change (3 November)

I stop feeding the optional XLSB row-layout builder once discovery proves that
it cannot produce a delivery plan. The builder's lifetime replaces its disabled
flag. The complete worksheet-validation pass keeps every framing, coordinate,
style, string, cancellation and resource-budget check; only later no-op layout
observations disappear. Stable layouts retain the same delivery plan. The change
is confined to two private reader files.

Sampling still points to string materialization, inflation and XLSX indexing as
larger costs. Duplicate date conversion is not a leading sampled cost, so I leave
it unchanged. Managed sampling does not isolate native inflater throughput. The
[normalized evidence](excel-xlsb-discovery-2026-11-03.json) retains the profile
summaries, source and assembly hashes, inputs and every measured sample.

The final bracket uses one baseline between two candidates, the identical Excel
benchmark binary, eight warmups, twelve samples, sixteen invocations and all
outliers. Excel uses the pinned four-column input; CSV uses its existing
mixed ten-column workload and the identical unchanged binary in all three
launches. Every participant validates all values in preflight and produces or
consumes the complete output during timing. The typed-cell XLSB write remains a separate
diagnostic outside the comparison ranking.

XLSB direct reading improves by 2.0–2.5% in this cohort; typed parsing improves by
1.0–1.8%. Allocation is effectively unchanged. The earlier 32-invocation trial
improves parsing by 2.7–3.3% but shows no direct-read improvement; that trial is
retained too. Unchanged controls also move, especially CSV writing. I make no
portable ranking or broader read/write improvement claim.

Excel controls and changed lanes (50,000 rows):

| Lane | Library | Before ms | Candidate 1 / 2 ms | Before → candidate 1 / 2 MiB |
|---|---|---:|---:|---:|
| XLSB typed cells (diagnostic) | OfficeIMO | 14.933 | 14.760 / 14.950 | 12.737 → 12.737 / 12.737 |
| XLSX parse | OfficeIMO | 10.762 | 10.797 / 10.986 | 4.563 → 4.563 / 4.563 |
| XLSX parse | ExcelReader.NET | 8.298 | 8.160 / 8.355 | 4.506 → 4.506 / 4.506 |
| XLS parse | OfficeIMO | 6.686 | 6.647 / 6.648 | 5.558 → 5.558 / 5.558 |
| XLS parse | ExcelReader.NET | 7.643 | 7.652 / 7.598 | 6.051 → 6.051 / 6.051 |
| XLSB parse | OfficeIMO | 7.080 | 7.006 / 6.951 | 4.574 → 4.574 / 4.574 |
| XLSB parse | ExcelReader.NET | 6.220 | 6.286 / 6.012 | 4.506 → 4.506 / 4.506 |
| XLSX read | OfficeIMO | 9.954 | 10.002 / 10.002 | 2.274 → 2.274 / 2.274 |
| XLSX read | Sylvan | 30.281 | 30.199 / 30.761 | 2.546 → 2.546 / 2.546 |
| XLSX read | ExcelDataReader | 67.216 | 65.489 / 65.704 | 33.881 → 33.881 / 33.881 |
| XLSX read | ExcelReader.NET | 6.414 | 6.390 / 6.387 | 2.217 → 2.217 / 2.217 |
| XLS read | OfficeIMO | 5.253 | 5.266 / 5.257 | 3.269 → 3.269 / 3.269 |
| XLS read | Sylvan | 5.154 | 5.148 / 5.103 | 2.717 → 2.716 / 2.716 |
| XLS read | ExcelDataReader | 42.652 | 42.842 / 42.769 | 50.962 → 50.962 / 50.962 |
| XLS read | ExcelReader.NET | 4.607 | 4.649 / 4.599 | 3.762 → 3.762 / 3.762 |
| XLSB read | OfficeIMO | 6.347 | 6.218 / 6.190 | 2.284 → 2.284 / 2.284 |
| XLSB read | Sylvan | 5.649 | 5.644 / 5.620 | 2.464 → 2.464 / 2.464 |
| XLSB read | ExcelDataReader | 22.671 | 22.726 / 22.776 | 18.702 → 18.702 / 18.702 |
| XLSB read | ExcelReader.NET | 4.776 | 4.730 / 4.777 | 2.217 → 2.217 / 2.217 |
| XLS write | OfficeIMO | 14.931 | 14.869 / 14.985 | 28.241 → 28.241 / 28.241 |
| XLS write | ExcelReader.NET | 4.233 | 4.411 / 4.217 | 17.075 → 17.075 / 17.075 |
| XLSB write | OfficeIMO | 15.125 | 15.232 / 15.260 | 13.368 → 13.368 / 13.369 |
| XLSB write | ExcelReader.NET | 5.471 | 5.629 / 5.492 | 8.829 → 8.829 / 8.829 |
| XLSX write | OfficeIMO | 9.898 | 9.914 / 9.929 | 9.066 → 9.066 / 9.066 |
| XLSX write | ExcelReader.NET | 8.011 | 7.975 / 8.029 | 9.008 → 9.008 / 9.008 |
| XLSX write | SpreadCheetah | 11.334 | 11.349 / 11.829 | 11.135 → 11.135 / 11.135 |

CSV controls and changed lanes (50,000 rows):

| Lane | Library | Before ms | Candidate 1 / 2 ms | Before → candidate 1 / 2 MiB |
|---|---|---:|---:|---:|
| CSV read | OfficeIMO | 8.039 | 8.043 / 8.011 | 21.511 → 21.511 / 21.511 |
| CSV read | ExcelReader.NET | 7.497 | 8.143 / 7.449 | 21.508 → 21.508 / 21.508 |
| CSV read | Sylvan | 8.890 | 8.850 / 8.862 | 21.542 → 21.542 / 21.542 |
| CSV read | Sep | 4.576 | 4.575 / 4.656 | 20.835 → 20.835 / 20.835 |
| CSV read | CsvHelper | 18.352 | 18.295 / 18.259 | 21.529 → 21.529 / 21.529 |
| CSV read | Dataplat | 10.980 | 10.941 / 10.970 | 21.514 → 21.514 / 21.514 |
| CSV parse | OfficeIMO | 10.793 | 10.837 / 10.772 | 16.782 → 16.782 / 16.782 |
| CSV parse | ExcelReader.NET | 13.857 | 13.826 / 13.758 | 16.779 → 16.779 / 16.779 |
| CSV parse | CsvHelper | 32.545 | 32.235 / 32.235 | 32.274 → 32.274 / 32.274 |
| CSV write | OfficeIMO | 6.202 | 6.446 / 6.933 | 16.009 → 16.009 / 16.009 |
| CSV write | ExcelReader.NET | 6.590 | 6.548 / 6.614 | 15.960 → 15.961 / 15.961 |

Existing boundary tests cover stable layouts, layout changes and trailing empty
rows, so I add no tests. The final focused run passes 77 cases, including all
twelve hand-authored omitted-reference cases. The full net10.0 Excel suite passes
7,754 tests with five skips; CSV passes all 938 tests, with `Category!=Performance`.
netstandard2.0, net8.0, net10.0 and net472 builds pass without warnings or errors.
The net10.0 osx-arm64 NativeAOT publish and smoke checks pass. net472 remains a
cross-build without a Windows runtime run.

The public API, dependencies, selector timing, writers, row mapping and worksheet
grid loader are unchanged in this pass. The existing omitted-reference fix and
its reader-boundary regression remain intact. Read validation/indexing and
inflation, owned strings, selector boxing and binary write staging remain the
larger unresolved costs.

## XLSX validation and cached-row indexing (3 November)

I reuse a complete, qualified implicit row layout through a smaller scan. Every
cached cell tag must match exactly; every payload and row closure is checked,
including each shared-string index. The first row and changed layouts use the
existing parser. A failed shortcut restores the byte position and permanently
returns to ordinary discovery. Used bounds commit only after a complete row;
partial metadata is replaced by the existing retry and initialization paths.
The complete UTF-8/XML proof still runs before delivery. No validation check,
public API, runtime dependency, writer, selector timing or grid-loader behaviour
changes.

The baseline sampled read profile puts 25.9% in indexing, 24.7% in inflation,
5.5% in canonical XML proof and 5.2% in dimensionless range discovery. With the
shortcut, indexing's sampled time falls from 9,933 to 8,055 ms across the same
profile workload, about 18.9%; its share falls to 22.2%. The common-row Tier1
routine uses 3,352 code bytes and a 112-byte stack frame, against 3,796 and 176
for the former common path. The original core remains as fallback, so this is
not a whole-assembly size reduction. Managed sampling does not isolate native
inflater throughput; profiling timings are not comparison results.

The stable comparison uses the identical harness and fixed 50,000-row,
four-column XLSX input, eight warmups, twelve samples, thirty-two invocations
and all outliers. One baseline is bracketed by two candidates. All implementations
validate every value in preflight and consume complete rows/checksums in timing.
The [normalized evidence](excel-xlsx-indexing-2026-11-03.json) retains source and
assembly hashes, inputs, all samples, profiles, review and validation receipts.

| Lane | Library | Before ms | Candidate 1 / 2 ms | Before → candidate 1 / 2 MiB |
|---|---|---:|---:|---:|
| Typed parse | OfficeIMO | 10.693 | 10.460 / 10.396 | 4.562 → 4.562 / 4.562 |
| Typed parse | ExcelReader.NET | 8.141 | 8.354 / 8.163 | 4.506 → 4.506 / 4.506 |
| Cell-by-cell read | OfficeIMO | 9.944 | 9.719 / 9.805 | 2.274 → 2.273 / 2.274 |
| Cell-by-cell read | Sylvan | 28.760 | 29.377 / 28.768 | 2.546 → 2.546 / 2.546 |
| Cell-by-cell read | ExcelDataReader | 60.777 | 61.904 / 62.977 | 33.880 → 33.880 / 33.880 |
| Cell-by-cell read | ExcelReader.NET | 6.341 | 6.324 / 6.315 | 2.217 → 2.217 / 2.217 |

Direct reading improves by 1.4–2.3% and typed parsing by 2.2–2.8% in the final
cohort; allocation is effectively unchanged. The earlier narrow layout trial
has mixed typed-parse results and is retained. Other trials are discarded:
a provisional local cursor, exact-word tag matching, moved metadata writes and
a cold-parser JIT boundary do not give a consistent read gain. Their losses and
controls remain in the evidence. These host-dependent results do not establish
parity or a portable ranking.

The existing validation/rollback proof passes 479 focused cases, including all
twelve hand-authored omitted-reference cases. No test changes remain. Independent
read-only review finds no actionable issues. Final net10.0 correctness suites
with `Category!=Performance` pass 7,754 Excel tests with five skips and all 938
CSV tests. All four framework builds have zero warnings/errors; osx-arm64
NativeAOT publish and smoke pass. net472 remains a cross-build without Windows
runtime validation. Inflation, range discovery, owned strings and the retained
validation/indexing pass still account for the remaining XLSX read gap.

## Inflation profile and XLBench comparison (3 November)

I measured `28881d6e68` again before changing inflation or range discovery. The
[baseline evidence](excel-xlsx-inflation-baseline-2026-11-03.json) retains all six
lanes, twelve samples per lane, assembly/input identities and the sampled profile.
The pinned input, complete-value preflight and benchmark settings match the
preceding indexing cohort. These are baseline results; no new runtime change is
measured here.

| Lane | Library | Median ms | Allocated MiB |
|---|---|---:|---:|
| Cell-by-cell read | OfficeIMO | 9.966 | 2.274 |
| Cell-by-cell read | ExcelReader.NET | 6.782 | 2.217 |
| Cell-by-cell read | Sylvan | 28.954 | 2.546 |
| Cell-by-cell read | ExcelDataReader | 62.882 | 33.880 |
| Typed parse | OfficeIMO | 10.514 | 4.562 |
| Typed parse | ExcelReader.NET | 8.105 | 4.506 |

Inflation accounts for 26.3% of sampled read time and 22.8% of typed-parse time;
dimensionless range discovery accounts for 5.2% and 4.9%. Complete canonical XML
proof takes another 5.7% and 5.1%. Inflation already writes into an exact-size
pooled buffer and validates the declared decompressed length. A previous read-size
experiment gave no useful improvement. I retain complete validation; removing it
would change the accepted-input contract.

I also checked the [XLBench results](https://jafin.github.io/XLBench/results.html)
and source at `c9b94c5bf41fdb0013a66f4df32a84fd6eb79365`. The results use OfficeIMO
3.5.3 on Windows and a Ryzen 9 5950X, rather than this local source on an M4.
The earlier local [shape comparison](excel-tabular-compatible-2026-11-03.json)
already shows a substantially different picture:

| Shape | Local OfficeIMO ms / MiB | Local SDK ms / MiB |
|---|---:|---:|
| Write | 30.4 / 9.29 | 97.4 / 134.88 |
| Read all | 232.1 / 50.55 | 723.6 / 627.85 |
| 20 sheets | 62.2 / 13.08 | 300.6 / 184.22 |
| Report | 5.1 / 4.08 | 4.9 / 5.25 |
| Delete rows and recalculate | 8.1 / 3.87 | 17.8 / 9.99 |
| Insert columns and recalculate | 9.1 / 3.80 | 22.8 / 13.45 |
| Calculation | 46.0 / 16.57 | n/a |
| Template | 9.3 / 7.90 | 11.6 / 13.83 |
| Properties | 0.3 / 0.70 | 0.2 / 0.41 |

These are retained measurements from `40734fa5ac`, not a fresh run of the current
source or a ranking against XLBench's whole field. Saved outputs receive scenario
validation; the earlier read-all and 20-sheet lanes check consumption/counts but
still need complete-value preflight before supporting a validated ranking.
The stock inputs are deterministic stand-ins. The two hosts' timings cannot prove
that OfficeIMO wins. XLBench's OfficeIMO read opens an editable workbook, whereas
Sylvan streams rows. Its Sylvan and MiniExcel writers use a precomputed total;
formula-capable writers emit a SUM formula. IronXL's published row is an older
snapshot. I keep those differences explicit in any comparison.

There is no CSV timing scenario in the inspected XLBench results. The existing
matched CSV cohort above is the useful baseline: raw reading remains about
8.0 ms against Sep's 4.6 ms, while typed parsing is about 10.8 ms against
ExcelReader.NET's 13.9 ms and CsvHelper's 32.5 ms. The next comparison should
qualify full-value XLBench-shaped reads across the leading libraries, keep
editable-workbook and tabular contracts visible, and broaden equivalent CSV
writer coverage before claiming overall parity.

## Batched implicit-row discovery (3 November)

I count possible implicit row tags in batches on net8.0 and net10.0, rather than
restarting the span search for each row. The scan retains every middle-byte and
token-boundary check, the row-count cap and a scalar tail. Cancellation is checked
initially and every 64 KiB. Older targets and hardware without acceleration keep
the scalar implementation. The proposed range still requires complete indexing,
coordinate qualification and XML validation before delivery. The public API,
dependencies, grid loader, writers and selector timing are unchanged.

The implementation is `9a2876d8eb`, against `28881d6e68`. The
[normalized comparison](excel-xlsx-range-discovery-2026-11-03.json) retains the
initial baseline, all narrow trials and three stable six-lane launches. The
stable baseline uses the same harness, unchanged dependency DLLs, pinned input,
eight warmups, twelve measurements and thirty-two invocations as both candidates.
Every heavy command takes the shared lock separately, allowing other validation
to run between launches. No outliers are removed.

| Lane | Library | Before ms | Candidate 1 / 2 ms | Before → candidate 1 / 2 MiB |
|---|---|---:|---:|---:|
| Cell-by-cell read | OfficeIMO | 9.669 | 9.567 / 9.462 | 2.273 → 2.273 / 2.273 |
| Cell-by-cell read | ExcelReader.NET | 6.411 | 6.381 / 6.384 | 2.217 → 2.216 / 2.217 |
| Cell-by-cell read | Sylvan | 29.116 | 28.876 / 28.134 | 2.546 → 2.546 / 2.546 |
| Cell-by-cell read | ExcelDataReader | 61.512 | 61.053 / 59.839 | 33.880 → 33.880 / 33.880 |
| Typed parse | OfficeIMO | 10.454 | 10.342 / 10.295 | 4.562 → 4.562 / 4.562 |
| Typed parse | ExcelReader.NET | 8.052 | 7.865 / 8.152 | 4.506 → 4.506 / 4.506 |

Reading improves by 1.1–2.1% and typed parsing by 1.1–1.5% in the stable cohort;
allocation is effectively unchanged. Unchanged controls move too: Sylvan improves
by up to 3.4% and ExcelDataReader by up to 2.7%. I do not attribute every timing
movement to the change or claim parity with ExcelReader.NET. The earlier narrow
trial's slower typed-parse launch, 12.520 ms against 10.826 ms, remains in the
evidence alongside its second candidate at 10.296 ms.

The sampled raw-read share in the general byte-sequence span search falls from
5.57% to 1.67%. Attribution shifts into the range-creation caller after JIT
optimization, so I do not report a precise standalone after percentage for range
discovery. Missing inference frames do not mean zero cost. Native inflation stays
at about 26.6% and complete canonical XML proof at about 5.5%. I retain the existing
exact-size inflation path and all its length checks; the earlier read-size trials
provided no useful improvement.

All 479 focused reader cases pass. Independent read-only review finds no actionable
issues. No tests change. The final net10.0 suites with `Category!=Performance` pass
7,754 Excel tests with five skips and all 938 CSV tests, including all twelve
independently authored omitted-reference cases. All four framework builds have
zero warnings/errors; osx-arm64 NativeAOT publish and smoke pass. Test compilation
retains warnings in unchanged test sources. net472 remains a cross-build without
Windows or PowerShell 5.1 runtime qualification.

## Pipelined XLSX inflation and indexing (3 November)

I require at least 20% lower medians for both cell-by-cell reading and typed
parsing in two matched pairs. The baseline is `8f3ed39a61`; the runtime change is
`79d839035a`. Both lanes meet that threshold in both pairs. The
[normalized evidence](excel-xlsx-pipeline-2026-11-03.json) retains every sample,
the initial baseline, the rejected numeric-fusion experiment, preliminary
pipeline trials and the four stable launches in baseline/candidate order.

Each stable launch runs all six lanes against the same pinned 50,000-row XLSX.
The harness and every dependency DLL are identical; only `OfficeIMO.Excel.dll`
differs. I use eight warmups, twelve measurements and thirty-two invocations,
without removing outliers. Every lane validates every value before measurement
and checks row counts and checksums while measuring. The comparison packages
remain ExcelReader.NET 7.3.4, Sylvan.Data.Excel 0.5.8 and ExcelDataReader 3.9.0,
all isolated in the opt-in benchmark project.

| Lane | Library | Pair 1 before → after ms | Pair 2 before → after ms | Allocation before → after MiB |
|---|---|---:|---:|---:|
| Cell-by-cell read | OfficeIMO | 9.627 → 7.406 | 9.823 → 7.470 | 2.273–2.274 → 2.285 |
| Cell-by-cell read | ExcelReader.NET | 6.414 → 6.486 | 6.394 → 6.394 | 2.217 → 2.217 |
| Cell-by-cell read | Sylvan | 28.947 → 29.484 | 29.178 → 29.216 | 2.545–2.546 → 2.546 |
| Cell-by-cell read | ExcelDataReader | 62.082 → 62.972 | 61.360 → 61.638 | 33.880 → 33.880 |
| Typed parse | OfficeIMO | 10.406 → 8.282 | 10.562 → 8.290 | 4.562 → 4.574 |
| Typed parse | ExcelReader.NET | 8.384 → 8.347 | 8.315 → 8.240 | 4.506 → 4.506 |

Reading improves by 23.1% and 24.0%; typed parsing by 20.4% and 21.5%.
Unchanged peer movement remains host and launch variation. OfficeIMO typed
parsing is close to ExcelReader.NET in this workload; raw reading still trails
it by about 14–17%. I do not infer a portable ranking or a result for other
workbook shapes from these M4 runs.

The serial profile puts native inflation at 26.1% of sampled raw-read thread
time, dense-row indexing at 18.6% and complete canonical XML proof at 5.6%.
I overlap foreground inflation with one indexing worker on an independent
archive. Unknown row counts use a provisional index and promote to the existing
bounded windows when necessary. The complete decompressed part, row index and
XML proof must finish before any source is published. Numeric/date conversion
and model construction retain their delivery timing.

The new profiles include both threads and JIT-shortened worker stacks. The
worker accounts for 32.6% of attributed raw-read thread time and 30.1% for typed
parsing, including synchronization waits. Native inflation remains substantial
at 24.0% and 22.6% respectively; it has not become a faster decompressor. These
sampled shares locate work and waiting, rather than proving lower total CPU.
Inlining shifts attribution between indexing and synchronization frames, so I
do not claim a standalone indexing speedup from their frame percentages.

This path applies to compressed UTF-8 parts with at least 1 MiB of uncompressed
worksheet XML, on net8.0/net10.0
when execution permits parallel work. Sequential execution, `MaxDegreeOfParallelism=1`,
diagnostic callbacks, explicit ranges, worksheet prefetch, WebAssembly and legacy
frameworks retain the serial path. Small or unsupported parts fall back. The independent
archive and worker add about 12 KiB of allocation per operation; physical-row
positions also use pooled metadata. I have not qualified peak memory or a
small-workbook timing benefit.

The independent ZIP/XML reader-boundary proof checks implicit coordinates,
bounded windows, early formula text, late invalid shared strings, CDATA and
trailing comments containing row-like text. The trailing-comment case and the
formula/window case fail before their fixes. All 486 focused cases pass, and
independent review confirms both defect classes are closed. NativeAOT executes
50,000 implicit rows through scalar reads and constructor-bound mapping.

Final net10.0 suites with `Category!=Performance` pass 7,760 Excel tests with
five skips and all 938 CSV tests, including the twelve original independent
omitted-reference cases. Builds for netstandard2.0, net8.0, net10.0 and net472
have zero warnings/errors; osx-arm64 NativeAOT publish and execution pass. net472
is cross-built on macOS, without Windows or PowerShell 5.1 execution. The existing
direct-XLS destination fact uses the equivalent offset/count stream write so it
also compiles on net472. Test compilation retains warnings in unchanged sources.
The grid loader, writers, binary formats, CSV runtime and public API are unchanged.

## XLSX scalar caches and paired measurements (4 November)

I target another 20% reduction from `c0e7d32665`. The final runtime change is
`84fc3f904c`, with the earlier character-proof, row-delivery and publication
changes. Both accepted series clear the target. The
[normalized evidence](excel-xlsx-raw-followup-2026-11-04.json) retains every block,
all earlier launches, failed acceptance pairs and rejected prototypes.

Long-separated launches showed large timing shifts, including in unchanged peer
libraries. I use two closely paired series for acceptance: both engine copies
load into separate assembly contexts in one .NET 10 process, with the same
harness and every dependency DLL identical except `OfficeIMO.Excel.dll`. Each
public workload still opens, consumes and disposes the complete reader or
constructs every typed record. Setup checks every value and header through the
independent readers; timed operations check counts and checksums. Each function
returns the same checksum from both copies before timing starts.

Each series has eight warmup rounds and twelve measured rounds. A round uses
four eight-operation blocks in ABBA or BAAB order, with case order rotated.
Each engine contributes sixteen operations per round; the table uses the median
of twelve round means. All blocks remain in the evidence. One delegate call
crosses the assembly-context boundary per complete operation, with no per-cell
adapter or overlapping engine work. Managed allocation covers all threads.

I also give each participant's read and object-consumption loop a separate
value-type JIT instantiation and no-inline boundary. Both loop bodies remain
byte-identical to the earlier harness. This isolates their call-site profiles;
I do not attribute every earlier stall to that one change.

| Lane | Library | Pair 1 before → after ms | Pair 2 before → after ms | Allocation before → after MiB |
|---|---|---:|---:|---:|
| Cell-by-cell read | OfficeIMO | 7.186 → 5.502 | 7.221 → 5.545 | 2.285 → 2.285 |
| Cell-by-cell read | ExcelReader.NET | 6.422 → 6.439 | 6.424 → 6.446 | 2.216 → 2.216 |
| Cell-by-cell read | Sylvan | 27.069 → 26.904 | 26.943 → 26.844 | 2.545 → 2.545 |
| Cell-by-cell read | ExcelDataReader | 57.309 → 58.371 | 57.928 → 57.097 | 33.880 → 33.880 |
| Typed parse | OfficeIMO | 8.233 → 7.128 | 8.283 → 7.073 | 4.574 → 4.575 |
| Typed parse | ExcelReader.NET | 7.902 → 8.067 | 8.031 → 7.976 | 4.506 → 4.506 |

Raw reading improves by 23.4% and 23.2%; typed parsing by 13.4% and 14.6%.
The unchanged peer medians move by at most 2.1%. Allocation remains essentially
unchanged. These results describe this pinned 50,000-row owned-string workload
on the M4, without establishing a portable or whole-XLBench ranking.

The retained changes remove repeated work while keeping complete qualification
before the first row:

- I qualify each initialized UTF-8 prefix once during inflation. Simple ASCII
  uses a fused search; other bytes retain full UTF-8/XML-character proof, and
  richer XML retains the complete XmlReader path.
- Fully qualified ASCII strings skip another character-count and normalization
  pass. Unicode, entities and literal/referenced carriage returns keep their
  established decoding rules.
- Indexed rows pass cancellation directly to window selection, without the XML
  callback token save/restore path. Cached implicit rows save rollback bounds
  only when they enter adaptive parsing.
- Scalar getters reuse the loaded-value slot and avoid a redundant primitive
  marker reset for unloaded text. Every getter retains its open-row and ordinal
  checks. The private cache arrays are readonly, allocated at that fixed field
  count; net8.0/net10.0 use managed-reference intrinsics for those validated slots.
  Legacy targets keep ordinary array indexing.
- The inflation producer owns its scan fields. Release/acquire publication lets
  a consumer use an available prefix without taking the monitor; blocking waits,
  complete proof, cancellation and producer-error precedence remain intact.

I reject the broad/selective numeric caches and the later short-Int32 parser
prototype: their preparation or dispatch costs did not give a repeatable gain.
A dedicated indexing thread reduced queue-delay tails, but did not make the
complete comparison consistently faster. I retain the original shared task
scheduler, without adding a process-wide scheduling policy or per-read native
thread. Native inflation remains substantial; I do not claim a faster inflater.

The independent compressed ZIP/XML reader-boundary proof now rejects late
invalid UTF-8, XML controls and noncharacters before exposing a row, and checks
Unicode, entity and carriage-return normalization. The existing precision corpus
calls the parser entry point, including signed zero and precision boundaries.
All 1,338 focused reader/mapping cases pass. Independent reviews cover character
qualification, publication ordering and the fixed-array/managed-reference
invariant; no actionable findings remain.

Final net10.0 suites with `Category!=Performance` pass 7,773 Excel tests with five
skips and all 938 CSV tests, including the twelve original independent
omitted-reference cases. Excel builds for netstandard2.0, net8.0, net10.0 and
net472 with zero warnings/errors. NativeAOT osx-arm64 publish/execution and an
actual browser-wasm runtime under Node pass. The WASM fixture checks all 6,000
rows and rejects a late invalid shared string before the first row. net472 is
cross-built on macOS, without Windows or PowerShell 5.1 execution. The public API,
selector timing, runtime dependencies, grid loader, cell/range/formatting APIs,
binary formats, writers and CSV runtime are unchanged.

## Escaped XLSX text: 4 November 2026

I measure a fresh baseline at `295cd6cd09`, which includes the previous qualified
reader through the merged performance work. The [normalized evidence](excel-xlsx-entity-allocations-2026-11-04.json)
retains both matched series, every block, the runner source, failed experiments,
input and assembly hashes, profiles and validation. The comparison harness is
`6bd01af67e`; the retained reader change is `55603ca9d4`.

The selected target is at least 20% less total read allocation for names containing
XML escapes. Every participant returns owned strings and consumes the same four
values for all 50,000 rows. Plain ASCII is a separate control: about 97% of its
existing allocation is already required by the unique returned strings.

These are medians of 24 round samples across two alternating paired series.
Allocation below is for the escaped profile; MB means 1,000,000 bytes.

| Lane | Escaped text, ms before → after | Allocation, MB before → after | ASCII, ms before → after |
|---|---:|---:|---:|
| OfficeIMO read | 28.668 → 9.757 | 10.830 → 4.876 | 5.489 → 5.614 |
| ExcelReader.NET read | 12.864 → 12.734 | 4.803 → 4.803 | 6.453 → 6.485 |
| Sylvan read | 31.411 → 31.530 | 5.147 → 5.147 | 27.045 → 27.051 |
| ExcelDataReader read | 65.706 → 65.738 | 46.082 → 46.082 | 57.741 → 56.099 |
| OfficeIMO typed parse | 30.486 → 11.559 | 13.230 → 7.276 | 6.964 → 6.995 |
| ExcelReader.NET typed parse | 14.504 → 14.355 | 7.204 → 7.204 | 7.911 → 7.913 |

Escaped raw-read allocation falls 55.0% in both series; typed allocation falls
45.0%. Time falls 66.0% and 62.1%, respectively. ASCII raw reading is 2.3% slower
and typed parsing 0.4% slower, with essentially unchanged allocation. Unchanged
peer aggregate times move by up to 2.8%; I do not claim statistical equivalence
or another 20% ASCII improvement.

The allocation profile identifies strings as the dominant cost. A predefined
entity used to force complete XmlReader qualification after indexing, then text
decoding created an intermediate string before the final result. I recognize
only XML's five predefined names during character qualification and fill one
final ASCII string directly. Structural, coordinate, style and shared-string
proof still finish before row delivery. Numeric references, Unicode, literal
carriage returns and richer XML retain their existing fallbacks.

Escaped attribute values also keep XmlReader normalization. The existing
reader-boundary duplicate-attribute test now uses a large independent worksheet:
it reproduces the preliminary candidate's missing exception when two namespace URI
spellings become identical after entity expansion. The corrected reader rejects
it. The compressed text regression checks all five names, double escaping and
late unknown or incomplete entities, alongside the existing normalization cases.

The 64 KiB worksheet buffer and packed numeric-cache experiments are removed:
their complete-operation comparisons did not give a material gain. CPU traces
include waits and logical stacks; they locate decoding and validation work but
do not establish faster native inflation. No inflater, scheduler or runtime
dependency changes are retained.

Final net10.0 suites pass 7,778 Excel tests with five skips and all 938 CSV tests,
including the twelve original omitted-reference cases. The focused proof passes
128 cases. All four framework builds have zero warnings or errors; NativeAOT
osx-arm64 and actual WASM under Node pass. XLSB/XLS escaped benchmark preflight
passes all six reader lanes, without a new binary timing claim. Public APIs,
selector timing, framework support, runtime dependencies and the grid loader
remain unchanged; net472 is cross-built without Windows execution.

## Quote-free CSV text snapshots: 4 November 2026

I target another 20% reduction in elapsed time for the existing 50,000-row,
ten-column text-snapshot comparison. The baseline is `41fbfd10e8`. The
[normalized evidence](csv-arm-text-reads-2026-11-04.json) retains every sample,
package version, input hash and assembly identity. Both engines receive the same
5,728,121-byte CSV content; OfficeIMO opens the prepared decoded text through
StringReader, while ExcelReader.NET consumes prepared UTF-8 bytes.

I freeze the benchmark harness and dependencies, replacing only OfficeIMO.CSV.dll.
One complete before/after pair covers all eleven lanes. A reversed repeat covers
the affected OfficeIMO raw and typed lanes and their ExcelReader.NET controls.
Each uses eight warmups, twelve measurements, sixteen invocations, unroll one
and no outlier removal. Medians below combine both series where repeated.
The evidence artifact’s `protocol.reproduction` records each leg’s exact command,
filter, frozen-harness setup and invocation count, including the shape controls.

| Lane | Library | Before ms | After ms | Allocation before → after MiB |
|---|---|---:|---:|---:|
| Raw read | OfficeIMO | 8.070 | 6.375 | 21.511 → 21.511 |
| Raw read | ExcelReader.NET | 7.606 | 7.715 | 21.508 → 21.508 |
| Raw read | Sylvan | 8.891 | 9.006 | 21.542 → 21.542 |
| Raw read | Sep | 4.708 | 4.755 | 20.835 → 20.835 |
| Raw read | CsvHelper | 18.312 | 18.297 | 21.529 → 21.529 |
| Raw read | Dataplat | 11.012 | 11.099 | 21.514 → 21.514 |
| Typed parse | OfficeIMO | 10.836 | 8.646 | 16.782 → 16.782 |
| Typed parse | ExcelReader.NET | 13.743 | 13.770 | 16.779 → 16.779 |
| Typed parse | CsvHelper | 32.410 | 32.333 | 32.275 → 32.274 |
| UTF-8 write | OfficeIMO | 7.262 | 7.018 | 16.009 → 16.009 |
| UTF-8 write | ExcelReader.NET | 6.581 | 6.539 | 15.960 → 15.961 |

Raw reading improves 21.0% and typed parsing 20.2%, with essentially unchanged
allocation. Writers are unchanged; their timing movement is a control, not a
writing improvement. Sep remains faster in the owned-string raw-read lane.

The CPU profile places 49.8% of sampled raw-read thread time in the per-row
Vector128 parser. I reuse the existing batch parser on ARM for text the existing
whole-input probe proves contains no quotes. Saturating UTF-16 packing produces
one punctuation mask per block without turning Unicode low bytes into delimiters.
Static quote-mode specialization removes unnecessary quote-state work. The
serial reader caches batch eligibility, while its original materialization and
pooled-storage implementation stays intact.

Quoted and multiline ARM inputs retain their per-row reader. ARM parallel
projection retains scalar batch admission before record factories run; AVX2
retains its existing completed-prefix behavior. Strict quoted fields are checked
before trimming, and all three per-record entry points retain the strict fallback
instead of the permissive trimmed AVX2 parser. The independent malformed-input
reproductions fail before those fixes; regression theories cover trimming,
oversized fallback, Unicode, retained strings and factory/error ordering.

Unrelated CI test jobs ran on this host during some shape controls. I retain all
samples and make no quiet-host or portable-ranking claim. Each 25,000-row shape
also runs in a fresh process, so one shape cannot train another's branch profile.
Those controls and their variation remain in the evidence rather than being
substituted for the main cohort.

The XLSX control is unchanged: plain raw reads measure 5.533 ms for OfficeIMO
and 6.328 ms for ExcelReader.NET; escaped raw reads measure 9.656 and 12.905 ms.
The other libraries and typed controls remain in the evidence. Profiling locates
inflation, indexing synchronization and entity validation costs. A conditional
publisher-notification trial measures 5.718/9.862 ms for plain/escaped raw reads,
so I remove it. I claim no additional XLSX gain from this pass.

The implementation is `d50de622e2`. The public API and four library targets remain
unchanged, with no new production dependency. Final net10.0 suites pass 7,778
Excel tests with five expected skips and all 949 CSV tests; net8.0 CSV passes 940.
All four targets build and native osx-arm64 AOT passes, including 257 Unicode
rows above 64 KiB, quoted fallback and batch rollover. AVX2 runtime execution and
Windows net472 execution are unavailable locally; their library targets compile.

## ARM stream and partition readers and XLSX validation: 4 November 2026

I extend block scanning to the remaining CSV UTF-8 stream, buffered-line and
partition-discovery paths. These use the existing parsing rules and share
Unicode-safe masks with the text reader. Quoted records retain the established
parser, and partition planning retains factory and error ordering. There is no
public API, target-framework or production-dependency change.

The baseline is `ce4d15b353`, which contains the earlier CSV text-snapshot work
and upstream `9908041b8b`. CSV implementation is `6d3efb8a70`; XLSX validation
is `2e8fa5833d`. The [normalized evidence](csv-excel-arm-readers-2026-11-04.json) retains every measured sample,
allocation, package version, input identity, source hash and assembly identity.
I freeze the harness and dependencies, replacing only OfficeIMO.CSV.dll for CSV
or OfficeIMO.Excel.dll for Excel. All setup validation stays enabled.

CSV uses eight warmups, twelve measurements, thirty-two invocations and no
outlier removal. One complete A1/B1 pair covers all lanes below; reversed B2/A2
repeats cover affected CSV readers, the byte-input control and parallel records.
Medians combine all retained samples where repeated. XLSX repeats every lane in
all four legs, with sixteen invocations. Execution is serialized on the same M4
at normal priority, with no affinity or quiet-host claim.

CSV results use the same generated ten-column content. Text readers receive
prepared decoded text; the stream lane and byte-input control receive prepared
UTF-8 bytes. Raw string lanes materialize every field. Borrowed-span controls
remain separate from those ownership contracts. Parallel lanes return ordered
records with every value validated. The 50k snapshot, typed and write lanes
retain their existing work; writer timing movement is a control.

| Workload | Lane | Before ms | After ms | Allocation before → after MiB |
| --- | --- | ---: | ---: | ---: |
| 25k mixed | OfficeIMO row callback | 17.848 | 3.294 | 10.821 → 10.821 |
| 25k mixed | OfficeIMO materialized spans | 3.972 | 2.686 | 10.751 → 10.751 |
| 25k mixed | CsvHelper strings | 9.278 | 9.154 | 10.772 → 10.772 |
| 25k mixed | Sylvan strings | 4.550 | 4.412 | 10.785 → 10.785 |
| 25k mixed | Sylvan borrowed spans | 2.923 | 2.878 | 0.035 → 0.035 |
| 25k mixed | Dataplat strings | 5.442 | 5.345 | 10.756 → 10.756 |
| 25k mixed | Sep strings | 2.351 | 2.256 | 10.414 → 10.414 |
| 25k mixed | Sep borrowed spans | 0.866 | 0.851 | 0.002 → 0.002 |
| 25k mixed | ExcelReader.NET strings | 3.732 | 3.776 | 10.750 → 10.750 |
| 25k mixed | OfficeIMO UTF-8 stream | 6.169 | 4.030 | 10.416 → 10.416 |
| 50k snapshot/typed/write | OfficeIMO raw | 6.282 | 5.976 | 21.511 → 21.511 |
| 50k snapshot/typed/write | ExcelReader.NET raw | 7.524 | 7.753 | 21.508 → 21.508 |
| 50k snapshot/typed/write | Sylvan raw | 8.863 | 8.862 | 21.542 → 21.542 |
| 50k snapshot/typed/write | Sep raw | 4.639 | 4.545 | 20.835 → 20.835 |
| 50k snapshot/typed/write | CsvHelper raw | 19.012 | 18.300 | 21.529 → 21.529 |
| 50k snapshot/typed/write | Dataplat raw | 10.703 | 10.805 | 21.513 → 21.513 |
| 50k snapshot/typed/write | OfficeIMO typed | 8.598 | 8.536 | 16.782 → 16.782 |
| 50k snapshot/typed/write | ExcelReader.NET typed | 14.168 | 14.177 | 16.779 → 16.779 |
| 50k snapshot/typed/write | CsvHelper typed | 32.295 | 32.665 | 32.274 → 32.274 |
| 50k snapshot/typed/write | OfficeIMO write | 5.909 | 5.964 | 16.009 → 16.009 |
| 50k snapshot/typed/write | ExcelReader.NET write | 6.477 | 6.520 | 15.960 → 15.960 |
| 25k quoted, DOP 16 | OfficeIMO parallel records | 10.353 | 8.439 | 9.833 → 9.834 |
| 25k quoted, DOP 16 | Sep parallel records | 7.434 | 7.111 | 9.890 → 9.892 |

The targeted reductions are **81.5%** for reusable callbacks, **32.4%** for
materialized field spans and **34.7%** for UTF-8 stream reads. Parallel projection
improves **18.5%**. Allocations are essentially unchanged. The gain comes from
avoiding repeated scalar scans; it is not a blanket speedup for every CSV API.
Sep remains faster in the owned-string raw-read lane.

I also run quoted and multiline controls in fresh processes. Quoted callback,
span and stream results are 33.068 → 33.279, 6.494 → 6.623 and 7.789 → 7.991 ms.
Multiline results are 55.068 → 55.503, 5.636 → 4.109 and 6.949 → 5.391 ms.
Those shapes and their variation remain in the evidence rather than replacing
the main comparison.

The review reproduction exposes a shared quoted-prefix bug: empty columns after
a quoted field can collapse, shifting later values or rejecting valid width.
Two of six public-reader cases fail before correction. The shared buffered and
text tail helpers now retain each pending empty column; the existing generic
text continuation remains a passing control. The corrected focused run passes
all 96 cases. This fixes the existing x64 helper as well as the newly admitted
ARM route.

For XLSX, I scan each XML byte block once and consume every special-byte match.
The complete UTF-8 and structural XML proof remains before first-row delivery.
Entities, forbidden controls, noncharacters and `]]>` retain their checks across
block boundaries. A short-run ASCII decoding trial adds no meaningful benefit,
so I remove it. Plain XLSX does not enter the changed special-byte validator and
remains a control.

### Plain XLSX, 50k rows

| Lane | Before ms | After ms | Allocation before → after MiB |
| --- | ---: | ---: | ---: |
| OfficeIMO typed | 7.102 | 7.302 | 4.574 → 4.574 |
| ExcelReader.NET typed | 8.076 | 8.036 | 4.506 → 4.506 |
| OfficeIMO raw | 5.544 | 5.575 | 2.286 → 2.286 |
| Sylvan raw | 28.070 | 28.369 | 2.546 → 2.546 |
| ExcelDataReader raw | 60.700 | 60.278 | 33.881 → 33.881 |
| ExcelReader.NET raw | 6.386 | 6.401 | 2.217 → 2.217 |

### Escaped-text XLSX, 50k rows

| Lane | Before ms | After ms | Allocation before → after MiB |
| --- | ---: | ---: | ---: |
| OfficeIMO typed | 11.591 | 10.487 | 6.939 → 6.939 |
| ExcelReader.NET typed | 14.829 | 14.808 | 6.870 → 6.870 |
| OfficeIMO raw | 9.762 | 8.747 | 4.650 → 4.650 |
| Sylvan raw | 32.005 | 32.305 | 4.908 → 4.908 |
| ExcelDataReader raw | 68.935 | 68.305 | 43.948 → 43.948 |
| ExcelReader.NET raw | 12.936 | 12.860 | 4.581 → 4.581 |

Escaped raw reads improve **10.4%** and typed parsing **9.5%**. They do not reach
20% in this cohort. Plain and peer timing changes are retained as controls.
The binary readers have no equivalent explicit x86-only scanning branch in the
inspected paths; XLS/XLSB and writing code are unchanged by this pass.

These numbers qualify ARM64 on this Mac. Modern Windows ARM64 can select the
same eligible masks; Windows x64 already has AVX2 scanning and receives shared
fixes and portable XML validation. I do not infer their timing from M4 results.
The net472 and netstandard2.0 implementations retain their compatible fallbacks.

Final proof passes 7,784 Excel net10.0 tests with five expected skips, all 965
CSV net10.0 tests and all 956 CSV net8.0 tests. Both libraries build for all four
targets. Native osx-arm64 AOT passes for CSV stream/text/partition parsing and
large escaped implicit XLSX raw and typed reads. The focused Excel run passes
130 cases, including deliberately aligned forbidden XML sequences. The nine
aligned XML cases use canonical inline-cell text with valid controls. Removing
the two character guards makes all nine fail; restoring the unchanged
implementation passes the final suite. Windows/x64
performance and Windows net472 runtime need their own execution evidence.

## General XLSX reads and current comparisons: 4 November 2026

I target another 20% reduction without processor-specific changes. The baseline
is `09b7ca9eef`; the reader changes are `16fba79a59` and `be55517b5e`.
The [normalized evidence](excel-xlsx-general-reads-2026-11-04.json) retains every
sample, assembly and input hash, option, package version and validation result.
The host remains the M4 described above. These are general reader changes
measured on this Mac; Windows throughput remains unmeasured.

### What the current upstream tables establish

I check these sources at their recorded revisions rather than treating different
workloads or hardware as one ranking:

- [Mark Pflug's benchmarks](https://github.com/MarkPflug/Benchmarks/tree/cda31f757224af20d5faf3d1e4003b4675cd5cb5)
  separate fourteen-column typed reads, object binding and one-column sums.
  Their project pins ExcelReader.NET 1.2.5 and Sylvan.Data.Excel 0.5.6, and their
  published Excel table has no OfficeIMO row. I use the authentic, hash-pinned
  65K fixture with our fully validated fourteen-column observation.
- [XLBench's results](https://jafin.github.io/XLBench/results.html) use OfficeIMO
  3.5.3 and XLibur 0.800.0. Its OfficeIMO read-all adapter loads an editable
  document and enumerates cells. It does not measure `OpenReader`. IronXL's
  marked rows are carried licence-limited snapshots. I add XLibur to the same
  sales scan here; this does not reproduce XLBench's complete mixed-value,
  formula, styling, editing or save workloads, or establish a new published rank.
- [ExcelReader.NET 7.4.0](https://github.com/GabrielMarquezMatte/ExcelReader/releases/tag/v7.4.0)
  adds writer styling and a net472 companion using a native C ABI. Its core
  remains net10.0; the companion is a different deployment contract from
  OfficeIMO's managed targets. Its benchmark document now distinguishes borrowed
  UTF-8 spans from materialized strings, while its OfficeIMO comparison still
  uses 3.5.1. I use published 7.4.0 packages and owned strings, and add its memory
  and string-interning options. Parallel sheet APIs and writer styling are not
  measured in this read cohort.

### Removed duplicate work

Loaded-document snapshot qualification inflated a worksheet and walked all its
XML, then indexed reading inflated it again. Prefixed XML could require another
complete namespace-validation walk. I retain the qualified bytes in the existing
bounded single-part slot and carry the completed namespace proof with those
exact bytes. The shared validator keeps the original namespace rules; row,
coordinate, value, style, shared-string, budget and cancellation checks remain.
Declined qualification and unsupported shapes retain their original routes.

The CPU-only profile contains no allocation listener. Selected read stacks show
32.48 to 24.81 seconds of sampled thread time; the repeated XML walk disappears
and sampled inflater time falls from 4.48 to 2.07 seconds. These are diagnostic,
inclusive thread stacks with waits, not an additive elapsed-time breakdown.

The strongest paired result is a supplemental 10,000-by-150 presence scan,
including its header cells. It validates all 1,500,000 nonempty positions; it
measures `IsDBNull`, not decoded-value throughput. This is our supplemental
workload, not a published XLBench scenario. A1/B1/B2/A2 launch medians are
984.12/724.04/581.33/750.83 ms. Averaging the two launch medians per side gives
867.48 to 652.69 ms, **24.8% less time**; each pair improves more than 20%.
The SDK control is 1,065.39 to 1,050.80 ms. I retain the substantial variation.
Allocation is 88.875 to 88.550 MiB for OfficeIMO and about 1,071 MiB for the SDK.

The fully decoded loaded sales scan improves 243.88 to 204.11 ms, **16.3%**,
in the same ABBA cohort, with allocation 7.129 to 7.048 MiB. Separate native
`OpenReader` controls are 65.19 to 66.19 ms with unchanged 0.103 MiB allocation;
there is no demonstrated raw-read gain. The target is met for the wide loaded
scan, not for every XLSX read.

### Complete sales comparison

These are the final complete before/after launches using one frozen harness,
all fourteen typed values and the same checksum. Each has eight warmups, twelve
measurements and one invocation, without outlier removal. The earlier ABBA and
separate raw controls remain in the evidence rather than being replaced by this
single pair. Memory factories receive already prepared bytes outside timing;
OfficeIMO uses its public Stream factory, which still owns a copy internally.
The two prefetch options select each library's documented behavior; OfficeIMO's
option overlaps worksheet decompression with metadata parsing, while its default
eligible path overlaps indexing with inflation.

| Sales lane | Before ms | After ms | Allocation before → after MiB |
| --- | ---: | ---: | ---: |
| OfficeIMO OpenReader | 62.906 | 62.696 | 0.103 → 0.103 |
| OfficeIMO prefetch | 89.535 | 91.645 | 0.108 → 0.108 |
| ExcelReader.NET | 55.815 | 57.100 | 0.023 → 0.023 |
| ExcelReader.NET prefetch | 38.584 | 39.723 | 0.034 → 0.039 |
| Sylvan | 181.756 | 184.340 | 0.640 → 0.638 |
| ExcelDataReader | 384.289 | 390.141 | 186.648 → 186.651 |
| ClosedXML | 973.644 | 947.249 | 708.583 → 708.583 |
| EPPlus | 686.323 | 681.642 | 844.123 → 844.123 |
| MiniExcel | 464.460 | 458.630 | 852.862 → 852.862 |
| OfficeIMO loaded document | 244.809 | 207.824 | 7.129 → 7.047 |
| OfficeIMO memory Stream | 60.488 | 61.963 | 6.549 → 6.549 |
| ExcelReader.NET memory | 56.067 | 56.142 | 0.022 → 0.021 |
| ExcelReader.NET intern strings | 56.301 | 56.334 | 0.035 → 0.035 |
| XLibur loaded document | 399.497 | 376.299 | 97.974 → 97.974 |

### Generated XLSX and CSV controls

The fixed 50,000-row, four-column XLSX fixtures return unique owned names and
consume integers, dates and doubles; typed lanes construct one record per row.
Eight warmups and twelve measurements use sixteen invocations. Both plain and
escaped text are retained, with every preflight value checked.

| XLSX lane | Plain ms before → after | Escaped ms before → after |
| --- | ---: | ---: |
| OfficeIMO Read | 9.280 → 5.525 | 19.363 → 8.441 |
| ExcelReaderNet Read | 9.195 → 6.354 | 15.175 → 12.825 |
| Sylvan Read | 28.708 → 28.583 | 44.618 → 32.517 |
| ExcelDataReader Read | 76.177 → 61.782 | 119.496 → 69.727 |
| OfficeIMO Parse | 8.540 → 7.574 | 10.964 → 10.668 |
| ExcelReaderNet Parse | 8.359 → 8.507 | 15.220 → 15.228 |

Several unchanged engines are also much slower in the before launch. I retain
these samples and attribute no raw-reader speedup to this pair. The separate
raw controls above provide the useful before/after check for that path.

The evidence also retains all XLS/XLSB reader and typed controls. Their product
paths are unchanged. The latest CSV baseline uses ExcelReader.NET 7.4.0 too;
there is no CSV runtime change in this PR. Raw CSV lanes materialize every field.

| CSV library | Generated 50k × 10 ms | Sales 65k × 14 ms |
| --- | ---: | ---: |
| OfficeIMO | 6.724 | 17.505 |
| ExcelReader.NET | 7.637 | 32.619 |
| Sylvan | 9.090 | 23.361 |
| Sep | 4.713 | 13.471 |
| CsvHelper | 18.200 | 41.422 |
| Dataplat | 11.090 | 25.809 |
| LumenWorks | — | 26.497 |

Sep remains the raw CSV performance target. Native real-workbook XLSX reading
still has inflation, namespace validation and indexing costs; newer parallel
options need separate matched-work comparisons. The present evidence does not
establish current rankings against unmeasured Excel-PRIME, HypeLab, RecordParser,
FourLambda, NPOI, Telerik or licensed snapshot engines. A published XLBench rank
needs the current package in its actual suite on the same machine.

The namespace regression uses an independent large ZIP/XML fixture at the public
loaded-reader boundary. Valid prefixed values pass; a foreign namespace on the
value element is rejected. Baseline and candidate both pass; deliberately forcing
the proof flag makes the rejection test fail, then restoring the source passes.
The focused run passes 128 cases. Final net10.0 suites pass 7,787 Excel tests
with five expected skips and all 965 CSV tests. Excel builds for all four targets;
net472 tests compile with fourteen existing warnings. Both comparison projects
build for net8.0 with the explicitly separate ExcelReader.NET 3.1.0 cohort.
Native osx-arm64 AOT executes the large prefixed loaded snapshot and existing
escaped implicit scalar and typed reads. Windows net472 execution is unmeasured.
No public API, grid loader, selector timing or production dependency changes.

## Indexed numeric reads and current comparison coverage: 5 November 2026

I measure the next candidate against `376ab595af`, whose source tree equals the
merged baseline `e163ccb366`. The candidate is `887a8591a6`; the
[normalized evidence](tabular-reader-followup-2026-11-05.json) retains source,
assembly and fixture hashes, every warmup and workload sample, allocations and
validation results. These results are from the same M4 host, at Normal priority.
The Windows cohort below is separate; neither establishes a whole-market ranking.

Eligible prefetched worksheets now overlap inflation with the existing bounded
indexing worker. Scalar numeric getters avoid general object dispatch while
preserving the configured numeric type, lazy date conversion and getter-order
cache behavior. With `NumericAsDecimal`, plain non-date literals of at most
fifteen digits use a scale-normalized decimal path; other spellings, formulas,
converters and dates retain the ordinary parser. Validation still finishes before
the first row is delivered. The public API, selector timing, production
references and target frameworks are unchanged.

### Matched sales reads

The primary comparison freezes the benchmark and dependency assemblies and swaps
only OfficeIMO.Excel. Four launches run before/after/after/before, each with
twelve warmups, twelve measurements and sixteen invocations, with every outlier
retained. The table averages the two launch medians on each side; it is not a
statistical equivalence test. Every operation validates all fourteen typed values,
row count and ordered checksum.

| Lane | Before ms | After ms | Reduction | Allocation after KiB |
| --- | ---: | ---: | ---: | ---: |
| OfficeIMO | 66.584 | 55.742 | 16.3% | 104.69 |
| OfficeIMO prefetch | 84.820 | 55.344 | 34.8% | 105.02 |
| ExcelReader.NET 7.4.0 | 54.197 | 53.203 | 1.8% | 16.93 |
| ExcelReader.NET 7.4.0 prefetch | 37.867 | 37.180 | 1.8% | 33.18 |

Unchanged controls move by about 1.8%. Both paired OfficeIMO default reductions
are 16.3%; the prefetch pairs improve by 35.0% and 34.5%. The 20% target is met
for prefetch, not for default reads. The prefetched comparison still leads.
A separate matched pair isolates the short-literal shortcut: OfficeIMO moves
58.021 to 55.138 ms, with its unchanged control moving 53.961 to 53.478 ms.
That smaller result is not the full candidate's improvement.

The fixed generated XLSX control remains essentially unchanged. Plain/escaped
OfficeIMO cell reads are 5.507/8.566 ms and typed parses 7.184/9.992 ms; the
corresponding ExcelReader.NET results are 6.195/12.576 and 7.593/14.059 ms.
Sylvan reads are 27.935/31.889 ms and ExcelDataReader reads 59.565/67.823 ms.
All use the same baseline-produced files, eight warmups, twelve measurements and
sixteen invocations. I do not attribute the unchanged workload to this change.

### Current package coverage

The opt-in modern CSV executable compares complete owned strings from the same
hash-pinned 65K-by-14 sales file. It remains outside the normal solution. The
main CSV executable retains its existing CsvHelper 33.1.0 lane; CsvHelper 34's
new API is isolated here. FourLambda.Csv 1.1.0 carries MPL-2.0 and uses its
software fallback on this host; CsvHelper 34.0.0 uses its Apache-2.0 license
option. Sep 0.17.1 is MIT. Each operation opens the input and validates every
field, count and ordered checksum; borrowed spans are not owned strings.

| Owned-string CSV reader | Median ms | Allocated MiB |
| --- | ---: | ---: |
| OfficeIMO | 14.757 | 34.211 |
| Sep 0.17.1 | 13.180 | 34.217 |
| CsvHelper 34.0.0 | 11.816 | 34.209 |
| FourLambda.Csv 1.1.0 | 18.866 | 35.714 |

The main CSV suite also includes RecordParser 2.3.0 (MIT), with explicit ordinal
mapping, invariant conversion, round-trip dates and ordered parallel output.
These are ten-field typed records; they are a separate workload from the table
above. All output records and their order are validated.

| Typed CSV workload | OfficeIMO ms | Sep 0.17.1 ms | RecordParser 2.3.0 ms |
| --- | ---: | ---: | ---: |
| 25K records, serial | 11.678 | 12.719 | 19.054 |
| 100K records, serial | 51.370 | 55.928 | 80.198 |
| 100K records, ordered DOP 8 | 39.502 | 34.331 | 40.592 |
| 100K records, ordered DOP 16 | 36.674 | 33.228 | 43.599 |

Excel-PRIME 5.2610.18 (MIT) adds managed forward-only XLSX/XLSB coverage, with
both default cell conversion and style conversion. Every row is disposed and all
fourteen typed columns are observed. There is no native inflater plugin or
reused extracted worksheet. These launches use twelve warmups, twelve
measurements and eight invocations; all controls run in the same cohort.

| Workbook reader | XLSX ms / MiB | XLSB ms / MiB |
| --- | ---: | ---: |
| OfficeIMO | 56.141 / 0.103 | 40.236 / 0.108 |
| ExcelReader.NET 7.4.0 | 54.189 / 0.017 | 34.916 / 0.017 |
| ExcelReader.NET 7.4.0 prefetch | 38.165 / 0.033 | — |
| Excel-PRIME 5.2610.18 | 240.136 / 24.449 | 69.230 / 76.367 |
| Excel-PRIME with style conversion | 236.913 / 2.655 | 70.852 / 76.436 |

Complete-write controls remain unchanged: XLS is 15.485 ms for OfficeIMO versus
5.450 ms for ExcelReader.NET; XLSB is 15.612 versus 5.490 ms. XLSX is 9.644,
7.884 and 11.121 ms for OfficeIMO, ExcelReader.NET and SpreadCheetah respectively.
CSV is 6.788 versus 6.726 ms. The evidence preserves allocation and output
validation for every writer; these measurements include complete files.

### Windows x64 qualification

The [Windows evidence](tabular-readers-windows-2026-11-05.json) contains forty
qualified lanes, all 480 samples at each stage, fixture hashes and forty-nine
binary bindings. The source is `887a8591a6`, with the same baseline as above.
The host is Windows 11 Pro build 26300, Ryzen 9 9950X3D2, SDK 10.0.403 and runtime
10.0.14, using its existing High performance plan. The two masks select separate
96 MiB L3 domains. Timing processes use verified Normal priority and affinity.

Matched XLSX uses one before/after pair per domain, reversing the order on the
second domain. Each launch has twelve warmups, twelve measurements and sixteen
invocations, without outlier removal. Only the OfficeIMO.Excel assembly and PDB
change within the frozen baseline harness.

| Lane | `0xFFFF` before → after ms | Reduction | `0xFFFF0000` before → after ms | Reduction |
| --- | ---: | ---: | ---: | ---: |
| OfficeIMO | 72.017 → 53.916 | 25.1% | 68.315 → 54.323 | 20.5% |
| OfficeIMO prefetch | 91.047 → 56.908 | 37.5% | 80.124 → 58.662 | 26.8% |
| ExcelReader.NET 7.4.0 | 50.964 → 53.227 | -4.4% | 46.299 → 47.765 | -3.2% |
| ExcelReader.NET 7.4.0 prefetch | 40.178 → 38.986 | 3.0% | 36.871 → 40.046 | -8.6% |

The default and prefetched candidate improve by more than 20% on both domains.
Unchanged controls range from 3.0% faster to 8.6% slower under ordinary host
activity; these are single launches per side, not statistical equivalence or
universal speedup claims. Some allocation readings vary materially even for
controls. I retain those per-process values without treating the differences as
allocation improvements.

The additional current-reader runs use the same complete observations and options
as the Mac cohort, with twelve warmups and twelve measurements. CSV uses sixteen
invocations; the workbook lanes use eight. Each current-reader launch uses fixed
BenchmarkDotNet method order, without randomized or counterbalanced library order.
Host drift can affect those comparisons. Close pairs such as CSV's 20.978 and
20.544 ms do not establish a leader or statistical equivalence.

| Format and reader | `0xFFFF` median ms | `0xFFFF0000` median ms |
| --- | ---: | ---: |
| CSV — OfficeIMO | 20.978 | 20.035 |
| CSV — Sep 0.17.1 | 23.477 | 22.309 |
| CSV — CsvHelper 34.0.0 | 13.852 | 14.957 |
| CSV — FourLambda.Csv 1.1.0 | 20.544 | 24.258 |
| XLSX — OfficeIMO | 53.591 | 54.806 |
| XLSX — ExcelReader.NET 7.4.0 | 50.374 | 52.604 |
| XLSX — Excel-PRIME 5.2610.18 | 295.016 | 309.232 |
| XLSX — Excel-PRIME with style conversion | 332.762 | 306.981 |
| XLSB — OfficeIMO | 42.188 | 46.443 |
| XLSB — ExcelReader.NET 7.4.0 | 29.392 | 37.429 |
| XLSB — Excel-PRIME 5.2610.18 | 91.789 | 96.800 |
| XLSB — Excel-PRIME with style conversion | 94.233 | 105.053 |

FourLambda uses its AVX2 scanner on this host. The initial XLSB legs inherited
High priority and are excluded; all eight XLSB rows above are Normal-priority
replacements. Their harness reapplies the optional priority setting in XLSB setup,
with every participant using the same harness. The maintained benchmark now does
the same. Intermediate load samples are unavailable for these replacements;
start/end observations remain in the evidence. The artifact now retains all ten
recorded PowerShell argument arrays, environment overrides and the exact recheck
source patch. Its file hashes are explicitly reconstructed from the original Git
blob and retained additions; observed DLL/PDB hashes remain separate. Build and
validation commands are expanded retained script templates. The prefetched XLSX
and current CSV gaps remain on both platforms.

### Proof and remaining costs

The existing numeric reader-boundary theory now covers both numeric-object
modes, decimal bit patterns and mixed scalar getter order. The focused run
passes 59 cases; a separate seeded parity probe checks 1,000,010 accepted literal
values against the original double-to-decimal conversion without a difference.
Excel compiles for netstandard2.0, net472, net8.0 and net10.0; Excel.Tests also
compiles explicitly for net472. Actual Excel and CSV NativeAOT programs execute
successfully. Final net10.0 suites pass 7,795 Excel cases with five expected
skips and all 965 CSV cases. Comparison executables build and validate on net8.0
and net10.0; net8's legacy ExcelReader package is not the 7.4.0 throughput cohort.

The initial net8.0 PRIME preflight returned zero without dispatching validation.
The dispatcher now sits outside the .NET 10 conditional, and both target runs
must print the explicit success marker. The normalized evidence marks the old
net8.0 result as superseded.

The candidate also includes the shared file-claim correction needed by the
concurrent image-save check: collision probing retries if another writer removes
its claim between creation and inspection. Exclusive creation and persistent
permission failures retain their existing behavior. Both shared-source consumers
compile for all four targets. Local focused runs pass seven Drawing, twenty-nine
Core storage and fourteen Reader cases. Native Windows net8.0 and net10.0 runs
at `9c3d0981cb` pass the same seven/twenty-nine/fourteen cases per framework.
Of 100 TRX passes, 24 Shared cases return before Unix-only assertions, leaving
76 native assertion cases. The Windows Reader permission and pending-deletion
cases execute through both compiled claim implementations. Source, assembly and
evidence hashes are retained separately from throughput results.

The new XLSX sample still shows inflation as the largest calling-thread stack.
The indexing worker spends substantial time waiting for produced bytes; those
inclusive sampled thread spans include waits and are not an additive CPU or
elapsed-time breakdown. The CSV no-inlining diagnostic identifies owned-string
decoding and the getter path, followed by row scanning; disabling inlining is a
diagnostic setting, not a measured product configuration. CSV runtime and binary
writers have no changes in this candidate. Their remaining gaps are preserved.

## Remaining costs and limits

Parity across formats is incomplete. Generated owned-string XLSX reads remain
competitive, while the real sales workbook retains a native raw-read gap. The
loaded-document gains above do not close that gap. Earlier binary-format cohorts
retain gaps. For simple ASCII, the remaining read cost is structural
rather than one hidden hot spot. OfficeIMO proves the whole part before delivering the first row and
gives the data reader a fixed field count. It therefore makes a validation and indexing pass and then a delivery
pass; ExcelReader.NET reads each row once. Eligible large XLSX reads now overlap
inflation and indexing, while preserving complete proof before delivery. Inflation
remains a substantial part of the XLSX and XLSB reads. Typed parsing qualifies every mapped cell on the worksheet
reader before the compiled mapper reads it.

The XLS and XLSB writers are the `WriteData` plus `Save` route. That route finishes source enumeration before
selectors run and retains their boxed values until saving. Privately enumerated
source rows are released as projection consumes them; caller-owned indexed sources
keep their original lifetime. Earlier stage profiling puts registration at about
7 ms of each write against 0.7 ms to generate the same rows. XLSB
deflate takes about another 5 ms; exact RK encoding reduces the numeric payload
where possible. Imported and asynchronous XLS saves retain compound-file staging.
Removing the buffering would
change when selectors and source enumeration run, so I leave that contract
unchanged here.

These are single M4 cohorts with OS scheduling across both core types. I do not
infer Windows, .NET Framework runtime, peak-memory or large-workbook results from
them.

## Correctness and compatibility proof

The independent omitted-reference fixture is authored as ZIP/XML, without a
third-party writer. Its single reader-boundary theory covers UTF-8/UTF-16,
streaming and snapshot mapping, loaded DOM, parallel rows and forward/backward
cell lookup. Before the fix, both grid-lookup cases fail at A2; the other eight
initial routes pass. The final twelve-case theory also checks read-only lookup
and DOM preservation. The fix only changes private coordinate lookup; the grid
loader and public cell/range/formatting API are unchanged. The focused omitted
and implicit-coordinate run passes 136 cases.

The native-date proof extends the existing insertion regression across XLS and
XLSB, both date systems and both insertion routes, and adds a date to the existing
uncached sparse-table case. The focused final run passes 32 cases. Every measured
writer also passes independent ExcelDataReader and strict-reader validation.

For the 2 November cohort, Excel builds for netstandard2.0, net8.0, net10.0 and net472; both comparison projects
also build for net8.0. The net10.0 osx-arm64 NativeAOT publish and smoke pass,
including constructor-bound record mapping. Final net10.0 correctness runs use
`Category!=Performance`: Excel.Tests passes 7,742 with five opt-in/platform skips;
CSV.Tests passes all 938. No Office or GUI process is used. Review is a structured
self-review; an independent reviewer was unavailable.

For the 3 November changes, the existing reader-boundary proof already covers the
changed behaviour, so I add no tests. XLSB inline and shared strings with paired
and unpaired surrogates and NUL keep their decoded values. Inline-string count
and truncation failures keep their discovery errors. Native XLS long ASCII and
Unicode strings that span CONTINUE records, cached formula strings and rich-text
shared strings keep their output, and the pooled-cache clearing contract still
holds. The focused XLS, XLSB, reader, shared-string and mapping run passes 2,349
cases with two skips. Excel builds for netstandard2.0, net8.0, net10.0 and net472.

## Typed CSV object writes on 7 November 2026

`CsvDocument.WriteObjects` and `CsvRowWriter.WriteObject` stage known invariant
scalar properties through the existing span formatter. This avoids boxing and
per-property formatted strings. Core owns the property schema and compiled
getter plan, while CSV retains escaping and row output. Text-only schemas use
the existing text projector. Getter and formatter order, captured row culture,
large-field fallback and validation retain their existing contracts.

I compared the merged `d791174e30` baseline with the same public typed benchmark,
50,000 prepared mixed ten-column records, complete UTF-8 output and `ToArray`.
Setup validates every property and header through both readers. The two mirrored
run orders use twelve warmups, twelve measurements, sixteen invocations, normal
priority and retained outliers on the M4 host with .NET 10.0.14.

| Public benchmark method | ABBA baseline to candidate ms | BAAB baseline to candidate ms | Reduction |
| --- | ---: | ---: | ---: |
| `OfficeIMO_Write` | 9.2160 to 6.0831 | 9.2836 to 6.0949 | 34.0% / 34.3% |
| `OfficeIMO_WriteStream` | 9.0419 to 6.0866 | 9.1823 to 6.0946 | 32.7% / 33.6% |

Both paths allocate about 6.8 MB less per complete write. A separate four-shape
comparison retains flat text-only results, 12–14% quoted-row gains and 40–44%
large quoted-row gains. A simpler object-value routing trial lost 15–16% and was
removed. I retain repeatable smaller gains alongside the 20% research target.

The opt-in comparison is reproducible with the existing runner.

```sh
dotnet run --project Sources/OfficeIMO.CSV.Benchmarks.Modern -c Release -f net10.0 -- --filter '*CsvGeneratedModernTypedBenchmarks*' --inProcess --warmupCount 12 --iterationCount 12 --invocationCount 16 --unrollFactor 1 --outliers DontRemove
```

The library compiles for all four targets. The final .NET 10 suites pass 8,120
Excel cases with five existing skips and 983 CSV cases. The .NET 8 CSV suite
passes 974 cases, and CSV tests compile for net472. The NativeAOT program also
executes a metadata-preserved `WriteObject` call. Its new regression reproduced
a baseline failure when property metadata tokens were unavailable. Property
ordering now reuses the existing exception-safe helper. Reflection compatibility
calls retain their explicit metadata-preservation requirement.

## XLSX metadata and namespace validation on 7 November 2026

The UTF-8 reader reuses complete indexed body validation when an unprefixed
`sheetData` subtree accompanies prefixed worksheet metadata. The same
`XmlReader` and namespace validator check the original enclosing markup.
Prefix-bearing body attributes and richer namespace contexts retain the full
traversal. XML errors retry the original input to preserve line and column
information. The optimization applies to .NET 8 and later.

The shared canonical helper also defers whitespace-sensitive namespace URIs and
noncanonical `xml:space` values to the authoritative reader. This rejects
duplicate expanded attribute names after XML whitespace normalization and
invalid reserved attribute values before a row becomes observable.

I compared the merged `3dd47927ac` source with this change using fixed
Windows-produced workbooks containing 50,000 four-column records. Each raw
read materializes every field, and each typed read maps and observes every
record. Setup independently validates all intended values and headers. The
M4 host uses .NET 10.0.14, normal priority, twelve warmups, twelve measurements,
sixteen invocations, retained outliers and ABBA ordering.

| Worksheet shape and operation | Baseline ms | Candidate ms | Reduction |
| --- | ---: | ---: | ---: |
| Plain raw read | 23.2295 | 5.8486 | 74.8% |
| Escaped raw read | 29.8088 | 9.2170 | 69.1% |
| Plain typed read | 24.6216 | 7.2551 | 70.5% |
| Escaped typed read | 31.5563 | 11.0064 | 65.1% |

The final comparison retains all six methods and unchanged participants across
48 cases and 576 samples. Earlier reverse-order confirmation improves all four
OfficeIMO lanes. An initial plain-read launch took 12.265 ms and remains in the
retained evidence. Allocation falls by about 32 KB for plain data and 29 KB for
escaped data per complete read. These reductions apply to the affected XML
shape. Windows qualification is separate.

The authentic 65,535-row, fourteen-column sales workbook uses prefixed row
attributes and keeps full XML traversal. A monotonic tracking guard avoids
repeated attribute-state writes. Its focused reversed comparison improves
4.35%, with a 0.56% movement in the unchanged control. The final corrected-source
comparison moves 48.5473 to 45.5231 ms, while its control improves 2.22%.
Baseline launch variation and the earlier 7.3% and 2.2% losses before the guard
remain in the evidence.

The single reader-boundary theory covers fourteen valid and rejection cases,
including strict namespaces, prefixed body attributes, malformed enclosing and
body XML, normalized namespace aliases and reserved XML values. Its suffix
case independently checks original BCL line and column information. The two
canonical namespace regressions fail on the old code and pass after correction,
with both valid companions preserved. Final .NET 10 suites pass 8,134 Excel cases
with five existing skips and 983 CSV cases. The same fourteen boundary cases
pass on .NET 8 and compile for net472. All four library targets compile, and the
NativeAOT program publishes and executes.

### Invariant numeric CSV reads

I measured the normal SDK builds in both launch orders with the same 50,000-row,
10-column mixed CSV input. Typed parsing improves from 12.9584 ms to 9.4662 ms
in ABBA and from 12.8281 ms to 9.4108 ms in BAAB, reductions of 26.95% and
26.64%. Each order retains all nine read, typed-parse and complete-write methods,
12 warmups, 12 measured samples, 16 invocations, normal priority and outliers.
Allocations are unchanged. Raw reads and writes remain mixed across the two
orders, and Windows qualification remains open.

The direct UTF-8 getters try integer styles for invariant byte, Int16, Int32 and
Int64 values. Decimal parsing uses a bounded fixed-point fast path. Other
cultures, broader numeric formats, exponents and precision-sensitive values
retain the existing parser. The reader-boundary regression compares complete
decimal bits, including midpoint rounding and signed-zero scale. The matched
benchmarks validate every value and complete output before timing.

### Typed CSV row staging

I retain normal typed rows in the existing row buffer and collect fallback
metadata after a large field exceeds that buffer. The escaped prefix and the
remaining fields are delivered after every getter and formatter completes.
The existing writer theory covers large first, middle and last fields, nullable
values and recovery after a late getter throws, on both output transports.

The reversed matched 50,000-row comparison records complete writes of
6.1209 ms to 5.8977 ms and stream writes of 5.9818 ms to 5.8236 ms, reductions of
3.65% and 2.65%, with both pairs improving. Quoted-field gains repeat in both
orders. The wider text, large-quoted and French shapes are mixed, and the first
mixed-row cohort includes compiler activity and peer slowdowns. Native caller
CPU checks of the French case improve by 2.60% and 1.65%. Those diagnostic CPU
measurements remain separate from the matched wall-time comparisons.

### CSV row source dispatch

I cache the reader's asynchronous row source capability beside its existing
UTF-8 and text source references. The row source is fixed at construction.
Per-read cancellation, state validation and dynamic static-column checks cover
synchronous, asynchronous and record-batch reads.

The matched 50,000-row raw-read comparison records 5.9630 ms to 5.8003 ms in
ABBA and 5.6068 ms to 5.5357 ms in BAAB, reductions of 2.73% and 1.27%, with
both pairs improving in each order. The reversed run includes all nine modern
comparison methods. Native caller CPU improves by 1.04% in both pairs. The
reader gains one private reference, adding eight bytes per reader in this
64-bit cohort. Typed-read and write controls remain mixed. This general .NET 8+
change applies across supported modern runtimes.

### Synchronous Excel table rows

Synchronous and asynchronous table sources share row callbacks, row limits and
validation. I enumerate synchronous sources directly after table setup, with
cancellation checks before and after each advance and ordinary enumerator
disposal. The common callback handles row completion and release.

The reversed 50,000-row typed XLSB comparison records 7.0930 ms to 6.9800 ms,
a 1.59% reduction with both pairs improving. The first order records 5.38%,
with larger launch variation. XLS and XLSX are smaller and mixed across the
matched cohorts. Native caller CPU improves by 1.07% for XLS and 0.96% for
XLSX, while XLSB caller CPU is flat and its diagnostic wall time is mixed.
I retain those controls and losses alongside the smaller gain.

### Native XLS word stores

I use the existing BCL little-endian primitives for native BIFF 16-bit and
32-bit record stores on .NET 8 and later. The legacy targets use their
byte-ordered record helpers. The two paths serialize the same unsigned values.

Matched 50,000-row typed XLS writes improve by 3.42% in ABBA and 3.68% in BAAB,
with both pairs improving in each order. Buffered XLS records 1.32% and 1.02%,
with a mixed pair in reversal. Other formats and peer controls are mixed.
Those local comparisons retain 12 warmups, 12 measured samples, 16 invocations,
normal priority, every outlier and complete independent output validation.

The combined writer candidate records typed XLS writes of 9.9870 ms to
9.6303 ms in its first order, a 3.57% reduction. Its combined XLSB result is
flat, while XLSX includes a 3.85% loss. Reversal has large variation in both
OfficeIMO and the peer writers. I retain those complete cohorts alongside the
isolated comparisons and qualify the small gains by their measured workload.
Overall portable leadership and the wider 20% research target remain open.

A serialized confirmation records a 1.51% combined typed XLS gain, a flat XLSB
result and a 2.97% XLSX loss, with the peer XLSX control 2.21% slower. An exact
XLSX-method check with 200 completed warmups and 200 native measurements per
launch records caller CPU 0.96% faster, process CPU 1.15% faster and wall time
0.84% faster, with both pairs improving. I retain the wall-time and CPU cohorts
separately and report the wider XLSX result as mixed.

After integrating current master, a fresh nine-method comparison records typed
XLS at 9.8963 ms to 9.5382 ms, a 3.62% reduction with both pairs improving.
Typed XLSB moves from 7.2287 ms to 7.0020 ms, while its peer moves from
5.5525 ms to 5.4067 ms. Modern CSV raw reads move from 5.6927 ms to 5.5542 ms,
with mixed pairs and peer movement. The large pooled XLSX reduction includes a
first baseline launch of 18.9449 ms. Its other three launches range from
10.2794 ms to 10.3961 ms. I retain that launch and keep the wider XLSX
assessment mixed. These results continue the same complete-output validation,
12 warmups, 12 measured samples and 16 invocations.

### Qualified prefixed XLSX indexes

I reuse the dense index for consistently prefixed rows and cells. Compact
bodies retain complete UTF-8, XML character and structural proof, while
`XmlReader` validates their enclosing namespaces and document structure.
Mixed qualification, local namespace bindings and richer XML retain complete
XML traversal. Diagnostics resolve implicit row coordinates before reporting
missing styles or shared strings.

The reader-boundary cases include strict namespaces, rebound values, duplicate
attributes, malformed suffixes, mixed cell tags and valid mixed qualification.
The same 568 reader cases pass before and after; NativeAOT checks the large
input and rejection paths. The two malformed mixed-prefix cases were caught
and corrected before retaining the measured implementation.

On the same Apple M4, a matched 50,000-row comparison with fixed Core,
harness, peer libraries and physical inputs records prefixed plain reads at
57.8006 ms to 13.4411 ms and escaped reads at 40.7108 ms to
23.0561 ms. Both adjacent pairs improve. Allocation falls by about 28–30 KB
per complete read. This comparison uses `8fb4eb743bec` as its reader baseline
and the qualified compact-prefix proof change from `d5c30a5e4fdf`, with the
same Core from `d21ee0216bf2` in both variants. Each shape retains four engines,
12 warmups, 12 actual 250 ms samples, normal priority and all outliers.

The ordinary-workbook control is inconclusive. Its ABBA means are
6.7930 ms to 8.9097 ms for plain text and 8.8354 ms to 9.2048 ms
for escaped text. One plain after launch takes 11.9872 ms, versus 5.8321 ms
in the other after launch. A bounded reversed confirmation with the same
reader and unchanged default comparison control records
15.1424 ms to 13.9346 ms and 18.2394 ms to 14.7146 ms, with both pairs improving.
I retain all 80 executions and 960 samples, including those losses and the
recorded background compiler activity. The differing launch results do not
establish a repeatable ordinary-read improvement or regression.

The earlier authentic 65,535-row, fourteen-column comparison remains
inconclusive because unchanged controls vary sharply. I keep the targeted
prefix improvement and the smaller qualified gains; neither these measurements
nor the 20% research target establishes portable leadership.

The existing generated-reader comparison accepts fixed input fixtures through
`OFFICEIMO_EXCEL_GENERATED_INPUT`. The cohorts use the same generated four-column
files with consistently prefixed worksheet elements, then the ordinary files.
The maintained comparison setup validates every field, type, header, order and
EOF; timed calls retain the complete count and checksum checks. The benchmark
filter is `*ExcelReaderGeneratedBenchmarks.*Read*Xlsx,*`, with
`--inProcess --warmupCount 12 --iterationCount 12 --iterationTime 250
--unrollFactor 1 --outliers DontRemove`. Only the reader assembly changes
between the pinned variants.

The current profile places the remaining costs in index construction, qualified
tag matching and inflation. Existing row-layout and tag-cache trials have not
shown a repeatable gain. I stop this iteration with the qualified prefix change;
another trial needs new profile evidence or a relevant source change. Windows
qualification remains separate. Final .NET 10 checks pass 8,400 Excel tests with
five existing skips and all 1,002 CSV tests; .NET 8 passes 568 reader cases, all
four library targets compile and NativeAOT executes the validation cases.
