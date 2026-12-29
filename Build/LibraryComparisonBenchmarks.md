# Library comparison evidence

OfficeIMO measures its libraries against other .NET libraries with one runner,
records the results in one evidence catalog, and shows them on the website and
in the README result blocks from that catalog only. The catalog follows the
[PowerForge benchmark standard](https://github.com/EvotecIT/PSPublishModule/blob/main/Docs/PowerForge.BenchmarkStandard.md)
(catalog schema 5).

| File | Role |
| --- | --- |
| `Build/Benchmarks/Comparisons/<area>/<id>.json` | One comparison: what the runner measures, what visitors of the website read, and why it isn't published when it can't be. |
| `Build/Benchmarks/Libraries/<id>.json` | One compared library: packages and pinned versions, licence, restriction class, what it is and its project page. |
| `Build/Benchmarks/Runs/<lane>.json` | The catalog entry of one recorded lane and the history of the runs it replaced. The scripts write it. |
| `Website/data/benchmark_areas.json` | The areas, and the tasks and reasons the comparison files can use. |
| `Build/Build-BenchmarkData.ps1` | Checks these files and builds the combined ones. |
| `Build/Run-LibraryComparisonBenchmarks.ps1` | Runs workloads and records each comparison in a catalog as soon as it is measured. |
| `Build/Merge-LibraryComparisonBenchmarks.ps1` | Merges catalogs from several machines into the website catalog. |
| `Website/static/data/benchmarks/evidence/` | The results themselves. A catalog names each one by its SHA-256, so never edit them. |

## Add or change a comparison

Add or edit one file per comparison and library, so two changes only meet when
they touch the same one. The file name of a comparison is its id. Links and
results use it, so never rename it. The two schemas beside the folders describe
every field, and editors read them through `$schema`.

`./Build/Build-BenchmarkData.ps1 -Check` checks everything: fields, duplicate ids
and workloads, unknown libraries, areas and tasks, and the words a published
comparison needs. Without `-Check` it also builds three files that Git ignores:

- `Build/benchmark-declarations.json`, which PowerForge checks results against;
- `Website/static/data/benchmarks/evidence/index.json`, the website catalog;
- `Website/data/benchmark_wording.json`, the words of the benchmark pages.

The website build, the runner, the merge and the README update build them
themselves, so a fresh checkout needs no extra step.

`expectedCases` lists blocks of methods and parameter values. A block means every
method with every combination of its values; use several blocks when some
combinations don't exist.

## Declarations

Each comparison declares:

- its libraries, with OfficeIMO as the subject;
- its cases and axes, taken from the workload's expected cases. A method name
  starts with its library (`MagickNETEncode` is Magick.NET's `Encode` case;
  `Sylvan` is Sylvan's default case). Methods that do not follow that pattern
  are listed under `methods` in the comparison's file. A method that names no
  declared library fails, so no result is ever attributed by guessing;
- its frameworks: only those on which every library runs its declared version
  with the same cases;
- its eligibility. Workloads not meant as public comparisons, and comparisons
  of OfficeIMO alone, are recorded but never published.

Library ids are the library names readers see, such as `ClosedXML` or
`Open XML SDK`. When a policy library lists several packages or versions,
its `declare` entry names the package and pinned version the comparisons
measure.

## Licences

Every library has a restriction class in its file:

| Class | Runs | Published |
| --- | --- | --- |
| `open` | Yes | Yes |
| `publish-restricted` | Locally, after `-IncludeLibrary <id>` | No |
| `acceptance-required` | Locally, after `-AcceptLibraryLicense <id>` and the library's own setting, such as `EPPlusLicense` | No |
| `excluded` | Never | Never |

NPOI, the Recursive AI One libraries, EPPlus 4.5.3.3 (LGPL) and QuestPDF
2026.5.0 are open. Later QuestPDF releases are publish-restricted. DocX and
EPPlus 8 need an explicit licence acceptance and are never published. The
runner never accepts a licence for you, and enabling any restricted library
keeps the whole run local, so `-Publish` rejects it. A published comparison
leaves out restricted libraries' cells and publishes the rest; the website shows
them as "not published (licence)". `-ExcludeLibrary <id>` skips comparisons that
need that library.

## Profiles and publishing

`-Profile` selects how much each workload measures:

| Profile | BenchmarkDotNet job | Published |
| --- | --- | --- |
| `diagnostic` | One dry pass | Never |
| `standard` | 1 launch, 5 warmups, 15 measured iterations, outliers kept | When the run meets the publish policy |
| `full` | The workload's own job | When the run meets the publish policy |

The catalog carries the standard publish policy: at least 3 warmups and 10
measured samples per cell, a 95% confidence interval of the median, passed
output validation, a clean source commit, the operating system, CPU, runtime and
SDK, no machine or user name, and the version and SHA-256 of every compared
package. The runner restores each project first and records the restored
version and hash of every competitor package before measuring. A library that is
part of .NET, such as `System.IO.Compression`, is recorded with the hash of its
assembly in the installed runtime.

Benchmarks record their output validation by appending one JSON object per
library and case (`{ "library": "ClosedXML", "case": "Default", "status": "passed", "detail": "rows=65000" }`)
to the file named by `OFFICEIMO_BENCHMARK_VALIDATION_PATH`, through
`Sources/Benchmarks/BenchmarkOutputValidationLog.cs`. Each record also names the benchmark that wrote it, so the
runner can store the parameter values it covers. Each lane's output is checked
before timing by reading it back and comparing its content with the expected
data; a cell without a passed validation is recorded but not published.

Benchmark methods name their library and case with
`[BenchmarkCategory("library:<id>", "case:<name>")]`, using the declared library
id. The importer takes a row's identity from these categories first, so
`./Build/Test-BenchmarkCategories.ps1` (run by the runner contract test) fails
when a category disagrees with what the declarations derive. A `library:`
category of a restricted library also keeps its cases out of runs that do not
enable it.

Results that drift from the declarations (a case, library or axis value that is
not declared, a declared combination that did not run, or a combination outside
the comparison's declared cells) are recorded unpublished and the runner reports
the drift. When not every library defines every case and axis value, the
generated declaration lists the comparison's cells explicitly. A crashed or failed case is recorded as a failed
cell; the rest of the comparison is still published when it meets the policy.

## Equivalent work

A comparison is published only when every library does the same work and produces equivalent output. When it
does not, the workload keeps `CatalogEligible = $false` and states why in `PublishRestriction`;
`CollectNonPublishedEvidence = $true` still records its runs so a fixed comparison can be republished from
them. Current examples:

- **Allocation.** BenchmarkDotNet's allocation column counts managed allocations only. Suites that compare
  against native engines (SkiaSharp, Magick.NET, QuestPDF's Skia backend) or a separate process (Chromium)
  record no allocation column, because those engines would appear to allocate almost nothing. Their earlier
  runs carried that column, so the comparisons stay unpublished until every platform has a run without it.
- **Output size.** Encoders must produce comparable output. Lossless WebP encoding is recorded separately
  from decoding and not published while OfficeIMO's output is many times larger than the other encoders'.
- **Timed checks.** Post-save checks run once in setup with an independent reader, never inside the timed
  operation with each library's own reader, since those readers do different amounts of work. When a
  comparison measures something else, it gets a new id. When only some of its cases do other work, those cases get
  a new name and the comparison keeps its id and links. The merge then withdraws or replaces the earlier runs, and the
  history keeps their date, libraries and hash without their times, so they are not read as the same measurement.

## First run

- Use PowerShell 7.6 or later, Git, and the repository's .NET 10 SDK, which
  also builds the pinned PowerForge module. The runner reads
  `Build/benchmark-powerforge.json`, caches the PowerForge source under
  `EVOTEC_SCRATCH_ROOT` when it is set (otherwise local application data),
  builds the module and imports it. `-PowerForgeRoot` selects an existing clean
  checkout at that exact commit.
- Use a clean OfficeIMO checkout. A dirty tree is rejected for cataloged runs.
- Clear `OFFICEIMO_MARKDOWN_BENCHMARK_CORPUS` before collecting the CommonMark
  matrix, and pass `-PdfCorpusRoot` to include `pdfcorpusread`.
- Keep equivalent engines on the same processor domain. Leave `-AffinityMask 0`
  on macOS. A nonzero mask on Windows or Linux records a separate lane of the
  same comparison with the mask as a lane parameter.

Run these commands from the repository root. Add `-PlanOnly` or `-DryRun` to
inspect the plan without restoring, building or measuring.

| Machine | Publishable collection |
| --- | --- |
| Windows | `pwsh -NoLogo -NoProfile -File ./Build/Run-LibraryComparisonBenchmarks.ps1 -Workload all -Profile standard -Publish -EvidenceRoot ./artifacts/benchmark-bundles/windows` |
| Linux | `pwsh -NoLogo -NoProfile -File ./Build/Run-LibraryComparisonBenchmarks.ps1 -Workload all -Profile standard -Publish -EvidenceRoot ./artifacts/benchmark-bundles/linux` |
| macOS | `pwsh -NoLogo -NoProfile -File ./Build/Run-LibraryComparisonBenchmarks.ps1 -Workload all -Profile standard -Publish -EvidenceRoot ./artifacts/benchmark-bundles/macos` |

Use `-Profile full` for complete BenchmarkDotNet runs. The runner uses the host
platform and `net10.0`. `-Platform` is a planning override only.

## Select a subset

`-Workload` takes workload ids, `all`, and area names such as `word`, `powerpoint` or `excel` (a workload id wins over an area of the same name, as with `csv`):

```powershell
./Build/Run-LibraryComparisonBenchmarks.ps1 -Workload all -Profile full -PlanOnly |
    Select-Object Workload, Area, ComparisonId, Libraries, DeclaredFrameworks, CanRun, BlockedReasons

./Build/Run-LibraryComparisonBenchmarks.ps1 -Workload csv,xlsx,pptxcreate -Profile standard -Publish -EvidenceRoot ./artifacts/benchmark-bundles/subset -DryRun
```

`-MeasurementProfile WarmedV1` is limited to `-Workload pdfhtmlpayload -Profile full`
and records a separate lane (`measurement = warmedv1`) of the same comparison.
Internal QuestPDF experiments use `Build/Run-InternalQuestPdfBenchmarks.ps1`;
their results never enter a shared catalog.

## Merge bundles

Keep collection output under the ignored `artifacts/benchmark-bundles` folder or
outside the checkout. Copy each complete evidence root, including `index.json`
and every result beside it, to the publishing checkout and merge:

```powershell
./Build/Merge-LibraryComparisonBenchmarks.ps1 -SourcePath ./artifacts/benchmark-bundles/windows/index.json,./artifacts/benchmark-bundles/macos/index.json
```

A merge replaces the lanes in the bundles and leaves the others as they are. The
earlier run of a replaced lane stays in the superseded history with its date,
libraries and hash. Result files are content-addressed and compact: each case is
stored once with its samples as arrays, rounded to six significant digits. The
catalog folder holds only the results of current lanes.

PowerForge verifies every incoming result against its hash and evaluates it against
the declarations and the publish policy, so an incoming run must use the declared
package versions. The other lanes keep the versions they ran, and the pages show
those versions, so raising a library does not need new runs on every platform first.

A published lane that the current declarations no longer allow stops the merge. When a
change makes a comparison unpublishable, removes it or changes its cases, run the merge
with `-WithdrawIneligibleLanes`: lanes of an unpublishable comparison, and lanes that ran
cells the declaration no longer lists, stay as unpublished runs, and lanes of a comparison
that is no longer declared are dropped (their files stay in Git history). The merge prints
every withdrawn lane and why. Catalogs from earlier schemas are rejected; record fresh runs
instead.

When a merge or a run stops after it wrote result files but before their run files, the next
build fails and names them. Run the same merge again, or
`./Build/Build-BenchmarkData.ps1 -RecordResults` for a run that recorded directly.

After merging, refresh the CSV and Excel README blocks from the catalog with
`./Build/Benchmarks/Update-BenchmarkReadmes.ps1`.

## Website

`Website/site.json` reads the catalog through PowerForge.Web's `BenchmarkEvidence`
entry, which writes one JSON file per area under `/data/benchmarks/` and hands the
same data to the pages. The pages themselves are templates in this repository:
`/benchmarks/` counts OfficeIMO's results per format, `/benchmarks/<area>/` shows
each published comparison, and `/benchmarks/method/` explains the rules. Area
names and their order come from `Website/data/benchmark_areas.json`.

The words visitors read are under `page` in the comparison's file. When you publish
a comparison for the first time, replace its `why` with:

- `title`, `task` and `work`: what is done, in plain words.
- `values`: words for every parameter value. `"*": "{0} rows"` covers any number;
  an empty text leaves the value out.
- `modes`: cases that do the same work with a setting the other libraries don't
  have. The chart shows them as "not counted".
- `other`: cases that do different work. They appear only in the exact numbers.

A comparison without a published run needs a `title` and a `why`, and a library in
published results needs `about` and `link` in its file.

OfficeIMO counts as faster or slower in a job when that holds against the fastest
other library in more than half of the variants; overlapping 95% confidence
intervals are even. The README blocks state the same count under each table.

`Website/scripts/Test-BenchmarkPage.ps1` checks the built pages
against the catalog and runs the browser checks.
