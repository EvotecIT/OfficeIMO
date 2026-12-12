# This checkout against a published release

This opt-in .NET 10 console project runs the same workloads against the
engines in this checkout and against a published OfficeIMO release from NuGet,
so a release can be checked for regressions on the hot paths of every engine.
It stays outside the normal solution and CI.

The project builds twice from the same sources. The default build references
the projects; `-p:OfficeIMOReleaseVersion=<version>` references the packages
instead and defines `OFFICEIMO_RELEASE`, which selects the release-side call
wherever the public API changed between the two versions.

```powershell
dotnet build Sources/Benchmarks/ReleaseComparison -c Release -o <out>/current
dotnet build Sources/Benchmarks/ReleaseComparison -c Release -o <out>/release -p:OfficeIMOReleaseVersion=3.6.2
```

Build the release side from a separate copy of the folder, or one after the
other, because both builds restore into the same `obj` folder.

Both sides must read the same input files. Write them once with the current
build, point both builds at them, then check that both builds do the same work
before measuring:

```powershell
$env:OFFICEIMO_RELEASE_FIXTURES = '<out>/fixtures'
dotnet <out>/current/OfficeIMO.ReleaseComparison.Benchmarks.dll prepare
dotnet <out>/current/OfficeIMO.ReleaseComparison.Benchmarks.dll validate > current.txt
dotnet <out>/release/OfficeIMO.ReleaseComparison.Benchmarks.dll validate > release.txt
```

`validate` runs every workload once and prints what its output reads back as:
paragraph, table and image counts, text checksums, replacement counts and
extracted words. A lane is comparable only when its two lines match. Pass lane
name prefixes (`Word.`, `Excel.Write100k`) to run fewer lanes.

Any other arguments go to BenchmarkDotNet. The benchmarks run in process, so a
copied build output is enough on the measuring machine:

```powershell
dotnet OfficeIMO.ReleaseComparison.Benchmarks.dll --filter '*.WordBenchmarks.*'
```

| Class | Lanes |
|---|---|
| `WordBenchmarks` | Create a 200-paragraph report with tables and images, 100 tables, 50 images; open and read all; open, edit and save; find and replace; template fill; mail merge |
| `WordLargeBenchmarks` | Create and read about 1,000 pages (25,000 paragraphs, 100 tables) |
| `ConversionBenchmarks` | Word to PDF, Word to and from Markdown and HTML, HTML to Markdown, Markdown to HTML |
| `ConversionLargeBenchmarks` | Excel to PDF (10,000 rows, about 220 pages), Word to PDF at about 1,500 pages |
| `ExcelBenchmarks` | Write, read, and open-edit-save at 100,000 rows of eight typed columns |
| `PowerPointBenchmarks` | Create a 50-slide deck with text, tables and pictures; read all; open, edit and save; replace text |
| `PowerPointLargeBenchmarks` | Create and read 500 slides |
| `PdfBenchmarks` | Generate 50 sections of headings, paragraphs and tables; extract text, Markdown and tables; merge two and five copies |
| `PdfLargeBenchmarks` | Generate and extract text from about 430 pages |
| `ReaderBenchmarks` | OfficeIMO.Reader text from Word, Excel (10,000 rows), PowerPoint and PDF |
| `CsvBenchmarks` | Parse and write 100,000 rows |

The regular classes use BenchmarkDotNet's default job; the large classes run one
invocation per iteration and stop at 30 measured iterations. For peak memory, run
one lane in a fresh process, for example under `/usr/bin/time -l` on macOS:
`dotnet OfficeIMO.ReleaseComparison.Benchmarks.dll loop ExcelBenchmarks.Write100k 3`.

Merging is one call on both sides: `PdfDocument.Merge` in 3.6.2 and
`Append(IEnumerable<PdfDocument>)` in 4.0.

## PSWriteOffice workflows

`PSWriteOffice.Workflows.ps1` times cmdlet workflows that exist in both versions:
Excel export and import, CSV export and import, a Word report and paragraph read,
a PowerPoint deck and a Markdown report. Run each lane in its own `pwsh` process
(`-Lane`) for each module, against the same fixtures: a lane's cost depends on
what earlier lanes in the same process left on the heap and in caches. The checkout's module loads its build
output from `PowerShell/PSWriteOffice/Sources/PSWriteOffice/bin`, so build that
project first. It targets .NET 10, so it needs PowerShell 7.6 or later. Set
`PSWRITEOFFICE_DEVELOPMENT_CONFIGURATION` to `Release` so the module loads the
Release build even when a Debug build exists.

```powershell
dotnet build PowerShell/PSWriteOffice/Sources/PSWriteOffice -c Release -f net10.0
$env:PSWRITEOFFICE_DEVELOPMENT_CONFIGURATION = 'Release'
pwsh -NoProfile -File Sources/Benchmarks/ReleaseComparison/PSWriteOffice.Workflows.ps1 -Module <PSWriteOffice.psd1> -Fixtures <out>/fixtures -Validate
pwsh -NoProfile -File Sources/Benchmarks/ReleaseComparison/PSWriteOffice.Workflows.ps1 -Module <PSWriteOffice.psd1> -Fixtures <out>/fixtures -Lane WordReport -OutputJson <file>
```

Against 3.6.2, Word Compare is not like-for-like: the 3.6.2 comparer marks
none of the 20 changed paragraphs in the revised fixture, so `validate` shows
no tracked changes on that side. It isn't a benchmark for that reason; `validate`
and `loop WordBenchmarks.Compare <count>` still run it.
