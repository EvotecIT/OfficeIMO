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
| `ConversionBenchmarks` | Word to PDF, Word to and from Markdown and HTML, Markdown to HTML |
| `ExcelBenchmarks` | Write, read, and open-edit-save at 100,000 rows of eight typed columns |
| `PowerPointBenchmarks` | Create a 50-slide deck with text, tables and pictures; read all; open, edit and save; replace text |
| `PowerPointLargeBenchmarks` | Create and read 500 slides |
| `PdfBenchmarks` | Generate 50 sections of headings, paragraphs and tables; extract text |
| `ReaderBenchmarks` | OfficeIMO.Reader text from Word, Excel (10,000 rows), PowerPoint and PDF |
| `CsvBenchmarks` | Parse and write 100,000 rows |

Against 3.6.2, Word Compare is not like-for-like: the 3.6.2 comparer marks
none of the 20 changed paragraphs in the revised fixture, so `validate` shows
no tracked changes on that side. It isn't a benchmark for that reason; `validate`
and `loop WordBenchmarks.Compare <count>` still run it.
