# OfficeIMO.Markdown.Benchmarks

`OfficeIMO.Markdown.Benchmarks` contains benchmark and comparison workloads for the Markdown builder, reader, renderer, and related conversion paths. It is not a NuGet-facing runtime package.

This opt-in project is intentionally outside `OfficeIMO.slnx`. Markdig 1.8.0,
ReverseMarkdown, Meziantou.Framework.Markdown 2.1.3 and
Meziantou.Framework.HtmlToMarkdown 2.0.41 are comparison-only dependencies and do
not enter normal solution restore, build, or runtime packages.

## Use

Run benchmarks from the repository root with the repo's normal .NET SDK:

```powershell
dotnet run --project Sources/OfficeIMO.Markdown.Benchmarks/OfficeIMO.Markdown.Benchmarks.csproj -c Release -f net10.0
```

On Windows the project also targets `net472`, the runtime Windows PowerShell 5.1 hosts the engines in, and builds it as a 64-bit process. Run it with `-f net472` and `--inProcess`. The `--parse-evidence` runner is available on .NET only.

Run a narrower benchmark by class when you only need one lane:

```powershell
dotnet run --project Sources/OfficeIMO.Markdown.Benchmarks/OfficeIMO.Markdown.Benchmarks.csproj -c Release -f net10.0 -- --filter *MarkdownTransformBenchmarks*
dotnet run --project Sources/OfficeIMO.Markdown.Benchmarks/OfficeIMO.Markdown.Benchmarks.csproj -c Release -f net10.0 -- --filter *HtmlToMarkdownBenchmarks*
dotnet run --project Sources/OfficeIMO.Markdown.Benchmarks/OfficeIMO.Markdown.Benchmarks.csproj -c Release -f net10.0 -- --filter *HtmlToMarkdownOfficeProfileBenchmarks*
```

Select one Markdown corpus without changing the benchmark source by setting
`OFFICEIMO_MARKDOWN_BENCHMARK_CORPUS` for that process:

```powershell
$env:OFFICEIMO_MARKDOWN_BENCHMARK_CORPUS = 'LongNestedList'
dotnet run --project Sources/OfficeIMO.Markdown.Benchmarks/OfficeIMO.Markdown.Benchmarks.csproj -c Release -f net10.0 -- --filter *MarkdownParseBenchmarks.*_ParseSemantic*_CommonMark
Remove-Item Env:OFFICEIMO_MARKDOWN_BENCHMARK_CORPUS
```

For a quick harness smoke without publication-grade timing, use BenchmarkDotNet's dry job:

```powershell
dotnet run --project Sources/OfficeIMO.Markdown.Benchmarks/OfficeIMO.Markdown.Benchmarks.csproj -c Release -f net10.0 -- --filter *HtmlToMarkdownBenchmarks* --job Dry --noOverwrite
```

## Corpus

The benchmark corpus is intentionally stable and reviewable in source. It covers README-style docs, chat/transcript documents, single-section README and transcript documents (`SmallReadme`, `SmallTranscript`) where fixed per-document cost dominates, technical docs, mixed AST-heavy content, long nested lists, large pipe tables, and normalization-heavy transcript artifacts.

Benchmark classes currently cover:

- semantic parse cost across OfficeIMO and the configured comparison implementation
- syntax-tree parse cost
- HTML render cost across the configured implementations
- document normalization transform cost, including syntax-tree diagnostics
- comparable HTML-to-Markdown default conversion cost for OfficeIMO and the current ReverseMarkdown benchmark-only baseline
- OfficeIMO-specific HTML-to-Markdown profile costs in a separate, non-competitive benchmark class

The competitive CommonMark parse lane measures `MarkdownDocument.Parse` with `CaptureSyntaxTree = false`, which builds OfficeIMO's typed semantic document without source spans, trivia, or a syntax tree. Markdig builds its normal document tree. This is an equivalent rendered-output comparison, not a claim that the two libraries retain identical source metadata. The same class reports OfficeIMO's `Parse` with source information kept (the source-backed and default lanes) and the cost of reading its `ParseInfo` syntax snapshot (the syntax-tree lanes) separately. For documents without front matter, generic attributes or abbreviation definitions, and options without document transforms or external parser extensions, `Parse` captures source information from the text the first time something reads it, so the syntax-tree lanes include both the parse and that capture; other documents capture it while parsing. The HTML class labels each OfficeIMO lane with the parse it includes: the baseline, default and portable lanes use `MarkdownDocument.Parse` with its default, which keeps source information available, and the semantic lane sets `CaptureSyntaxTree = false`, as the built-in conversion routes do when nothing can read source information.

The CommonMark parse and HTML comparison classes run an untimed setup preflight for every corpus. Both compared paths render without automatic heading identifiers or an outer body wrapper, matching CommonMark's heading and fragment output rather than hiding different work during validation. The preflight parses with both OfficeIMO and Markdig, renders both results, normalizes line endings, equivalent break-tag spelling, and HTML-collapsible whitespace while preserving preformatted blocks, and rejects the benchmark case unless the remaining HTML is identical.

The competitive HTML-to-Markdown class likewise checks every included corpus before timing. It renders both generated Markdown results through the same pipeline and requires identical normalized semantic HTML. Both timed methods accept the same raw HTML and include parsing; OfficeIMO does not reuse a document parsed during setup while ReverseMarkdown parses inside its measured call. Nested-list and feature-rich inputs remain in the OfficeIMO-only prepared-document profile class because those paths produce structurally different output and would make cross-library ratios misleading. Timings therefore begin only after compared implementations have proven the same observable output for that input.

### Repository documents

`MarkdownRepositoryDocumentBenchmarks` reads the repository README and the PDF guide with the GitHub profile and writes them as HTML, beside Markdig with the matching extensions. The lane that includes HTML keeps source information available, as `MarkdownDocument.Parse` does by default.

Medians of three rounds, with the two OfficeIMO builds alternating (six runs each, and twelve for Markdig), on an Apple M4 and .NET 10 (December 2026):

| Document | Before | Now | Markdig 1.8.0 |
| --- | ---: | ---: | ---: |
| `README.md` | 107 µs | 78 µs | 81 µs |
| `Docs/officeimo.pdf-guide.md` | 1.00 ms | 0.77 ms | 0.85 ms |

Markdig's time for the guide varied between 0.74 and 0.89 ms over all runs, so read the two as level. The numbers describe these two documents on one machine; run the class to compare others:

```powershell
dotnet run --project Sources/OfficeIMO.Markdown.Benchmarks/OfficeIMO.Markdown.Benchmarks.csproj -c Release -f net10.0 -- --filter *RepositoryDocument*ToHtml --inProcess
```

Run the same preflight without collecting timings:

```powershell
dotnet run --project Sources/OfficeIMO.Markdown.Benchmarks/OfficeIMO.Markdown.Benchmarks.csproj -c Release -f net10.0 -- --validate-equivalence
```

For bounded repeat evidence outside BenchmarkDotNet, run the semantic,
source-backed, explicit-syntax-tree, and Markdig parse lanes in fresh child
processes:

```powershell
dotnet run --project Sources/OfficeIMO.Markdown.Benchmarks/OfficeIMO.Markdown.Benchmarks.csproj -c Release -f net10.0 -- --parse-evidence --repeat 3 --json .artifacts/markdown-parse-evidence.json
```

Use `--corpus RichAst` to select one corpus. The runner automatically chooses
a bounded document count from input size; `--documents 32` overrides it. Every
probe validates equivalent normalized CommonMark HTML and records elapsed time,
current-thread allocation, retained managed heap, sampled managed-heap peak,
process peak working set, input bytes, semantic HTML bytes, and a semantic-output
fingerprint. Reported competitive ratios use the equivalent OfficeIMO semantic
and Markdig lanes; source-backed and explicit-syntax-tree measurements expose
the incremental source/trivia/syntax ownership cost. Elapsed and allocation
ratios use per-corpus medians. Retained and peak values measure in-memory
parsing; semantic HTML bytes are validation evidence, not a file-creation size
measurement.

The benchmark classes do not hard-code a runtime job. The selected target
framework controls the runtime, while `--job Dry` and `--job Short` select the
requested execution policy without also running an implicit full job.

Run the equivalent comparison lanes through the repository's shared evidence
runner when provenance and normalized JSON/CSV/Markdown output are needed:

```powershell
.\Build\Run-LibraryComparisonBenchmarks.ps1 -Workload markdownparse -Profile full -Framework net10.0
.\Build\Run-LibraryComparisonBenchmarks.ps1 -Workload markdownhtml -Profile full -Framework net10.0
.\Build\Run-LibraryComparisonBenchmarks.ps1 -Workload htmltomarkdown -Profile full -Framework net10.0
```

## Interpretation

Use benchmark results together with correctness tests and representative document fixtures. Timing alone does not establish syntax coverage, output fidelity, or safe handling of untrusted input.
