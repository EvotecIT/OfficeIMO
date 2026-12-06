# OfficeIMO.Reader.Benchmarks

`OfficeIMO.Reader.Benchmarks` provides repeatable performance and allocation evidence for the public Reader surfaces. It is a benchmark-only project and is not packaged with the runtime libraries.

## Coverage

- rich `ReadDocument(...)` extraction across CSV, EPUB, Excel, HTML, JSON, Markdown, PDF, PowerPoint, RTF, Visio, Word, XML, YAML, and ZIP
- bounded content detection for text, signature-based, and ZIP-container formats
- version 5 JSON transport serialization and deserialization
- token-aware hierarchy construction and hierarchy JSON serialization
- Markdown parser, heading/table chunking, and paragraph-only chunking isolation for regression diagnosis
- repeated XML sibling scaling at 128, 1,200, and 10,000 elements
- PowerPoint slide streaming on a generated 1,000-slide deck: whole-deck and first-slide extraction and the Reader text projection, each through the loaded presentation model and through `PowerPointSlideReader` with validated equal output (`PowerPointSlideStreamingBenchmarks`, category `Performance`)
- PowerPoint slide text on the same deck shape at 20 and 200 slides: the text of every DrawingML paragraph in presentation order, read directly through the Open XML SDK and through the internal SDK-free package and pull reader in `OfficeIMO.Core`, with equal output checked in setup (`PowerPointSlideTextBenchmarks`, category `Performance`)

The corpus is generated deterministically during benchmark setup. Document creation is outside measured operations, while every measured read starts from the same immutable byte payload. Hashing is disabled in the extraction lane so format parsing and result projection remain visible; hosts that rely on source hashing should benchmark that option separately for their storage layer.

## Generate extraction evidence

The `evidence` command writes generated DOCX, XLSX, PPTX, PDF, HTML, Markdown, CSV, JSON, XML, YAML, MSG, EPUB, ZIP, and malformed inputs, alongside two frozen PDF fixtures. It checks ordered content, values under named table columns on specific rows, and source locations attached to the matching content. Source-location probes read the JSON round trip, and PDF citation probes resolve the exact matching text to its physical page. The JSON report records each input's SHA-256 and producer.

The frozen PDFs come from the [browser-printed column fixtures](../OfficeIMO.Pdf.Tests/Pdf/Fixtures/Interoperability/BrowserColumns/SOURCE.md) and the [themed table row-band fixtures](../OfficeIMO.Pdf.Tests/Pdf/Fixtures/Interoperability/TableRowBands/SOURCE.md). The browser fixture checks that wrapped paragraphs remain complete and in column order. The themed report checks wrapped risk text and verifies both the amount and blank owner cell on the total row. These cases measure the specified documents and behaviors. A general accuracy comparison requires an independently annotated corpus.

The report lists failed probes alongside runtime and allocation measurements. Read the probe counts before interpreting the timings. Memory growth is measured in an isolated child process for each OfficeIMO case so one input cannot inherit another input's process peak.

```powershell
dotnet run --project Sources/OfficeIMO.Reader.Benchmarks/OfficeIMO.Reader.Benchmarks.csproj -c Release -f net10.0 -- evidence --output artifacts/reader-evidence
```

Optional external Markdown runners can consume the same corpus through a neutral direct-process contract. Configure an executable with `Comparison/external-runner.example.json`; the harness does not invoke a shell, install tools, or add them to the OfficeIMO dependency graph:

```powershell
dotnet run --project Sources/OfficeIMO.Reader.Benchmarks/OfficeIMO.Reader.Benchmarks.csproj -c Release -f net10.0 -- evidence `
  --output artifacts/reader-evidence `
  --runners Sources/OfficeIMO.Reader.Benchmarks/Comparison/external-runner.example.json
```

Replace the `fileName` placeholder with an executable path or command name. The example reads Markdown from standard output; file-producing tools can instead set `outputMode` to `file` and include `{output}` in their argument list. Missing or non-executable runners are reported as evidence gaps. Each runner receives an independent report section because external process duration and peak working set are not comparable to OfficeIMO managed allocation. Output bytes describe normalized extracted Markdown, not a round trip back to the source format. Generated corpus files, extracted Markdown, and machine-specific reports belong under `artifacts/` and should not be committed. Use the BenchmarkDotNet lanes below for release performance claims.

## Run

Run the complete short benchmark suite from the repository root:

```powershell
dotnet run --project Sources/OfficeIMO.Reader.Benchmarks/OfficeIMO.Reader.Benchmarks.csproj -c Release -f net10.0
```

Run one lane or format:

```powershell
dotnet run --project Sources/OfficeIMO.Reader.Benchmarks/OfficeIMO.Reader.Benchmarks.csproj -c Release -f net10.0 -- --filter *ReaderDetectionBenchmarks*
dotnet run --project Sources/OfficeIMO.Reader.Benchmarks/OfficeIMO.Reader.Benchmarks.csproj -c Release -f net10.0 -- --filter *ReaderHierarchicalChunkingBenchmarks*
dotnet run --project Sources/OfficeIMO.Reader.Benchmarks/OfficeIMO.Reader.Benchmarks.csproj -c Release -f net10.0 -- --filter "*ReaderDocumentBenchmarks*Pdf*"
```

Use the in-process dry job only to smoke-test benchmark discovery and corpus validity. Its timings are not release evidence:

```powershell
dotnet run --project Sources/OfficeIMO.Reader.Benchmarks/OfficeIMO.Reader.Benchmarks.csproj -c Release -f net10.0 -- --job Dry
```

BenchmarkDotNet does not report peak memory. For the PowerPoint streaming lanes, `-- powerpoint-streaming-memory [slides]` runs each lane in its own process and prints the largest sampled managed heap growth and the process peak working set. The managed samples come from `GC.GetTotalMemory(false)`, so they include garbage not yet collected rather than only live objects; each process sets a 2 MiB generation-0 budget, which is a minimum and keeps collections frequent but does not cap the heap:

```powershell
dotnet run --project Sources/OfficeIMO.Reader.Benchmarks/OfficeIMO.Reader.Benchmarks.csproj -c Release -f net10.0 -- powerpoint-streaming-memory 1000
```

BenchmarkDotNet writes detailed Markdown, CSV, and JSON results beneath `BenchmarkDotNet.Artifacts`. Keep large or machine-specific runs out of the repository; publish only a concise environment-qualified summary when a release decision needs a durable baseline.
