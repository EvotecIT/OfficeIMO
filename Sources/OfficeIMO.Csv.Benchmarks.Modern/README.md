# Current CSV comparisons

I use this opt-in runner for CsvHelper 34.0.0, FourLambda.Csv 1.1.0 and
Meziantou.Framework.Csv 6.0.5 alongside OfficeIMO.Csv and Sep 0.19.0. CsvHelper 34 replaces the configuration and parser APIs used by
the existing comparison project. Keeping the runners separate preserves that
project's CsvHelper 33.1.0, wide-field, delimiter and writer comparisons. This
project stays outside the normal solution and does not ship with either library.
FourLambda's MPL-2.0 dependency is confined to this opt-in executable.

The 65K comparison opens the same hash-pinned sales CSV and returns owned strings
for every field. Each operation checks the fixed row/cell counts, decoded
character count and ordered checksum. Setup also validates every participant.
All use default string ownership and read the column count once per row.
`MarkPflug65KInternedCsvBenchmarks.OfficeIMO_InternStrings` sets `InternStrings=true`
and measures per-read string reuse while returning the same complete observation.
It is a separate option measurement, not the default reader, and runs in its own
process so the comparison never executes it before the default reader is measured.
None of these lanes measures borrowed spans. File data is warmed by setup, so this is not cold-disk I/O.
`--validate` checks the sales readers, generated owned-string readers, typed reads
and complete typed writes once, without collecting timings.

```sh
dotnet run -c Release -f net10.0 --project ./Sources/OfficeIMO.Csv.Benchmarks.Modern -- --filter "*MarkPflug65KModernCsvBenchmarks*" --inProcess --warmupCount 8 --iterationCount 12 --invocationCount 8 --unrollFactor 1 --outliers DontRemove
```

Meziantou.Framework.Csv reads UTF-8 bytes and text through separate readers. Its
lanes take the bytes, like Sep and FourLambda, and leave its string pool off, which
is its default; `Meziantou_PoolStrings` measures the pool on its own.

`CsvWriteModernBenchmarks` adds Meziantou.Framework.Csv to the complete writes of
objects, a `DataTable` and a data reader. The library has no table or data-reader
writer, so those lanes write each value through its row writer with the type's own
overload. Output is validated like every other lane.

## Generated input

`CsvGeneratedModernReadBenchmarks` compares OfficeIMO, CsvHelper 34, Sep and
FourLambda on the same 50,000 mixed rows and ten columns used by the existing
[generated comparison](../OfficeIMO.Csv.Benchmarks/README.md#generated-excelreader-comparison).
Both projects use the shared record generator, header order and input serializer.
Each reader starts with identical UTF-8 bytes and returns an owned string for
every field. Setup prints the input SHA-256 and checks every decoded field,
header and row position against independently formatted expected values. Each
timed call verifies the row count and accumulated field lengths.

These methods use in-memory UTF-8 streams. OfficeIMO uses its default reader;
CsvHelper uses invariant culture, Sep uses comma separation with unescaping,
and FourLambda enables headers. The generated comparison in the original
project keeps its CsvHelper 33.1.0 API and additional read, parse and write lanes.
The shared OfficeIMO and Sep participants help compare the separate cohorts;
I keep their results separate rather than combining timings from different runs.

```sh
dotnet run -c Release -f net10.0 --project ./Sources/OfficeIMO.Csv.Benchmarks.Modern -- --filter "*CsvGeneratedModernReadBenchmarks*" --inProcess --warmupCount 8 --iterationCount 12 --invocationCount 8 --unrollFactor 1 --outliers DontRemove
```

## Typed reads and complete writes

`CsvGeneratedModernTypedBenchmarks` uses the same shared 50,000-row record generator
and ten-column schema. It compares OfficeIMO `RowsAs<T>` with CsvHelper 34's
source-generated record mapping. The write methods use `CsvDocument.WriteObjects`,
`CsvRowWriter.CreateStream` with `WriteObject`, and CsvHelper's source-generated
`WriteRecords`. Every write includes formatting, headers, final disposal, flushing
and copying the complete output into a byte array.

Setup validates every typed property and row position. Each writer's output is
read by both libraries, and its headers, byte count and SHA-256 are recorded.
Timed reads verify the full ten-property checksum and row count. The readers use
identical input bytes. Writers use their public default value formatting with
invariant culture and LF line endings, so equivalent decoded records can have
different output lengths. Stream buffer defaults are part of this complete-write
comparison. Date/time validation compares ticks. This catalog qualifies the JIT
object-mapping path, which carries the library's trimming annotation.

```sh
dotnet run -c Release -f net10.0 --project ./Sources/OfficeIMO.Csv.Benchmarks.Modern -- --filter "*CsvGeneratedModernTypedBenchmarks*" --inProcess --warmupCount 8 --iterationCount 12 --invocationCount 8 --unrollFactor 1 --outliers DontRemove
```

I retain the complete BenchmarkDotNet JSON, environment, package and source
identities, and all samples for a comparison. Different frameworks and machines
are separate cohorts. `OFFICEIMO_BENCHMARK_PROCESS_PRIORITY=Normal` selects the
same optional process-priority control as the other runners. CsvHelper is used under its Apache-2.0 license option;
Sep and BenchmarkDotNet are MIT. FourLambda is MPL-2.0 and uses its software
fallback on hosts without AVX2; I record that platform distinction with the results.
All comparison dependencies remain local to
this nonpackable executable.

## Write sources, shapes and sinks

`CsvWriteModernBenchmarks` runs the write comparison of `OfficeIMO.Csv.Benchmarks` against CsvHelper 34: the same records, `DataTable`, data reader, UTF-8 stream and `TextWriter` sinks, and the same byte-identity and value checks. CsvHelper 34 writes the records through its source-generated record writers, the dates through `[CsvFormat]`, and the readers through typed `WriteField` calls.

## PackageAssets shapes

`PackageAssetsModernCsvBenchmarks` compares OfficeIMO, CsvHelper 34 and Sep on
the pinned 50,000-line NCsvPerf PackageAssets input in its `Plain`, `Quotes` and
`SpacesQuotes` shapes, described with the
[CsvHelper 33.1.0 lanes](../OfficeIMO.Csv.Benchmarks/README.md#packageassets-shapes).
Every reader returns an owned, unescaped string for each field of the same
in-memory UTF-8 bytes; `SpacesQuotes` trims whitespace outside quotes in all
three readers. Setup and every timed call check the counts, decoded characters
and ordered checksum against values computed from the source rows.

```sh
dotnet run -c Release -f net10.0 --project ./Sources/OfficeIMO.Csv.Benchmarks.Modern -- --filter "*PackageAssetsModernCsvBenchmarks*" --inProcess --warmupCount 6 --iterationCount 12 --invocationCount 8 --unrollFactor 1 --outliers DontRemove
```