# OfficeIMO YAML Benchmarks

This opt-in project measures OfficeIMO.Yaml and the reference YAML libraries, YamlDotNet 18.1.0, SharpYaml 3.17.0, VYaml 1.6.1, OneYaml 1.2.1 and Meziantou.Framework.Yaml 2.0.23, against the same conformance data and workloads. The libraries are referenced here only; OfficeIMO runtime projects do not depend on this project.

## Conformance comparison

```sh
dotnet run -c Release -f net10.0 --project ./Sources/OfficeIMO.Yaml.Benchmarks -- --conformance --output yaml-conformance.md
```

The command runs each library through the harness in `Sources/OfficeIMO.Yaml.Tests/Conformance`, which this project compiles by link, and prints a Markdown report. OfficeIMO.Yaml runs twice: with `Strict`, which the specification's error cases measure, and in its default mode, which also accepts the de-facto indentation listed in the reader conformance tests. Add `--details` to list every failing case and file, and `--timeout <seconds>` to change the per-call limit (default 10).

Inputs are the pinned [yaml-test-suite](../OfficeIMO.TestAssets/Yaml/yaml-test-suite/manifest.json) cases and the [real-world corpus](../OfficeIMO.TestAssets/Yaml/Corpus/manifest.json). Loading either fails if files drift from their manifests.

| Check | Passes when |
| --- | --- |
| Events | a valid case produces exactly the `test.event` lines, including scalar style, flow markers and explicit document markers |
| Error cases | an invalid case is rejected |
| JSON | a valid case with `in.json` loads to equal values; objects are unordered and numbers compare by value |
| Round-trip bytes | loading and saving without edits returns the input bytes |
| Round-trip content | re-parsing the saved output gives the same values, tags, anchors and aliases; style is ignored |
| Accepts | a corpus file parses |

Failures (F) are wrong output or accepted invalid input. Errors (E) are exceptions or timeouts on input the check expects to work.

The Event content column compares only kinds, values, tags, anchors and alias names. It is the only event column for VYaml, whose parser does not expose scalar styles, flow markers or explicit document markers. VYaml's JSON column uses its dynamic deserialization and therefore its own scalar resolution, because its parser cannot tell a quoted scalar from a plain one. VYaml has no document model, so it has no round-trip rows, and its adapter raises the parser depth limit from 64 to OfficeIMO.Yaml's 256.

Each adapter decodes bytes with YAML byte order mark and null-pattern detection and re-encodes saved text the same way, because both libraries read text rather than bytes. JSON loading uses each library's tree loader with one shared YAML 1.2 core-schema scalar resolver, so the JSON column compares structure loading rather than resolver choices. The SharpYaml syntax tree row reports only round-trips: the library documents it as reproducing its source text, and it has no event or value view.

The conformance command returns a failure for strict engine discrepancies or an independent reader that still disagrees after reformatting. The report shows the original byte-preserving edit separately. For YamlDotNet and SharpYaml, the retry uses `YamlSaveOptions.Reformat` and compares both readers with the edited data before reformatting. It never rewrites the fixture. To include Python, install PyYAML and ruamel.yaml in a virtual environment and add `--python <path-to-venv-python>`. The runner invokes the interpreter in isolated UTF-8 mode. Both modules must be available and must agree on every applicable output without a reformat retry.

## Throughput workloads

```sh
dotnet run -c Release -f net10.0 --project ./Sources/OfficeIMO.Yaml.Benchmarks -- --validate-workloads
dotnet run -c Release -f net10.0 --project ./Sources/OfficeIMO.Yaml.Benchmarks -- --filter "*YamlParseEventsBenchmarks*"
```

Five benchmark classes cover the document operations, each with YamlDotNet as the baseline:

- `YamlParseEventsBenchmarks`: parse to events without building a tree. The OfficeIMO.Yaml lane reads every scalar value, alias name, anchor and tag as a string, matching the reference parsers' events, which carry them.
- `YamlLoadTreeBenchmarks`: load the representation tree. OfficeIMO.Yaml decodes scalar values on first use, so its tree lane leaves them undecoded; the `OfficeIMOYamlWithValues` lane also reads every scalar value as a string, which the reference trees do while loading.
- `YamlLoadAndSaveBenchmarks`: load and save without edits. OfficeIMO.Yaml saves an unchanged document by copying its retained source, and setup checks that its output equals the input.
- `YamlEditAndSaveBenchmarks`: load, change the first scalar mapping value in document order and save. Setup checks that the saved output loads to the same structure and values apart from the edited scalars.
- `YamlEmitBenchmarks`: emit a new document from events captured before timing.

VYaml runs in the parse and load classes only. It reads UTF-8, so each input is encoded once during setup. Its load lane is dynamic deserialization into dictionaries, lists and resolved scalars, because VYaml has no representation tree; setup checks those values against YamlDotNet. VYaml resolves the plain scalar `infinity` in one corpus file as a float, which the YAML 1.2 core schema reads as a string, so its `ManySmallFiles` load fails validation and is not timed.

OneYaml runs in the load, load-and-save and edit-and-save classes. It has no public event parser or event emitter, so it has no parse or emit lane. Its load lane is untyped deserialization of every document from UTF-8 bytes, checked against YamlDotNet like VYaml's; its save lanes parse and write its lossless `YamlDocument`. Both lossless implementations dispose their documents inside the operation, returning rented buffers. Earlier runs that omitted OfficeIMO disposal overstate allocations for a caller using `using`.

Meziantou.Framework.Yaml runs in every class. Its parse and load lanes read UTF-8, its native input, encoded once during setup. The load lane reads every value of its `YamlDocument`, a read-only view over pooled memory; OfficeIMO.Yaml's tree can also be edited. The save lanes use its editable `YamlStream` with `ToStringPreservingFormatting`.

Every class runs these workloads:

| Workload | Input |
| --- | --- |
| `SmallConfig` | the corpus GitHub Actions workflow |
| `KubernetesStream` | a generated multi-document Deployment and Service stream of about 10 MB |
| `DeepNesting` | 300 generated documents nesting 57 collections, below SharpYaml's 64-level parser default |
| `BlockScalars` | about 2 MB of generated literal and folded block scalars |
| `FlowHeavy` | about 2 MB of generated JSON parsed as YAML |
| `AnchorHeavy` | the corpus Airflow Compose file with anchors, aliases and merge keys |
| `ManySmallFiles` | 1,000 small corpus files processed one by one |

Generated inputs are built at run time and never committed. Setup validates each operation before timing, with the conformance adapters as an independent view: parsed events agree with the other library, loaded values agree with the other library, and saved, edited and emitted output is read back by the other library (YamlDotNet, or SharpYaml for YamlDotNet's own output), loading to the input's values or parsing to its events. SharpYaml writes `%TAG` directives before every later document without the `...` end marker YAML requires there, so its multi-document output (`KubernetesStream`, `DeepNesting`, `ManySmallFiles`) fails that check in its load-and-save, edit-and-save and emit lanes and is not timed. In the load class only `OfficeIMOYamlWithValues` counts as OfficeIMO.Yaml's validated result, because `OfficeIMOYaml` reads scalar values on demand. A validation failure stops that benchmark instead of measuring broken work. `--validate-workloads` runs the same checks without timing.

Compare rows within one class and workload. Ratios use YamlDotNet as the baseline; allocation columns come from the memory diagnoser. Runs depend on the host, so keep them as opt-in evidence rather than pull-request gates.

## Serializer

```sh
dotnet run -c Release -f net10.0 --project ./Sources/OfficeIMO.Yaml.Benchmarks -- --filter "*YamlSerializeBenchmarks*" "*YamlDeserializeBenchmarks*" --job short
```

`YamlSerializeBenchmarks` and `YamlDeserializeBenchmarks` convert objects to and from YAML with each library, with YamlDotNet's reflection serializer as the baseline. OfficeIMO.Yaml runs twice: with its generated context and with reflection metadata. SharpYaml uses its generated context, and VYaml its generated formatters. All lanes share one model set with camelCase keys. VYaml writes and reads UTF-8 bytes, and the other libraries use strings.

| Workload | Input |
| --- | --- |
| `SmallConfig` | one configuration object with scalars, a list, a dictionary and a nested object |
| `LargeRecords` | 10,000 flat order records |
| `KubernetesNested` | 200 Deployment-shaped objects nesting metadata, label dictionaries, containers, ports, environment and resources |

Setup checks every lane before timing:

- each library's output reads back with OfficeIMO.Yaml into the workload's objects;
- each library reads OfficeIMO.Yaml's output into the same objects;
- objects are compared through OfficeIMO.Yaml's deterministic output;
- each measured lane is also checked on its own against the source objects, compared as System.Text.Json writes them: serializer output is read back by another library (YamlDotNet for OfficeIMO.Yaml's output, OfficeIMO.Yaml for the others), and each deserializer's result is compared directly.

`--validate-workloads` runs the first three checks.

On a busy machine, separate BenchmarkDotNet processes see different load. As a cross-check, `--serializer-timings` times every lane in one process:

```sh
dotnet run -c Release -f net10.0 --project ./Sources/OfficeIMO.Yaml.Benchmarks -- --serializer-timings --rounds 15
```

- Each lane warms up for a second first, so tiered compilation finishes before timing.
- Lanes then run round-robin in rounds of about 50 ms, so a load change affects all of them alike.
- It reports the median elapsed time, the median process processor time and the allocation per operation.
- `--workload`, `--operation` and `--lane` select a subset; use them to profile one lane.

## Merge

```sh
dotnet run -c Release -f net10.0 --project ./Sources/OfficeIMO.Yaml.Benchmarks -- --filter "*YamlMergeBenchmarks*" --job short
```

`YamlMergeBenchmarks` merges a staging overlay into an umbrella chart's values file and saves the result. The base nests the committed Bitnami nginx values under eight subchart keys (about 400 KB) and the overlay repeats the committed staging overlay under each. The YamlDotNet baseline loads both files into `YamlStream` trees, merges them by Helm's rules (maps recursively, everything else replaces) and serializes the result; the OfficeIMO.Yaml lane loads both, calls `YamlDocument.Merge` and saves. Setup checks that both outputs load in YamlDotNet to the data an independent Helm-rules merge computes. The OfficeIMO.Yaml output is also a minimal diff of the base, which YamlDotNet's serializer does not attempt.

## Large real-world corpus

The committed corpus is small enough for every test run. A larger corpus of about 13,000 files from CI systems, Kubernetes and Helm, Compose, OpenAPI, Ansible, CloudFormation and SAM, Home Assistant, documentation front matter and application configuration is pinned in [`sources.json`](../OfficeIMO.TestAssets/Yaml/LargeCorpus/sources.json) and fetched into a local cache:

```sh
pwsh ./Sources/OfficeIMO.TestAssets/Yaml/LargeCorpus/Update-YamlLargeCorpus.ps1
dotnet run -c Release -f net10.0 --project ./Sources/OfficeIMO.Yaml.Benchmarks -- --large-corpus
dotnet run -c Release -f net10.0 --project ./Sources/OfficeIMO.Yaml.Benchmarks -- --mutations --seed 20261110
dotnet run -c Release -f net10.0 --project ./Sources/OfficeIMO.Yaml.Benchmarks -- --merge-corpus
```

The fetcher checks out only the selected files of each source at its pinned commit, records each file's size and SHA-256 in `index.json` and records templated files (Helm Go templates, conda Jinja recipes), Markdown without YAML front matter and out-of-bounds files as excluded with a reason. The cache is `OFFICEIMO_YAML_CORPUS_CACHE` or `yaml-corpus` under the temporary folder; `--cache` overrides it for both runs, and nothing from it is committed.

`--large-corpus` parses, loads and round-trips every indexed file with each library. It classifies each file by acceptance: a file OfficeIMO.Yaml rejects is invalid when YamlDotNet and SharpYaml also reject it, and a file to investigate when either accepts it. It compares events and loaded YAML 1.2 core values with each reference, counts how many files a YAML 1.1 loader would read differently, compares the default mode with `Strict` (files only the default mode parses, its indentation warnings and merge-key notes, and whether each merge key names a mapping), and totals throughput. It writes `large-corpus.md` and `large-corpus-failures.tsv` to `reports` in the cache, or to `--output-dir`.

`--merge-corpus` merges a synthetic overlay into every Helm `values*.yaml` file of the cache and runs the committed merge pairs' checks on each: the diff touches only reported paths, YamlDotNet loads the result to the Helm-rules reference merge, SharpYaml and OfficeIMO.Yaml load it alike, and a second merge writes the same bytes. Each overlay is derived from its base through YamlDotNet: every scalar leaf takes a new value of the same type, every mapping gets one new key, and sequences are restated with their changed items. It writes `merge-corpus.md` and `merge-corpus-failures.tsv`; `--limit` caps the file count.

`--mutations` truncates, flips bytes, edits lines and indentation, injects deep nesting, alias bombs, huge scalars, node floods, invalid UTF-8, control characters and encoding changes in a seeded sample of corpus files. It runs each mutant through the reader and the model with a per-stage timeout. A mutant passes when only `YamlException`, `OfficeLimitExceededException` or `OperationCanceledException` escapes, nothing hangs and allocation stays within budget. Mutants depend only on the seed, file, kind and variant, so `--file` and `--kind` reproduce one exactly. Failing mutants are saved next to `mutations.md`.
