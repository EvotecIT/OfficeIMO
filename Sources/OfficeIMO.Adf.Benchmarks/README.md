# OfficeIMO.Adf benchmarks

This opt-in project measures complete Atlas Document Format JSON parsing and
semantic parse/write round trips at small and normal document scales. Every
lane validates the entire JSON tree, including unknown root, node, and mark
properties.

The `System.Text.Json` tree lane is the narrowest cost floor. The typed-model
lane additionally creates a typed document/node/mark graph and preserves
extension data, making it the primary baseline. It still does not perform ADF
structural validation and is not a full feature-equivalent competitor. Ratios
therefore quantify implementation overhead and must not be described as product
parity.

`AdfSchemaDocumentBenchmarks` compares the typed model with
Meziantou.Framework.AtlassianDataFormat 1.0.5 on documents without properties
outside the ADF schema, because that library drops unknown properties. Both
must return the input's JSON tree. OfficeIMO.Adf has no Markdown conversion, so
that library's `AdfToMarkdown` has no lane.

Run BenchmarkDotNet on the selected runtime:

```powershell
dotnet run --project Sources/OfficeIMO.Adf.Benchmarks/OfficeIMO.Adf.Benchmarks.csproj -c Release -f net10.0 -- --job short
```

Capture isolated time, allocation, retained-heap, managed-peak, process-peak,
and input/output-size evidence:

```powershell
dotnet run --project Sources/OfficeIMO.Adf.Benchmarks/OfficeIMO.Adf.Benchmarks.csproj -c Release -f net10.0 -- evidence --repeat 3 --json .benchmark-artifacts/adf/evidence.json
```

Generated benchmark artifacts are machine-specific and remain outside source
control.
