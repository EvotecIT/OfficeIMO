# OfficeIMO.Jupyter comparisons

This opt-in BenchmarkDotNet project compares OfficeIMO.Jupyter with
Microsoft.DotNet.Interactive.Documents 1.0.0-beta.26120.1 and Verso 1.2.3, both
MIT-licensed. It stays outside `OfficeIMO.slnx`, so these packages don't enter
normal restore, build or packages.

| Class | Work | Libraries |
| --- | --- | --- |
| `NotebookReadBenchmarks` | Load a notebook and read the kind, source and printed text of every cell | all three |
| `NotebookEditBenchmarks` | Load a notebook, replace the source of one cell and save it | OfficeIMO and Microsoft |

The inputs are generated nbformat 4.5 notebooks with 20 and 500 cells, written with
System.Text.Json. Setup compares every cell each library reads with the generated one.
After an edit it compares the saved JSON with the input, including cell ids and
metadata, so a library that drops something is not timed.

Three differences decide what is compared:

- Verso keeps one form of an output that a notebook saves in several, such as HTML and
  plain text. The notebooks therefore contain printed text only.
- Verso does not return the execution counts of cells, so they are not compared.
- Verso saves notebooks without their cell ids and cell metadata, so it takes no part
  in the edit.

```powershell
dotnet run -c Release -f net10.0 --project .\Sources\OfficeIMO.Jupyter.Benchmarks.Comparisons -- --filter '*NotebookReadBenchmarks*' --job Dry
```

For fidelity checks, large notebooks and memory, see the
[notebook benchmark suite](../OfficeIMO.Jupyter.Benchmarks/README.md).
