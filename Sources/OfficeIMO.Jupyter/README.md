# OfficeIMO.Jupyter

Open and write Jupyter notebooks with a managed document model. Cells, metadata,
attachments, and saved output MIME alternatives remain available without running
a kernel.

## Install

```sh
dotnet add package OfficeIMO.Jupyter
```

```csharp
using OfficeIMO.Jupyter;

using JupyterDocument notebook = JupyterDocument.Create();
notebook.AddMarkdownCell("# Lab results");
JupyterCell cell = notebook.AddCodeCell("print(42)");
cell.ExecutionCount = 1;
cell.AddOutput(JupyterOutput.CreateStream("stdout", "42\n"));
notebook.Save("lab.ipynb");

using JupyterDocument loaded = JupyterDocument.Load("lab.ipynb");
foreach (JupyterCell item in loaded.Cells) {
    Console.WriteLine(item.Source);
}
```

`Load` accepts paths, streams and UTF-8 memory. `LoadAsync` accepts paths and
streams. Caller-supplied streams remain open. For atomic file replacement, use a
path overload. Stream saves start at the current write position and can leave
partial output if interrupted. The notebook owns the parsed JSON
backing store, so attached `JsonElement` values are available until disposal.
Payloads are retained in their original JSON representation and decoded when
requested by the caller. The parser reads the whole bounded JSON document into
memory. Configure `JupyterLoadOptions` to set the input, nesting, cell and
output-count limits.

Saving produces nbformat 4.5 or retains a higher v4 minor version. Unknown v4
properties, cell and output types and MIME alternatives are carried forward.
This is structural preservation. The writer can change formatting and property
order, gives older cells IDs, and repairs missing, invalid or duplicate IDs.
Legacy v3 worksheets load as one ordered cell list, with a `notebook-v3-normalized` diagnostic. Saving their normalized form
requires `JupyterSaveOptions.LossPolicy = OfficeLossPolicy.Report`, since v4 has no worksheet boundaries.

For v4 inputs, `JupyterDocument.Diagnostics` identifies malformed known fields
by location. Set `JupyterLoadOptions.RequireValidStructure` to reject these
inputs, missing required fields, or cell IDs that need repair. The check covers
document structure, cell source, saved outputs, and standard kernel and language
metadata. Opaque extensions remain supported. Run Jupyter's `nbformat.validate`
when you need full validation against the declared schema.

Save checks the current document before opening the destination. You can repair
a field by editing the cell or replacing its outputs, then save normally. Set
`JupyterSaveOptions.PreserveMalformedSource` to carry existing malformed JSON
forward explicitly. Newly authored output and attachment MIME values still
require the correct shape.

Cell edits use zero-based indexes in current document order. Use
`MoveCell(fromIndex, toIndex)` with the destination's final index and
`RemoveCell(index)` to remove a cell. Moving a cell preserves its ID, metadata,
attachments, and saved outputs. Use `AddCodeCell(source, language)` to set a
per-cell language. `ClearOutputs()` removes saved outputs from a code cell.
Setting `ExecutionCount` to `null` clears the count independently.
`FilePath` identifies the default native save path when one exists.

The package handles stored notebook content offline. It does not invoke a
kernel, load widgets or access remote resources. [OfficeIMO.Reader.Jupyter](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Reader.Jupyter/README.md)
reads notebook text for search and AI.

Use the [support matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Jupyter/SUPPORT.md) to choose a native lifecycle or export
route and check its fidelity limits.

<!-- officeimo-operation-catalog:start -->
## Generated capability summary

This table is generated from the package-neutral OfficeIMO operation catalog. The detailed source contracts remain authoritative for feature-level behavior and limitations.

| Operation | Supported | Partial | Preserved | Rejected | Unsupported | Not applicable |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Create | 1 | 0 | 0 | 0 | 0 | 0 |
| Read | 1 | 0 | 0 | 0 | 0 | 0 |
| Edit | 1 | 0 | 0 | 0 | 0 | 0 |
| Preserve | 0 | 1 | 0 | 0 | 0 | 0 |
| Inspect | 1 | 0 | 0 | 0 | 0 | 0 |

The complete rows for `OfficeIMO.Jupyter` are published in the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md).
<!-- officeimo-operation-catalog:end -->
