# OfficeIMO.Jupyter.Word

Create editable DOCX reports from saved Jupyter notebook content. Prose, code and saved text are editable, and supported tables become native Word tables.

## Install

```sh
dotnet add package OfficeIMO.Jupyter.Word
```

```csharp
using OfficeIMO.Jupyter;
using OfficeIMO.Jupyter.Word;

using var notebook = JupyterDocument.Load("analysis.ipynb");
var report = notebook.SaveAsWord("analysis.docx", new JupyterWordExportOptions {
    IncludeCode = false,
    Title = "Analysis"
});
```

The conversion runs locally and reads the notebook's existing outputs. It does not run the notebook or fetch external images. The report carries diagnostics from the notebook projection and the Word renderer. Set `LossPolicy = OfficeLossPolicy.Fail` to reject a conversion that would omit or approximate source content.

Content that is hidden in Jupyter or tagged for removal, such as `remove_cell` or `hide_input`, is left out. Set `IncludeHidden` to show it, or change `HiddenTags`.

<!-- officeimo-operation-catalog:start -->
## Generated capability summary

This table is generated from the package-neutral OfficeIMO operation catalog. The detailed source contracts remain authoritative for feature-level behavior and limitations.

| Operation | Supported | Partial | Preserved | Rejected | Unsupported | Not applicable |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Convert | 0 | 1 | 0 | 0 | 0 | 0 |

The complete rows for `OfficeIMO.Jupyter.Word` are published in the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md).
<!-- officeimo-operation-catalog:end -->
