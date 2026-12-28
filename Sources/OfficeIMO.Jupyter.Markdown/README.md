# OfficeIMO.Jupyter.Markdown

Project a Jupyter notebook into a typed Markdown document. Prose, code and saved results appear in cell order. Choose whether to include code and saved outputs independently. When code is included, you can also show its execution count.

## Install

```sh
dotnet add package OfficeIMO.Jupyter.Markdown
```

```csharp
using OfficeIMO;
using OfficeIMO.Jupyter;
using OfficeIMO.Jupyter.Markdown;

using var notebook = JupyterDocument.Load("analysis.ipynb");
OfficeConversionReport report = null!;
using var markdown = notebook.ToMarkdown(new JupyterMarkdownExportOptions { IncludeCode = false, OnReport = r => report = r });
string content = markdown.ToMarkdown();
```

The projection handles Markdown prose and equations, plain output and tracebacks, safe HTML from Markdown cells and saved outputs, and bounded SVG, PNG, JPEG, WebP and GIF images from saved outputs, cell-local attachments and `data:` addresses. It uses stored representations and keeps interactive output inert. Cell and output locations identify unavailable or simplified content in the conversion report. Use `LossPolicy = OfficeLossPolicy.Fail` to require a projection without reported fidelity loss.

Cells and parts of cells that are hidden in Jupyter or tagged for removal, such as `remove_cell` or `hide_input`, are left out. Set `IncludeHidden` to show them, or change `HiddenTags`:

```csharp
var options = new JupyterMarkdownExportOptions();
options.HiddenTags["draft"] = JupyterCellParts.All;
options.HiddenTags.Remove("hide_input");
```

Use `SaveAsMarkdown` or `SaveAsMarkdownAsync` (path or stream) to write Markdown directly. Set
`PreserveMarkdownSource` to keep the spelling, whitespace, line endings, HTML and
links within Markdown cells. Code and saved results are still rendered in cell
order. This mode reports omitted cell-local attachment data. Use the default
normalized export when you need attachments embedded in the result.

<!-- officeimo-operation-catalog:start -->
## Generated capability summary

This table is generated from the package-neutral OfficeIMO operation catalog. The detailed source contracts remain authoritative for feature-level behavior and limitations.

| Operation | Supported | Partial | Preserved | Rejected | Unsupported | Not applicable |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Convert | 0 | 1 | 0 | 0 | 0 | 0 |

The complete rows for `OfficeIMO.Jupyter.Markdown` are published in the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md).
<!-- officeimo-operation-catalog:end -->
