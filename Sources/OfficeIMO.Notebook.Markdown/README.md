# OfficeIMO.Notebook.Markdown

Project a Jupyter notebook into a typed Markdown document, or export it as offline HTML. Prose, code and saved results appear in cell order. Choose whether to include code and saved outputs independently. When code is included, you can also show its execution count.

## Install

```sh
dotnet add package OfficeIMO.Notebook.Markdown
```

```csharp
using OfficeIMO.Notebook;
using OfficeIMO.Notebook.Markdown;

using var notebook = NotebookDocument.Load("analysis.ipynb");
using var markdown = notebook.ToMarkdown(new NotebookMarkdownExportOptions { IncludeCode = false }, out var report);
string content = markdown.ToMarkdown();
```

The projection handles Markdown prose and equations, plain output and tracebacks, supported HTML tables, and bounded PNG, JPEG and SVG images from saved outputs and cell-local attachments. It uses stored representations and keeps interactive output inert. Cell and output locations identify unavailable or simplified content in the conversion report. Use `FailOnLoss` to require a projection without reported fidelity loss.

Use `ToMarkdownText` or `SaveAsMarkdownAsync` to write Markdown directly. Set
`PreserveMarkdownSource` to keep the spelling, whitespace, line endings, HTML and
links within Markdown cells. Code and saved results are still rendered in cell
order. This mode reports omitted cell-local attachment data. Use the default
normalized export when you need attachments embedded in the result.

## HTML export

Export stored Jupyter notebook content to a standalone HTML document or embeddable fragment. The default export uses embedded styles and images with native MathML for supported equations. Notebook code stays inert.

```csharp
using OfficeIMO.Notebook;
using OfficeIMO.Notebook.Html;

using var notebook = NotebookDocument.Load("analysis.ipynb");
await notebook.SaveAsHtmlAsync("analysis.html");
```

Set `ProjectionOptions` to control visibility and add a title or author. To inspect fidelity findings without writing a file, use `ToHtml(options, out report)` or `ToHtmlAsync`. Set `FailOnLoss` to require successful conversion without reported fidelity loss.

Set `IncludeInteractiveWidgets` to enable supported controls from saved Jupyter
widget state. The exported document works offline with native form controls and
a built-in script for supported client-side links. Sliders, selections, text
fields, toggles and Play controls can change values locally. Python callbacks
require a live kernel. The export reports unsupported models and styles and
leaves notebook-supplied widget code inert.

To let readers explore supported saved charts offline, set `IncludeInteractiveCharts`.
The chart uses the same native SVG drawing as other notebook export formats.
Readers can zoom, pan after zooming, reset the view, and inspect available
saved values by pointing, tapping, or using the data-point buttons. The
arrow keys pan a focused, zoomed chart.

```csharp
await notebook.SaveAsHtmlAsync("interactive.html", new NotebookHtmlExportOptions {
    IncludeInteractiveCharts = true
});
```

The viewer is embedded in the exported file. It preserves the selected
projection and can inspect it without a chart library, server, or network
assets. The conversion report identifies approximations and falls back to
available saved representations for unsupported specifications.

<!-- officeimo-operation-catalog:start -->
## Generated capability summary

This table is generated from the package-neutral OfficeIMO operation catalog. The detailed source contracts remain authoritative for feature-level behavior and limitations.

| Operation | Supported | Partial | Preserved | Rejected | Unsupported | Not applicable |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Convert | 0 | 2 | 0 | 0 | 0 | 0 |

The complete rows for `OfficeIMO.Notebook.Markdown` are published in the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md).
<!-- officeimo-operation-catalog:end -->
