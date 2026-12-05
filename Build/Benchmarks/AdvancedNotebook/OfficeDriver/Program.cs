using OfficeIMO.Jupyter;
using OfficeIMO.Jupyter.Html;
using OfficeIMO.Jupyter.Pdf;

if (args.Length != 3) {
    throw new ArgumentException("Usage: OfficeNotebookExport <pdf|widget-html|chart-html> <notebook> <destination>");
}

using var notebook = JupyterDocument.Load(args[1]);
switch (args[0]) {
    case "pdf":
        await notebook.SaveAsPdfAsync(args[2], new JupyterPdfExportOptions {
            IncludeCode = false,
            IncludeExecutionCounts = false
        });
        break;
    case "widget-html":
    case "chart-html":
        await notebook.SaveAsHtmlAsync(args[2], new JupyterHtmlExportOptions {
            IncludeInteractiveWidgets = args[0] == "widget-html",
            IncludeInteractiveCharts = args[0] == "chart-html",
            ProjectionOptions = new() { IncludeCode = false, IncludeExecutionCounts = false }
        });
        break;
    default:
        throw new ArgumentException("Unknown export format.", nameof(args));
}
