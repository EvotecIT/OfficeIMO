using OfficeIMO.Core.Internal;
using System.Text.Json;
using OfficeIMO.Jupyter;
using OfficeIMO.Jupyter.Html;
using OfficeIMO.Jupyter.Import;
using OfficeIMO.Jupyter.Markdown;
using OfficeIMO.Jupyter.Pdf;
using OfficeIMO.Jupyter.Word;

namespace OfficeIMO;

public static partial class OfficeConverter {
    private static async Task<OfficeConversionReport> ConvertNotebookAsync(string id, Stream input,
        Stream output, OfficeConversionOptions settings, CancellationToken token) {
        var load = JupyterLoadOptions.UntrustedDefaults;
        load.MaxInputBytes = Math.Min(load.MaxInputBytes, settings.MaxInputBytes);
        if (id is "notebook-source-ipynb" or "notebook-source-pdf") {
            if (!JupyterImporter.TryGetFormatFromPath(settings.SourceName ?? string.Empty, out JupyterImportFormat format))
                throw new NotSupportedException("The notebook source extension has no implicit import profile.");
            OfficeConversionReport? imported = null;
            using JupyterDocument source = await JupyterImporter.LoadAsync(input, format,
                new JupyterImportOptions { Limits = load, OnReport = report => imported = report }, token).ConfigureAwait(false);
            if (id == "notebook-source-pdf") {
                string? title = source.Metadata.TryGetValue("title", out JsonElement value) && value.ValueKind == JsonValueKind.String
                    ? value.GetString() : null;
                return await SaveNotebookPdfAsync(source, output, settings, token, title).ConfigureAwait(false);
            }
            if (settings.LossPolicy == OfficeLossPolicy.Fail) imported!.ThrowIfLoss();
            await source.SaveAsync(output, new JupyterSaveOptions { LossPolicy = OfficeLossPolicy.Report }, token).ConfigureAwait(false);
            return imported!;
        }

        using JupyterDocument notebook = await JupyterDocument.LoadAsync(input, load, token).ConfigureAwait(false);
        switch (id) {
            case "notebook-pdf":
                return await SaveNotebookPdfAsync(notebook, output, settings, token).ConfigureAwait(false);
            case "notebook-html": {
                JupyterHtmlExportOptions options = settings.JupyterHtml ?? new();
                if (settings.LossPolicy == OfficeLossPolicy.Fail) options.LossPolicy = OfficeLossPolicy.Fail;
                return settings.TargetPath is { } destination
                    ? await JupyterHtmlConverterExtensions.SaveAsHtmlForDestinationAsync(notebook, output, destination, WithTargetConflict(options, settings), token).ConfigureAwait(false)
                    : await notebook.SaveAsHtmlAsync(output, options, token).ConfigureAwait(false);
            }
            case "notebook-docx": {
                JupyterWordExportOptions options = settings.JupyterWord ?? new();
                if (settings.LossPolicy == OfficeLossPolicy.Fail) options.LossPolicy = OfficeLossPolicy.Fail;
                var converted = await notebook.ToWordAsync(options, token).ConfigureAwait(false);
                return await SaveConvertedAsync(converted,
                    word => word.SaveAsync(output, OfficeConversionOutput.WithinLimit(settings.WordSave?.Clone() ?? new(), options), token)).ConfigureAwait(false);
            }
            case "notebook-markdown": {
                JupyterMarkdownExportOptions options = settings.JupyterMarkdown ?? new();
                if (settings.LossPolicy == OfficeLossPolicy.Fail) options.LossPolicy = OfficeLossPolicy.Fail;
                return await notebook.SaveAsMarkdownAsync(output, options, token).ConfigureAwait(false);
            }
            default:
                throw new ArgumentOutOfRangeException(nameof(id), id, "The notebook conversion route is unknown.");
        }
    }

    private static Task<OfficeConversionReport> SaveNotebookPdfAsync(JupyterDocument notebook, Stream output,
        OfficeConversionOptions settings, CancellationToken token, string? sourceTitle = null) {
        JupyterPdfExportOptions options = settings.JupyterPdf ?? new();
        options.MarkdownOptions.PdfOptions.Properties.Title ??= sourceTitle;
        if (settings.LossPolicy == OfficeLossPolicy.Fail) options.LossPolicy = OfficeLossPolicy.Fail;
        return notebook.SaveAsPdfAsync(output, options, token);
    }
}
