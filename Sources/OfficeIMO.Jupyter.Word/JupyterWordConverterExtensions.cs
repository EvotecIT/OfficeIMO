using System.Diagnostics;
using OfficeIMO.Core.Internal;
using OfficeIMO.Jupyter.Markdown;
using OfficeIMO.Word;
using OfficeIMO.Word.Markdown;

namespace OfficeIMO.Jupyter.Word;

/// <summary>Converts notebook cells and saved output into editable Word content.</summary>
public static class JupyterWordConverterExtensions {
    /// <summary>Creates a detached Word document from saved notebook content.</summary>
    public static WordDocument ToWord(this JupyterDocument notebook, JupyterWordExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => notebook.ToWord(options, out report, cancellationToken));

    /// <summary>Creates an editable Word document and returns projection and Word conversion findings.</summary>
    internal static WordDocument ToWord(this JupyterDocument notebook, JupyterWordExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(notebook);
        options = JupyterWordExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        OfficeConversionReport sourceReport = null!, targetReport = null!;
        var projectionOptions = new JupyterMarkdownExportOptions {
            IncludeCode = options.IncludeCode,
            IncludeOutputs = options.IncludeOutputs,
            IncludeExecutionCounts = options.IncludeExecutionCounts,
            IncludeHidden = options.IncludeHidden,
            WebTarget = false,
            Title = options.Title,
            Author = options.Author,
            Culture = options.Culture,
            OnReport = source => sourceReport = source
        };
        JupyterHiddenParts.CopyTags(options.HiddenTags, projectionOptions.HiddenTags);
        using var projection = notebook.ToMarkdown(projectionOptions, cancellationToken);
        WordDocument word = projection.ToWord(new() { OnReport = target => targetReport = target }, cancellationToken);
        try {
            report = new OfficeConversionReport("Jupyter Notebook", "DOCX", itemsWritten: sourceReport.ItemsWritten,
                elapsed: timer.Elapsed, diagnostics: sourceReport.Diagnostics.Concat(targetReport.Diagnostics));
            if (options.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
            cancellationToken.ThrowIfCancellationRequested();
            return word;
        } catch {
            word.Dispose();
            throw;
        }
    }

    /// <summary>Creates an editable Word document and returns the model and conversion report together.</summary>
    public static Task<OfficeConversionResult<WordDocument>> ToWordAsync(this JupyterDocument notebook,
        JupyterWordExportOptions? options = null, CancellationToken cancellationToken = default) {
        JupyterWordExportOptions snapshot = JupyterWordExportOptions.CreateEffective(options);
        return Task.Run(() => {
            WordDocument word = notebook.ToWord(snapshot, out OfficeConversionReport report, cancellationToken);
            return new OfficeConversionResult<WordDocument>(word, report);
        }, cancellationToken);
    }

    private static void RequireWordDestination(string path) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        if (!string.Equals(Path.GetExtension(path), ".docx", StringComparison.OrdinalIgnoreCase)) {
            throw new ArgumentException("The notebook Word report requires a .docx destination.", nameof(path));
        }
    }

    /// <summary>Saves an editable DOCX report to a path.</summary>
    public static OfficeConversionReport SaveAsWord(this JupyterDocument notebook, string path,
        JupyterWordExportOptions? options = null, CancellationToken cancellationToken = default) {
        RequireWordDestination(path);
        JupyterWordExportOptions effective = JupyterWordExportOptions.CreateEffective(options);
        using WordDocument word = notebook.ToWord(effective, out OfficeConversionReport report, cancellationToken);
        byte[] bytes = OfficeConversionOutput.Encode<WordSaveOptions>(ref report, effective, save => word.ToBytes(save));
        return OfficeConversionOutput.Save(report, path, bytes, effective, cancellationToken);
    }

    /// <summary>Saves an editable DOCX report to a caller-owned stream.</summary>
    public static OfficeConversionReport SaveAsWord(this JupyterDocument notebook, Stream stream,
        JupyterWordExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        JupyterWordExportOptions effective = JupyterWordExportOptions.CreateEffective(options);
        using WordDocument word = notebook.ToWord(effective, out OfficeConversionReport report, cancellationToken);
        byte[] bytes = OfficeConversionOutput.Encode<WordSaveOptions>(ref report, effective, save => word.ToBytes(save));
        return OfficeConversionOutput.Save(report, stream, bytes, effective, cancellationToken);
    }

    /// <summary>Saves an editable DOCX report to a path after projection and loss checks complete.</summary>
    public static async Task<OfficeConversionReport> SaveAsWordAsync(this JupyterDocument notebook, string path,
        JupyterWordExportOptions? options = null, CancellationToken cancellationToken = default) {
        RequireWordDestination(path);
        JupyterWordExportOptions effective = JupyterWordExportOptions.CreateEffective(options);
        var converted = await notebook.ToWordAsync(effective, cancellationToken).ConfigureAwait(false);
        using WordDocument word = converted.Value;
        OfficeConversionReport report = converted.Report;
        byte[] bytes = OfficeConversionOutput.Encode<WordSaveOptions>(ref report, effective, save => word.ToBytes(save));
        return await OfficeConversionOutput.SaveAsync(report, path, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Saves an editable DOCX report to a caller-owned stream after loss checks complete.</summary>
    public static async Task<OfficeConversionReport> SaveAsWordAsync(this JupyterDocument notebook, Stream stream,
        JupyterWordExportOptions? options = null, CancellationToken cancellationToken = default) {
        JupyterWordExportOptions effective = JupyterWordExportOptions.CreateEffective(options);
        var converted = await notebook.ToWordAsync(effective, cancellationToken).ConfigureAwait(false);
        using WordDocument word = converted.Value;
        OfficeConversionReport report = converted.Report;
        byte[] bytes = OfficeConversionOutput.Encode<WordSaveOptions>(ref report, effective, save => word.ToBytes(save));
        return await OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
    }
}
