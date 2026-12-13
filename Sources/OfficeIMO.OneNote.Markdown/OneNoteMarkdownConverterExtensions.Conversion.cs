using OfficeIMO.Core.Internal;
using OfficeIMO.Markdown;
using OfficeIMO.OneNote;

namespace OfficeIMO.OneNote.Markdown;

public static partial class OneNoteMarkdownConverterExtensions {
    /// <summary>Converts a section to a Markdown document.</summary>
    public static MarkdownDocument ToMarkdown(this OneNoteSection section, OneNoteMarkdownExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => section.ToMarkdown(options, out report, cancellationToken));

    /// <summary>Converts a section to a Markdown document and returns the completed conversion report.</summary>
    internal static MarkdownDocument ToMarkdown(this OneNoteSection section, OneNoteMarkdownExportOptions? options, out OfficeConversionReport report,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(section);
        cancellationToken.ThrowIfCancellationRequested();
        OneNoteMarkdownExportOptions effective = OneNoteMarkdownExportOptions.CreateEffective(options);
        OneNoteMarkdownConversionResult result = ConvertToMarkdownWithEvidence(section, effective, out _);
        MarkdownDocument value = result.Value;
        OfficeConversionReport source = result.Report;
        return OfficeConversionOutput.Complete(value, source, effective.LossPolicy == OfficeLossPolicy.Fail, out report);
    }

    /// <summary>Converts a section to a Markdown document, returning the value and report together.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static Task<OfficeConversionResult<MarkdownDocument>> ToMarkdownAsync(this OneNoteSection section, OneNoteMarkdownExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        OneNoteMarkdownExportOptions effective = OneNoteMarkdownExportOptions.CreateEffective(options);
        return OfficeConversionOutput.RunAsync(() => (section.ToMarkdown(effective, out OfficeConversionReport report, cancellationToken), report), cancellationToken);
    }

    /// <summary>Writes the section's Markdown projection as UTF-8 to a path and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsMarkdown(this OneNoteSection section, string path, OneNoteMarkdownExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        OneNoteMarkdownExportOptions effective = OneNoteMarkdownExportOptions.CreateEffective(options);
        var (bytes, report) = WriteMarkdown(section, effective, cancellationToken);
        return OfficeConversionOutput.Save(report, path, bytes, effective, cancellationToken);
    }

    /// <summary>Asynchronously writes the section's Markdown projection as UTF-8.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsMarkdownAsync(this OneNoteSection section, string path, OneNoteMarkdownExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        OneNoteMarkdownExportOptions effective = OneNoteMarkdownExportOptions.CreateEffective(options);
        var (bytes, report) = await Task.Run(() => WriteMarkdown(section, effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, path, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Writes the section's Markdown projection as UTF-8 to a caller-owned stream and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsMarkdown(this OneNoteSection section, Stream stream, OneNoteMarkdownExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        OneNoteMarkdownExportOptions effective = OneNoteMarkdownExportOptions.CreateEffective(options);
        var (bytes, report) = WriteMarkdown(section, effective, cancellationToken);
        return OfficeConversionOutput.Save(report, stream, bytes, effective, cancellationToken);
    }

    /// <summary>Asynchronously writes the section's Markdown projection as UTF-8.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsMarkdownAsync(this OneNoteSection section, Stream stream, OneNoteMarkdownExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        OneNoteMarkdownExportOptions effective = OneNoteMarkdownExportOptions.CreateEffective(options);
        var (bytes, report) = await Task.Run(() => WriteMarkdown(section, effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    private static (byte[], OfficeConversionReport) WriteMarkdown(OneNoteSection section, OneNoteMarkdownExportOptions effective, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        OneNoteMarkdownConversionResult result = ConvertToMarkdownWithEvidence(section, effective, out string text);
        if (effective.LossPolicy == OfficeLossPolicy.Fail) result.Report.ThrowIfLoss();
        return (OfficeConversionOutput.Text(text), result.Report);
    }

    /// <summary>Converts a notebook to a Markdown document.</summary>
    public static MarkdownDocument ToMarkdown(this OneNoteNotebook notebook, OneNoteMarkdownExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => notebook.ToMarkdown(options, out report, cancellationToken));

    /// <summary>Converts a notebook to a Markdown document and returns the completed conversion report.</summary>
    internal static MarkdownDocument ToMarkdown(this OneNoteNotebook notebook, OneNoteMarkdownExportOptions? options, out OfficeConversionReport report,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(notebook);
        cancellationToken.ThrowIfCancellationRequested();
        OneNoteMarkdownExportOptions effective = OneNoteMarkdownExportOptions.CreateEffective(options);
        OneNoteMarkdownConversionResult result = ConvertToMarkdownWithEvidence(notebook, effective, out _);
        MarkdownDocument value = result.Value;
        OfficeConversionReport source = result.Report;
        return OfficeConversionOutput.Complete(value, source, effective.LossPolicy == OfficeLossPolicy.Fail, out report);
    }

    /// <summary>Converts a notebook to a Markdown document, returning the value and report together.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static Task<OfficeConversionResult<MarkdownDocument>> ToMarkdownAsync(this OneNoteNotebook notebook, OneNoteMarkdownExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        OneNoteMarkdownExportOptions effective = OneNoteMarkdownExportOptions.CreateEffective(options);
        return OfficeConversionOutput.RunAsync(() => (notebook.ToMarkdown(effective, out OfficeConversionReport report, cancellationToken), report), cancellationToken);
    }

    /// <summary>Writes the notebook's Markdown projection as UTF-8 to a path and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsMarkdown(this OneNoteNotebook notebook, string path, OneNoteMarkdownExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        OneNoteMarkdownExportOptions effective = OneNoteMarkdownExportOptions.CreateEffective(options);
        var (bytes, report) = WriteMarkdown(notebook, effective, cancellationToken);
        return OfficeConversionOutput.Save(report, path, bytes, effective, cancellationToken);
    }

    /// <summary>Asynchronously writes the notebook's Markdown projection as UTF-8.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsMarkdownAsync(this OneNoteNotebook notebook, string path, OneNoteMarkdownExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        OneNoteMarkdownExportOptions effective = OneNoteMarkdownExportOptions.CreateEffective(options);
        var (bytes, report) = await Task.Run(() => WriteMarkdown(notebook, effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, path, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Writes the notebook's Markdown projection as UTF-8 to a caller-owned stream and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsMarkdown(this OneNoteNotebook notebook, Stream stream, OneNoteMarkdownExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        OneNoteMarkdownExportOptions effective = OneNoteMarkdownExportOptions.CreateEffective(options);
        var (bytes, report) = WriteMarkdown(notebook, effective, cancellationToken);
        return OfficeConversionOutput.Save(report, stream, bytes, effective, cancellationToken);
    }

    /// <summary>Asynchronously writes the notebook's Markdown projection as UTF-8.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsMarkdownAsync(this OneNoteNotebook notebook, Stream stream, OneNoteMarkdownExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        OneNoteMarkdownExportOptions effective = OneNoteMarkdownExportOptions.CreateEffective(options);
        var (bytes, report) = await Task.Run(() => WriteMarkdown(notebook, effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    private static (byte[], OfficeConversionReport) WriteMarkdown(OneNoteNotebook notebook, OneNoteMarkdownExportOptions effective, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        OneNoteMarkdownConversionResult result = ConvertToMarkdownWithEvidence(notebook, effective, out string text);
        if (effective.LossPolicy == OfficeLossPolicy.Fail) result.Report.ThrowIfLoss();
        return (OfficeConversionOutput.Text(text), result.Report);
    }

}
