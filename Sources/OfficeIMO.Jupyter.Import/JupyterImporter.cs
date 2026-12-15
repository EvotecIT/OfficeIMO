using System.Diagnostics;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Jupyter.Import;

/// <summary>Imports saved notebook sources and outputs into the editable OfficeIMO notebook model.</summary>
public static partial class JupyterImporter {
    private const int CopyBufferSize = 64 * 1024;

    /// <summary>Imports a file using the selected format. The caller owns the resulting notebook.</summary>
    /// <param name="path">Source path.</param>
    /// <param name="format">Notebook source format.</param>
    /// <param name="options">Limits, format-specific inputs and the report callback, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the import.</param>
    /// <returns>The imported notebook. Import diagnostics are on <see cref="JupyterDocument.Diagnostics"/>.</returns>
    public static JupyterDocument Load(string path, JupyterImportFormat format,
        JupyterImportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        using FileStream stream = File.OpenRead(path);
        return Load(stream, format, options, cancellationToken);
    }

    /// <summary>Imports from the stream's current position and leaves the stream open.</summary>
    /// <param name="stream">Readable source stream.</param>
    /// <param name="format">Notebook source format.</param>
    /// <param name="options">Limits, format-specific inputs and the report callback, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the import.</param>
    /// <returns>The imported notebook. Import diagnostics are on <see cref="JupyterDocument.Diagnostics"/>.</returns>
    public static JupyterDocument Load(Stream stream, JupyterImportFormat format,
        JupyterImportOptions? options = null, CancellationToken cancellationToken = default) {
        JupyterImportOptions effective = (options ?? new JupyterImportOptions()).Snapshot(format);
        var elapsed = Stopwatch.StartNew();
        using var source = new JupyterInputStream(stream, effective.Limits.MaxInputBytes, cancellationToken);
        using MemoryStream input = CreateBuffer(stream);
        source.CopyTo(input, CopyBufferSize);
        return Deliver(input.GetBuffer().AsMemory(0, (int)input.Length), format, effective, elapsed, cancellationToken);
    }

    /// <summary>Imports from bytes without retaining the caller's storage.</summary>
    /// <param name="bytes">Source bytes.</param>
    /// <param name="format">Notebook source format.</param>
    /// <param name="options">Limits, format-specific inputs and the report callback, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the import.</param>
    /// <returns>The imported notebook. Import diagnostics are on <see cref="JupyterDocument.Diagnostics"/>.</returns>
    public static JupyterDocument Load(ReadOnlyMemory<byte> bytes, JupyterImportFormat format,
        JupyterImportOptions? options = null, CancellationToken cancellationToken = default) =>
        Deliver(bytes, format, (options ?? new JupyterImportOptions()).Snapshot(format), Stopwatch.StartNew(), cancellationToken);

    /// <summary>Reads a file asynchronously and imports it using the selected format.</summary>
    /// <param name="path">Source path.</param>
    /// <param name="format">Notebook source format.</param>
    /// <param name="options">Limits, format-specific inputs and the report callback, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the import.</param>
    /// <returns>The imported notebook. Import diagnostics are on <see cref="JupyterDocument.Diagnostics"/>.</returns>
    public static async Task<JupyterDocument> LoadAsync(string path, JupyterImportFormat format,
        JupyterImportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read,
            bufferSize: 4096, useAsync: true);
        return await LoadAsync(stream, format, options, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Reads input asynchronously from the current stream position and leaves the stream open.</summary>
    /// <param name="stream">Readable source stream.</param>
    /// <param name="format">Notebook source format.</param>
    /// <param name="options">Limits, format-specific inputs and the report callback, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the import.</param>
    /// <returns>The imported notebook. Import diagnostics are on <see cref="JupyterDocument.Diagnostics"/>.</returns>
    public static async Task<JupyterDocument> LoadAsync(Stream stream, JupyterImportFormat format,
        JupyterImportOptions? options = null, CancellationToken cancellationToken = default) {
        JupyterImportOptions effective = (options ?? new JupyterImportOptions()).Snapshot(format);
        var elapsed = Stopwatch.StartNew();
        using var source = new JupyterInputStream(stream, effective.Limits.MaxInputBytes, cancellationToken);
        using MemoryStream input = CreateBuffer(stream);
        await source.CopyToAsync(input, CopyBufferSize, cancellationToken).ConfigureAwait(false);
        return Deliver(input.GetBuffer().AsMemory(0, (int)input.Length), format, effective, elapsed, cancellationToken);
    }

    private static JupyterDocument Deliver(ReadOnlyMemory<byte> input, JupyterImportFormat format,
        JupyterImportOptions options, Stopwatch elapsed, CancellationToken cancellationToken) =>
        OfficeReportDelivery.Run(options.OnReport, (out OfficeConversionReport report) => {
            OfficeConversionResult<JupyterDocument> imported = ImportFile(input, format, options, elapsed, cancellationToken);
            report = imported.Report;
            return imported.Value!;
        });

    private static OfficeConversionResult<JupyterDocument> ImportFile(ReadOnlyMemory<byte> input, JupyterImportFormat format,
        JupyterImportOptions options, Stopwatch elapsed, CancellationToken cancellationToken) =>
        OfficeInvalidFile.Read(OfficeLimitOwners.Jupyter, () => Import(input, format, options, elapsed, cancellationToken));

    private static OfficeConversionResult<JupyterDocument> Import(ReadOnlyMemory<byte> input, JupyterImportFormat format,
        JupyterImportOptions options, Stopwatch elapsed, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (input.Length > options.Limits.MaxInputBytes) throw JupyterInputStream.InputLimit(options.Limits.MaxInputBytes);
        if (input.Length >= 3 && input.Span[0] == 0xEF && input.Span[1] == 0xBB && input.Span[2] == 0xBF) input = input.Slice(3);
        var context = new JupyterImportContext(options, Label(format), cancellationToken);
        try {
            switch (format) {
                case JupyterImportFormat.PolyglotDib: JupyterScriptImporter.ReadDib(input, context); break;
                case JupyterImportFormat.JupytextPercent: JupyterScriptImporter.ReadJupytext(input, context); break;
                case JupyterImportFormat.Quarto: JupyterMarkupImporter.ReadQuarto(input, context); break;
                case JupyterImportFormat.MySTMarkdown: JupyterMarkupImporter.ReadMyST(input, context); break;
                case JupyterImportFormat.RMarkdown: JupyterMarkupImporter.ReadRMarkdown(input, context); break;
                case JupyterImportFormat.RNotebookHtml: RNotebookHtmlImporter.Read(input, context); break;
                case JupyterImportFormat.Deepnote: JupyterDeepnoteImporter.Read(input, context); break;
                case JupyterImportFormat.Zeppelin: JupyterZeppelinImporter.Read(input, context); break;
                case JupyterImportFormat.PowerShellScript: JupyterPowerShellScript.Read(input, context); break;
                default: throw new ArgumentOutOfRangeException(nameof(format));
            }
            return context.Complete(elapsed.Elapsed);
        } catch {
            context.Document.Dispose();
            throw;
        }
    }

    private static MemoryStream CreateBuffer(Stream stream) {
        // Seekable inputs are prevalidated by JupyterInputStream. Limit the initial allocation because
        // a stream can advertise more data than it delivers.
        long length = stream.CanSeek ? stream.Length - stream.Position : 0L;
        return new MemoryStream((int)Math.Min(Math.Max(0L, length), 1024 * 1024L));
    }

    private static string Label(JupyterImportFormat format) => format switch {
        JupyterImportFormat.PolyglotDib => ".NET Polyglot",
        JupyterImportFormat.JupytextPercent => "Jupytext percent script",
        JupyterImportFormat.Quarto => "Quarto",
        JupyterImportFormat.MySTMarkdown => "MyST Markdown",
        JupyterImportFormat.RMarkdown => "R Markdown",
        JupyterImportFormat.RNotebookHtml => "R Notebook HTML",
        JupyterImportFormat.Deepnote => "Deepnote",
        JupyterImportFormat.Zeppelin => "Apache Zeppelin",
        JupyterImportFormat.PowerShellScript => "PowerShell script",
        _ => throw new ArgumentOutOfRangeException(nameof(format))
    };
}
