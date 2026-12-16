using System.Diagnostics;
using System.Globalization;
using System.Text;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Jupyter.Import;

/// <summary>Projects PowerShell and Markdown notebook cells into a static PowerShell script.</summary>
/// <remarks>Import the generated script with <see cref="JupyterImportFormat.PowerShellScript"/> to recover the supported cells.
/// Conversion reads saved source and never invokes PowerShell.</remarks>
internal static partial class JupyterPowerShellScript {
    private const string TargetFormat = "PowerShell script";
    private const int PreambleLength = 3;
    private const int MaximumDiagnosticDetails = 4_096;
    private static readonly int MaximumScriptBytes = (int)JupyterLoadOptions.UntrustedDefaults.MaxInputBytes;
    private static readonly int MaximumScriptCells = JupyterLoadOptions.UntrustedDefaults.MaxCells;
    private static readonly Encoding ScriptEncoding = new UTF8Encoding(encoderShouldEmitUTF8Identifier: true, throwOnInvalidBytes: true);

    /// <summary>Returns the script text and any omissions or approximations.</summary>
    internal static OfficeConversionResult<string> Convert(JupyterDocument notebook, JupyterPowerShellExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(notebook);
        (OfficeConversionResult<string> converted, _) = ConvertCore(notebook, JupyterPowerShellExportOptions.CreateEffective(options), cancellationToken);
        return converted;
    }

    private static (OfficeConversionResult<string> Converted, byte[] Script) ConvertCore(JupyterDocument notebook,
        JupyterPowerShellExportOptions options, CancellationToken cancellationToken) {
        notebook.CheckDisposed();
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        var diagnostics = new List<OfficeDiagnostic>(notebook.Diagnostics.Take(MaximumDiagnosticDetails));
        if (notebook.Diagnostics.Count > diagnostics.Count) AddDiagnosticLimit(diagnostics);
        if (notebook.HasAdditionalSourceProperties || notebook.Metadata.Any(static entry => !IsNotebookLanguageMetadata(entry))) {
            AddDiagnostic(diagnostics, "notebook-powershell-notebook-metadata-omitted",
                "Notebook metadata and extension properties outside the PowerShell script profile were omitted.", "metadata");
        }

        var cells = new List<ScriptCell>();
        var reservedBoundaries = new HashSet<int>();
        string? defaultLanguage = notebook.Language;
        int sourceCharacters = 0;
        for (int i = 0; i < notebook.Cells.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            JupyterCell cell = notebook.Cells[i];
            if (!CanExport(cell, defaultLanguage, i, diagnostics)) continue;

            if (cells.Count == MaximumScriptCells) {
                throw JupyterParser.Limit(nameof(JupyterLoadOptions.MaxCells), cells.Count);
            }
            ReportCellLosses(cell, i, diagnostics);
            string source = cell.GetSource(MaximumScriptBytes - PreambleLength - sourceCharacters, out bool truncated);
            if (truncated) ThrowOutputLimit();
            sourceCharacters += source.Length;
            ReserveBoundaries(source, cell.Kind == JupyterCellKind.Markdown, reservedBoundaries, cancellationToken);
            cells.Add(new ScriptCell(cell.Kind, cell.Id, source));
        }

        int boundaryNumber = 0;
        while (reservedBoundaries.Contains(boundaryNumber)) boundaryNumber++;
        string marker = CellMarker(boundaryNumber);
        var script = new StringBuilder();
        script.Append(Header).Append(boundaryNumber.ToString(CultureInfo.InvariantCulture)).Append('\n');
        foreach (ScriptCell cell in cells) {
            cancellationToken.ThrowIfCancellationRequested();
            bool markdown = cell.Kind == JupyterCellKind.Markdown;
            script.Append(marker).Append(markdown ? "markdown " : "code ").Append(cell.Id).Append('\n');
            CheckOutputLength(script.Length);
            if (markdown) {
                WriteCommentedMarkdown(script, cell.Source, cancellationToken);
            } else {
                CheckOutputLength((long)script.Length + cell.Source.Length);
                script.Append(cell.Source);
            }
            script.Append('\n');
            CheckOutputLength(script.Length);
        }

        string content = script.ToString();
        CheckOutputLength(ScriptEncoding.GetByteCount(content));
        cancellationToken.ThrowIfCancellationRequested();
        var report = new OfficeConversionReport("Jupyter Notebook", TargetFormat, itemsWritten: cells.Count,
            elapsed: timer.Elapsed, diagnostics: diagnostics);
        if (options.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
        byte[] encoded = Encode(content);
        OfficeConversionFailures.Run(report, () => OfficeOutputBytes.Check(encoded, options));
        return (new OfficeConversionResult<string>(content, report), encoded);
    }

    /// <summary>Writes a UTF-8 PowerShell script with a byte-order mark and publishes it atomically.</summary>
    internal static OfficeConversionReport Save(JupyterDocument notebook, string path, JupyterPowerShellExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(notebook);
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        JupyterPowerShellExportOptions effective = JupyterPowerShellExportOptions.CreateEffective(options);
        (OfficeConversionResult<string> converted, byte[] script) = ConvertCore(notebook, effective, cancellationToken);
        return OfficeConversionOutput.Save(converted.Report, path, script, effective, cancellationToken);
    }

    /// <summary>Writes a UTF-8 PowerShell script with a byte-order mark and leaves the stream open.</summary>
    /// <remarks>A seekable destination is replaced and rewound.</remarks>
    internal static OfficeConversionReport Save(JupyterDocument notebook, Stream stream, JupyterPowerShellExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(notebook);
        ArgumentNullException.ThrowIfNull(stream);
        JupyterPowerShellExportOptions effective = JupyterPowerShellExportOptions.CreateEffective(options);
        (OfficeConversionResult<string> converted, byte[] script) = ConvertCore(notebook, effective, cancellationToken);
        return OfficeConversionOutput.Save(converted.Report, stream, script, effective, cancellationToken);
    }

    /// <summary>Asynchronously writes and publishes a UTF-8 PowerShell script with a byte-order mark.</summary>
    internal static async Task<OfficeConversionReport> SaveAsync(JupyterDocument notebook, string path, JupyterPowerShellExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(notebook);
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        JupyterPowerShellExportOptions effective = JupyterPowerShellExportOptions.CreateEffective(options);
        (OfficeConversionResult<string> converted, byte[] script) = ConvertCore(notebook, effective, cancellationToken);
        return await OfficeConversionOutput.SaveAsync(converted.Report, path, script, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes a UTF-8 PowerShell script with a byte-order mark and leaves the stream open.</summary>
    /// <remarks>A seekable destination is replaced and rewound.</remarks>
    internal static async Task<OfficeConversionReport> SaveAsync(JupyterDocument notebook, Stream stream, JupyterPowerShellExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(notebook);
        ArgumentNullException.ThrowIfNull(stream);
        JupyterPowerShellExportOptions effective = JupyterPowerShellExportOptions.CreateEffective(options);
        (OfficeConversionResult<string> converted, byte[] script) = ConvertCore(notebook, effective, cancellationToken);
        return await OfficeConversionOutput.SaveAsync(converted.Report, stream, script, effective, cancellationToken).ConfigureAwait(false);
    }

    private static byte[] Encode(string script) {
        byte[] bytes = new byte[ScriptEncoding.GetByteCount(script) + PreambleLength];
        bytes[0] = 0xEF;
        bytes[1] = 0xBB;
        bytes[2] = 0xBF;
        ScriptEncoding.GetBytes(script, 0, script.Length, bytes, PreambleLength);
        return bytes;
    }

    private static void CheckOutputLength(long count) {
        if (count > MaximumScriptBytes - PreambleLength) ThrowOutputLimit();
    }

    private static void ThrowOutputLimit() =>
        throw new InvalidDataException("The PowerShell script exceeds the 64 MiB output limit.");

    private readonly record struct ScriptCell(JupyterCellKind Kind, string Id, string Source);
}
