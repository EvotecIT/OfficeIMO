using System.Security.Cryptography;
using System.Text;
using OfficeIMO.Core.Internal;
using OfficeIMO.Legacy;

namespace OfficeIMO.Reporting.Crystal;

public static partial class CrystalReport {
    /// <summary>Loads a Crystal Reports file.</summary>
    /// <param name="path">The .rpt file.</param>
    /// <param name="options">Load settings, such as the format key and whether to use the saved data. Null uses the defaults.</param>
    /// <param name="cancellationToken">Cancels loading.</param>
    /// <remarks>No database connection is opened. Attach the rows with <see cref="ReportDocument.WithData"/>, or set <see cref="CrystalReportLoadOptions.UseSavedData"/>.</remarks>
    /// <exception cref="ReportException">The file is not a supported report, or it is encrypted and no format key was supplied.</exception>
    public static ReportDocument Load(string path, CrystalReportLoadOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        using var source = File.OpenRead(path);
        return Load(source, options, cancellationToken);
    }

    /// <summary>Loads a Crystal Reports file from the current stream position and leaves the stream open.</summary>
    /// <exception cref="ReportException">The stream is not a supported report, or it is encrypted and no format key was supplied.</exception>
    public static ReportDocument Load(Stream stream, CrystalReportLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadValue("Crystal", options?.OnReport, () => {
        ArgumentNullException.ThrowIfNull(stream);
        cancellationToken.ThrowIfCancellationRequested();
        options ??= new CrystalReportLoadOptions();
        options.Validate();
        return ReadNative(() => {
            var (definition, rows) = LoadReport(stream, options.FormatKey, options.UseSavedData, options.MarginTwips,
                options.EffectiveLimits(), cancellationToken, options.SubstitutePrinterFonts, options.PaperTwips);
            return rows is null ? definition : definition.WithSavedRows(rows);
        });
    });

    /// <summary>Asynchronously reads and loads a Crystal Reports file.</summary>
    /// <exception cref="ReportException">The file is not a supported report, or it is encrypted and no format key was supplied.</exception>
    public static async Task<ReportDocument> LoadAsync(string path, CrystalReportLoadOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        using var source = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read, 81920, useAsync: true);
        return await LoadAsync(source, options, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously reads and loads a Crystal Reports file from the current stream position. Leaves the stream open.</summary>
    /// <exception cref="ReportException">The stream is not a supported report, or it is encrypted and no format key was supplied.</exception>
    public static async Task<ReportDocument> LoadAsync(Stream stream, CrystalReportLoadOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        var limits = (options ?? new CrystalReportLoadOptions()).EffectiveLimits();
        // One byte over the limit is enough for the loader to report the file as too large.
        byte[] bytes = await ReadBoundedAsync(stream, limits.InputByteBudget(), cancellationToken).ConfigureAwait(false);
        using var buffer = new MemoryStream(bytes, writable: false);
        return Load(buffer, options, cancellationToken);
    }

    private static async Task<byte[]> ReadBoundedAsync(Stream source, int limit, CancellationToken token) {
        using var output = new MemoryStream();
        var buffer = new byte[81920];
        int read;
        while (output.Length <= limit && (read = await source.ReadAsync(buffer, 0, buffer.Length, token).ConfigureAwait(false)) != 0) {
            output.Write(buffer, 0, read);
        }
        return output.ToArray();
    }

    // Hash the decoded root and framed supporting streams in ordinal order. Keep prompts, subreports,
    // the saved catalog and print resources. Do not read saved row bodies during inspection.
    private static string Fingerprint(OfficeCompoundFileReader.ReadSession compound, string rootHash, CancellationToken token) {
        using var manifest = new MemoryStream();
        using var writer = new BinaryWriter(manifest, Encoding.UTF8, leaveOpen: true);
        writer.Write(rootHash);
        var buffer = new byte[81920];
        foreach (var entry in compound.Entries.Where(item => item.IsStream && !item.IsFallback)
                     .OrderBy(item => item.Path, StringComparer.Ordinal)) {
            token.ThrowIfCancellationRequested();
            string path = entry.Path;
            string name = path.Substring(path.LastIndexOf('/') + 1);
            if (path.Equals("Contents", StringComparison.OrdinalIgnoreCase)
                || name.Equals("ReportInfo", StringComparison.OrdinalIgnoreCase)
                || name.StartsWith("SavedRecordsStream ", StringComparison.OrdinalIgnoreCase)
                || name.StartsWith("MemoValuesStream ", StringComparison.OrdinalIgnoreCase)
                || name.StartsWith("FormulaRecordsStream ", StringComparison.OrdinalIgnoreCase)) continue;
            writer.Write(path);
            using var stream = compound.OpenStream(path);
            using var hash = SHA256.Create();
            int size;
            while ((size = stream.Read(buffer, 0, buffer.Length)) != 0) {
                token.ThrowIfCancellationRequested();
                hash.TransformBlock(buffer, 0, size, buffer, 0);
            }
            hash.TransformFinalBlock(Array.Empty<byte>(), 0, 0);
            writer.Write(hash.Hash!);
        }
        writer.Flush();
        return GetSha256(manifest.ToArray());
    }
}
