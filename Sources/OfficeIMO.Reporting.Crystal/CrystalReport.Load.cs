using System.Security.Cryptography;
using System.Text;
using OfficeIMO.Core.Internal;
using OfficeIMO.Internal;
using OfficeIMO.Legacy;

namespace OfficeIMO.Reporting.Crystal;

public static partial class CrystalReport {
    private const string Owner = "crystal";

    /// <summary>Loads a Crystal Reports file.</summary>
    /// <param name="path">The .rpt file.</param>
    /// <param name="options">Load settings, such as the format key and whether to use the saved data. Null uses the defaults.</param>
    /// <param name="cancellationToken">Cancels loading.</param>
    /// <remarks>No database connection is opened. Attach the rows with <see cref="ReportDocument.WithData"/>, or set <see cref="CrystalReportLoadOptions.UseSavedData"/>.</remarks>
    /// <exception cref="OfficeInvalidFileException">The file is damaged or is of another format.</exception>
    /// <exception cref="OfficeLimitExceededException">A configured input or content limit was exceeded.</exception>
    /// <exception cref="NotSupportedException">The file uses an unsupported report feature.</exception>
    /// <exception cref="ReportException">Encrypted content needs a format key or saved data was requested from a report with no saved rows.</exception>
    public static ReportDocument Load(string path, CrystalReportLoadOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        using var source = File.OpenRead(path);
        return Load(source, options, cancellationToken);
    }

    /// <summary>Loads a Crystal Reports file from the current stream position and leaves the stream open.</summary>
    /// <inheritdoc cref="Load(string, CrystalReportLoadOptions, CancellationToken)" path="/exception"/>
    public static ReportDocument Load(Stream stream, CrystalReportLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocument(Owner, options?.OnReport, () => {
        ArgumentNullException.ThrowIfNull(stream);
        cancellationToken.ThrowIfCancellationRequested();
        options ??= new CrystalReportLoadOptions();
        options.Validate();
        try {
            var (definition, rows) = LoadReport(stream, options.FormatKey, options.UseSavedData, options.MarginTwips,
                options.EffectiveLimits(), cancellationToken, options.SubstitutePrinterFonts, options.PaperTwips,
                options.ExpandOnDemandSubreports);
            return rows is null ? definition : definition.WithSavedRows(rows);
        } catch (ReportException error) when (error.GetBaseException() is ReportException { Code: "CRYSTAL_SUBREPORT_MISSING" } missing) {
            // A report that refers to a subreport the file does not contain is damaged, not unsupported.
            throw new OfficeInvalidFileException(Owner, "Invalid Crystal report content.", error, missing.Code, item: missing.Location);
        } catch (ReportException error) when (error.GetBaseException() is InvalidDataException or EndOfStreamException or DecoderFallbackException or System.Xml.XmlException) {
            throw new OfficeInvalidFileException(Owner, "Invalid Crystal report content.", error, error.Code, item: error.Location);
        } catch (ReportException error) when (error.Code is "CRYSTAL_DATA_UNSUPPORTED" or "CRYSTAL_SUBREPORT_UNSUPPORTED"
            or "CRYSTAL_SAVED_PARAMETER_REFRESH_REQUIRED" or "CRYSTAL_SAVED_READ_PASS_REFRESH_REQUIRED") {
            throw new NotSupportedException(error.Message, error);
        }
    });

    /// <summary>Asynchronously reads and loads a Crystal Reports file.</summary>
    /// <inheritdoc cref="Load(string, CrystalReportLoadOptions, CancellationToken)" path="/exception"/>
    public static async Task<ReportDocument> LoadAsync(string path, CrystalReportLoadOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        using var source = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read, 81920, useAsync: true);
        return await LoadAsync(source, options, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously reads and loads a Crystal Reports file from the current stream position. Leaves the stream open.</summary>
    /// <inheritdoc cref="Load(string, CrystalReportLoadOptions, CancellationToken)" path="/exception"/>
    public static async Task<ReportDocument> LoadAsync(Stream stream, CrystalReportLoadOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        cancellationToken.ThrowIfCancellationRequested();
        options = options?.Clone() ?? new CrystalReportLoadOptions();
        options.Validate();
        var limits = options.EffectiveLimits();
        byte[] bytes = await OfficeInvalidFile.ReadAsync(Owner, () => ReadBoundedAsync(stream, limits.InputByteBudget(), cancellationToken)).ConfigureAwait(false);
        using var buffer = new MemoryStream(bytes, writable: false);
        return Load(buffer, options, cancellationToken);
    }

    private static async Task<byte[]> ReadBoundedAsync(Stream source, int limit, CancellationToken token) {
        try {
            return await OfficeStreamReader.ReadRemainingBytesAsync(source, token, limit).ConfigureAwait(false);
        } catch (InvalidDataException error) when (OfficeStreamReader.IsSizeLimitException(error)) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.Office, nameof(CrystalReportLoadOptions.MaxInputBytes), limit,
                message: "Crystal input exceeds the configured byte limit.", innerException: error);
        }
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
