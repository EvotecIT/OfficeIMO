using System.Security.Cryptography;
using System.Text;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Reporting.Crystal;

public static partial class CrystalReportImport {
    /// <summary>Loads a native report from a file, optionally binding the embedded saved records.</summary>
    /// <remarks>No database connections are opened. Application data is required by default.</remarks>
    public static ReportDefinition Load(string path, CrystalReportOptions? options = null, bool useSavedData = false,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        using var source = File.OpenRead(path);
        return Load(source, options, useSavedData, cancellationToken);
    }

    /// <summary>Reads from the current stream position and leaves the caller's stream open.</summary>
    /// <remarks>Saved rows, when explicitly requested, belong to the definition. Do not bind replacement rows to that plan.</remarks>
    public static ReportDefinition Load(Stream source, CrystalReportOptions? options = null, bool useSavedData = false,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        cancellationToken.ThrowIfCancellationRequested();
        options ??= new CrystalReportOptions();
        options.Validate();
        try {
            var (definition, rows) = LoadReport(source, options.FormatKey, useSavedData, options.DefaultMarginTwips,
                options.Limits, cancellationToken, options.UsePortablePrinterFonts, options.DefaultPaperTwips);
            return rows is null ? definition : definition.WithSavedRows(rows);
        } catch (NotSupportedException error) {
            throw new ReportException("CRYSTAL_PROFILE_UNSUPPORTED", "Report", "Unsupported Crystal report profile.", error);
        } catch (Exception error) when (error is InvalidDataException or EndOfStreamException) {
            throw new ReportException("CRYSTAL_INPUT_INVALID", "Report", "Invalid Crystal report content.", error);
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
