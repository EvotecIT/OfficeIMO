using OfficeIMO.Access;
using OfficeIMO.Internal;

namespace OfficeIMO.Workflows;

public sealed partial class OfficeWorkflowRunner {
    private static bool IsAccessConversion(ValidatedRequest request) =>
        request.Registration == null && request.Route?.Id is "mdb-accdb" or "accdb-mdb";

    private static ValidatedRequest PrepareAccessInput(ValidatedRequest request) {
        if (request.OutputStream == null && request.FileConflict == OfficeFileConflictPolicy.Replace)
            throw new NotSupportedException("Access conversion requires a new output file.");
        if (request.InputStream != null) return request;
        string path = request.InputPath;
        return request with {
            // From here on the stream supplies the input, and the path can become that of a snapshot.
            OpenLocalInput = null,
            InputStream = new OfficeWorkflowStreamInput(Path.GetFileName(path), token => {
                token.ThrowIfCancellationRequested();
                return Task.FromResult<Stream>(request.OpenLocalInput?.Invoke(path) ?? AccessDocument.OpenRegularInput(path, token));
            })
        };
    }

    // Open the selected provider before inspecting a local sidecar. Retain its scope through publication.
    private sealed class OfflineAccessGuard(string source, Stream lease) : IDisposable {
        internal static async Task<OfflineAccessGuard?> OpenAsync(ValidatedRequest request, CancellationToken token) {
            if (OfficeStorageIdentity.GetLocalPath(request.InputPath) is not { } path) return null;
            Stream lease = await request.InputStream!.OpenRead(token).ConfigureAwait(false);
            try {
                var guard = new OfflineAccessGuard(path, lease);
                guard.CheckSource();
                return guard;
            } catch {
                lease.Dispose();
                throw;
            }
        }

        public void Dispose() => lease.Dispose();
        internal void CheckSource() {
            AccessDocument.EnsureOfflineAccessSource(source);
            if (lease is FileStream file && OfficePathIdentity.SupportsPhysicalIdentity &&
                !OfficePathIdentity.AreIdentitiesEquivalent(OfficePathIdentity.GetMetadata(source).Identity,
                    OfficePathIdentity.GetMetadata(source, file.SafeFileHandle).Identity))
                throw new IOException("The Access input changed while held for conversion.");
        }
    }

    private sealed class AccessPublicationGuard(IOfficePublicationGuard? host, OfflineAccessGuard? source) : IOfficePublicationGuard {
        public async Task<bool> CanPublishAsync(string path, bool isDirectory, CancellationToken token) {
            if (host != null && !await host.CanPublishAsync(path, isDirectory, token).ConfigureAwait(false)) return false;
            source?.CheckSource();
            if (OfficeStorageIdentity.GetLocalPath(path) is { } destination)
                AccessDocument.EnsureOfflineAccessSource(destination);
            return true;
        }
    }

    private static (byte[] Bytes, OfficeWorkflowConversionEvidence Evidence) ConvertAccess(ValidatedRequest request,
        byte[] input, CancellationToken token) {
        bool toMdb = request.Route!.Id == "accdb-mdb";
        using var buffer = new MemoryStream(input, writable: false);
        var load = new AccessLoadOptions();
        load.MaxInputBytes = Math.Min(load.MaxInputBytes, request.Limits.MaxInputBytes);
        using var source = AccessDocument.Load(buffer, load, token);
        if (source.Format != (toMdb ? AccessFileFormat.Accdb : AccessFileFormat.Mdb))
            throw new InvalidDataException("The selected conversion does not match the Access input format.");
        var save = new AccessSaveOptions { Format = toMdb ? AccessFileFormat.Mdb : AccessFileFormat.Accdb };
        save.MaxOutputBytes = Math.Min(save.MaxOutputBytes, request.Limits.MaxOutputBytes);
        using var output = new MemoryStream();
        try {
            OfficeConversionReport report = source.Save(output, save, token);
            return (output.ToArray(), new OfficeWorkflowConversionEvidence(report));
        } catch (AccessOperationNotSupportedException error) {
            var report = new OfficeConversionReport(source.Profile.ToString(), error.Report.TargetProfile.ToString(),
                diagnostics: error.Report.Diagnostics.Select(d => new OfficeDiagnostic(d.Code,
                    OfficeDiagnosticSeverity.Error, d.Message, d.Location, "Access", d.LossKind)));
            throw new WorkflowConversionFailureException(error, new OfficeWorkflowConversionEvidence(report));
        }
    }

    private static void ValidateAccessOutput(Stream stream, string extension, long limit, CancellationToken token) {
        var load = new AccessLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly };
        load.MaxInputBytes = Math.Min(load.MaxInputBytes, limit);
        using var reopened = AccessDocument.Load(stream, load, token);
        if (reopened.Profile != (extension == ".mdb" ? AccessFormatProfile.Jet4 : AccessFormatProfile.Ace12) ||
            reopened.CatalogStatus != AccessCatalogStatus.Decoded)
            throw new InvalidDataException("The generated database does not match the target Access profile.");
        foreach (var table in reopened.Tables) {
            using var reader = table.OpenDataReader(token);
            while (reader.Read()) {
                for (int i = 0; i < reader.FieldCount; i++) _ = reader.GetValue(i);
            }
        }
    }
}
