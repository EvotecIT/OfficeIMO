using OfficeIMO.Access;

namespace OfficeIMO.Workflows;

public sealed partial class OfficeWorkflowRunner {
    private static bool IsAccessConversion(ValidatedRequest request) =>
        request.Registration == null && request.Route?.Id is "mdb-accdb" or "accdb-mdb";

    // CaptureAsync assigns temporary paths. Keep a read lease on the original database until publication.
    private static FileStream? OpenOfflineDatabaseSource(ValidatedRequest request) {
        if (!IsAccessConversion(request)) return null;
        if (request.OutputStream == null && request.FileConflict == OfficeFileConflictPolicy.Replace)
            throw new NotSupportedException("Access conversion requires a new output file.");
        if (request.InputStream != null) return null;
        string sidecar = Path.ChangeExtension(request.InputPath, request.Route!.Id == "mdb-accdb" ? ".ldb" : ".laccdb");
        if (File.Exists(sidecar)) throw new IOException("Close the Access database before converting it.");
        return File.OpenRead(request.InputPath);
    }

    private static (byte[] Bytes, OfficeWorkflowConversionEvidence Evidence) ConvertAccess(ValidatedRequest request,
        byte[] input, CancellationToken token) {
        bool toMdb = request.Route!.Id == "accdb-mdb";
        using var buffer = new MemoryStream(input, writable: false);
        var load = new AccessLoadOptions();
        load.MaxInputBytes = Math.Min(load.MaxInputBytes, request.Limits.MaximumInputBytes);
        using var source = AccessDocument.Load(buffer, load, token);
        if (source.Format != (toMdb ? AccessFileFormat.Accdb : AccessFileFormat.Mdb))
            throw new InvalidDataException("The selected conversion does not match the Access input format.");
        var save = new AccessSaveOptions { Format = toMdb ? AccessFileFormat.Mdb : AccessFileFormat.Accdb };
        save.MaxOutputBytes = Math.Min(save.MaxOutputBytes, request.Limits.MaximumOutputBytes);
        using var output = new MemoryStream();
        try {
            OfficeConversionReport report = source.Save(output, save, token);
            return (output.ToArray(), new OfficeWorkflowConversionEvidence(report));
        } catch (AccessOperationNotSupportedException error) {
            var report = new OfficeConversionReport(source.Profile.ToString(), error.Report.TargetProfile.ToString(),
                diagnostics: error.Report.Diagnostics.Select(d => new OfficeDiagnostic(d.Code,
                    OfficeDiagnosticSeverity.Error, d.Message, d.ObjectId?.ToString(), "Access", d.LossKind)));
            throw new WorkflowConversionFailureException(error, new OfficeWorkflowConversionEvidence(report));
        }
    }

    private static void ValidateAccessOutput(Stream stream, string extension, long limit, CancellationToken token) {
        var load = new AccessLoadOptions { AccessMode = DocumentAccessMode.ReadOnly };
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
