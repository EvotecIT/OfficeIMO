using System.Security.Cryptography;
using System.Text;
using OfficeIMO.Access;
using OfficeIMO.Core.Internal;
using OfficeIMO.Tool.Commands.Access;
using OfficeIMO.Tool.Commands.Reader;
using OfficeIMO.Workflows;

namespace OfficeIMO.Tool.Agent;

internal sealed record AgentAccessEdit(AccessEditResult Result, string OutputPath, string PreviewToken);
internal sealed record AgentAccessExport(string SourceSha256, string OutputPath, long RowsWritten,
    IReadOnlyList<string> Notes) {
    public int AttachmentsWritten { get; internal set; }
}

internal sealed partial class OfficeImoAgentService {
    internal Task<AgentAccessEdit> EditAccessAsync(string path, string outputPath, string editsJson,
        string? previewToken, CancellationToken token) =>
        AccessOutputAsync<AgentAccessEdit>(path, outputPath, directory: false, new AccessLoadOptions(), (document, destination) => {
            EnsureNotLocked(destination);
            var result = AccessRowBatch.Apply(document, editsJson, destination, token);
            string key = Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(
                string.Join("\0", path, destination, result.SourceSha256, editsJson))));
            if (previewToken != null && !string.Equals(key, previewToken, StringComparison.Ordinal))
                throw new AgentUsageException("The Access preview changed. Preview the current edits and source again.");
            return (new AgentAccessEdit(result with { Written = previewToken != null }, destination, key),
                previewToken == null ? null : (Action<string>)(stage => document.Save(stage, cancellationToken: token)));
        }, token);

    internal Task<AgentAccessExport> ExportAccessAsync(string path, string outputPath, string table,
        string? attachmentColumn, int maxRows, CancellationToken token) {
        if (maxRows is < 1 or > 100000 || string.IsNullOrWhiteSpace(table) ||
            (attachmentColumn != null && string.IsNullOrWhiteSpace(attachmentColumn)))
            throw new AgentUsageException("Select a local table, a nonempty optional attachment column and 1 to 100,000 rows.");
        var options = new AccessLoadOptions {
            AccessMode = OfficeDocumentAccessMode.ReadOnly, DecodeApplicationObjects = false, TableNames = [table]
        };
        var notes = new List<string>();
        return AccessOutputAsync<AgentAccessExport>(path, outputPath, attachmentColumn != null, options, (document, destination) => {
            var result = new AgentAccessExport(document.Inspection!.Sha256, destination,
                attachmentColumn == null ? document.Tables[table].RowCount : 0, notes);
            return (result, stage => {
                if (attachmentColumn != null) {
                    var report = document.Tables[table].ExportAttachments(attachmentColumn, stage,
                        maxRows, maxBytes: 64L * 1024 * 1024, cancellationToken: token);
                    result.AttachmentsWritten = report.Files.Count;
                } else {
                    var report = AccessTableExport.Save(document.Tables[table], stage, maxRows, token);
                    notes.AddRange(report.Diagnostics.Select(note => note.Message));
                }
            });
        }, token);
    }

    private async Task<T> AccessOutputAsync<T>(string path, string outputPath, bool directory, AccessLoadOptions options,
        Func<AccessDocument, string, (T Report, Action<string>? Write)> prepare, CancellationToken token) {
        try {
            string source = _pathPolicy.ResolveInput(path);
            string destination = _pathPolicy.ResolveOutput(outputPath);
            ReaderToolPathSafety.EnsureDistinctFile(source, destination);
            if (File.Exists(destination) || Directory.Exists(destination))
                throw new AgentUsageException("Choose a new Access output path.");
            var guard = new AgentConversionPublicationGuard(_pathPolicy, source);
            using var document = await AccessDocument.LoadAsync(source, options, _pathPolicy.OpenFile, token).ConfigureAwait(false);
            var (report, write) = prepare(document, destination);
            if (write == null) return report;
            async Task CheckOutputAsync() {
                if (!await guard.CanPublishAsync(destination, false, token).ConfigureAwait(false))
                    throw new UnauthorizedAccessException("The Access source or output permission changed.");
                document.ValidateSourceIdentity(token);
                if (options.AccessMode == OfficeDocumentAccessMode.ReadWrite) {
                    EnsureNotLocked(source);
                    EnsureNotLocked(destination);
                }
            }
            await CheckOutputAsync().ConfigureAwait(false);
            string staging = OfficeTemporaryDirectory.Create(".access-export-", Path.GetDirectoryName(destination)!);
            string identity = OfficeImoToolPathSafety.GetPhysicalIdentityKey(staging);
            try {
                string staged = Path.Combine(staging, directory ? "files" : "output" + Path.GetExtension(destination));
                write(staged);
                await CheckOutputAsync().ConfigureAwait(false);
                if (OfficeImoToolPathSafety.GetPhysicalIdentityKey(staging) != identity)
                    throw new UnauthorizedAccessException("The Access staging directory changed.");
                token.ThrowIfCancellationRequested();
                if (directory) OfficeFileCommit.CommitTemporaryDirectory(staged, destination);
                else OfficeFileCommit.CommitTemporaryFile(staged, destination, OfficeFileCommit.ConflictPolicy.FailIfExists);
                return report;
            } finally {
                if (Directory.Exists(staging) && OfficeImoToolPathSafety.GetPhysicalIdentityKey(staging) == identity)
                    Directory.Delete(staging, recursive: true);
            }
        } catch (Exception error) when (error is InvalidDataException or IOException or InvalidOperationException or ArgumentException) {
            throw new AgentUsageException(error.Message, error);
        }
    }

    // The edit is staged and then published, so the destination's lock file is checked here as well as by the save.
    private static void EnsureNotLocked(string path) {
        if (AccessDocument.IsLocked(path)) throw new IOException("The Access database has a lock file. Close the database before saving changes.");
    }
}
