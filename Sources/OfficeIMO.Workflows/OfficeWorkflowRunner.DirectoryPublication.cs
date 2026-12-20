using OfficeIMO.Core.Internal;
using OfficeIMO.Internal;
using System.Security.Cryptography;
using System.Text;

namespace OfficeIMO.Workflows;

public sealed partial class OfficeWorkflowRunner {
    private static async Task<string> PublishDirectoryAsync(
        string stagingDirectory,
        string requestedDirectory,
        OfficeFileConflictPolicy policy,
        ICollection<OfficeDiagnostic> diagnostics,
        CancellationToken cancellationToken,
        IOfficePublicationGuard? guard = null) {
        cancellationToken.ThrowIfCancellationRequested();
        switch (policy) {
            case OfficeFileConflictPolicy.Fail:
                await EnsurePublicationAllowedAsync(guard, requestedDirectory, true, cancellationToken).ConfigureAwait(false);
                cancellationToken.ThrowIfCancellationRequested();
                OfficeFileCommit.MoveDirectory(stagingDirectory, requestedDirectory);
                return requestedDirectory;
            case OfficeFileConflictPolicy.Rename:
                for (int suffix = 0; suffix < 10_000; suffix++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    string candidate = suffix == 0 ? requestedDirectory : AddDirectorySuffix(requestedDirectory, suffix);
                    if (!await CanPublishAsync(guard, candidate, true, cancellationToken).ConfigureAwait(false)) continue;
                    try {
                        OfficeFileCommit.MoveDirectory(stagingDirectory, candidate);
                        return candidate;
                    } catch (IOException) when (Directory.Exists(candidate) || File.Exists(candidate)) {
                        // A concurrent request owns this path. Try the next deterministic suffix.
                    }
                }
                throw new IOException("No available numbered output directory could be reserved.");
            case OfficeFileConflictPolicy.Replace:
                return await ReplaceDirectoryAsync(stagingDirectory, requestedDirectory, diagnostics, cancellationToken, guard).ConfigureAwait(false);
            default:
                throw new ArgumentOutOfRangeException(nameof(policy));
        }
    }

    private static async Task<string> ReplaceDirectoryAsync(
        string stagingDirectory,
        string requestedDirectory,
        ICollection<OfficeDiagnostic> diagnostics,
        CancellationToken cancellationToken,
        IOfficePublicationGuard? guard) {
        using FileStream publicationLock = await AcquireDirectoryPublicationLockAsync(requestedDirectory, cancellationToken)
            .ConfigureAwait(false);
        cancellationToken.ThrowIfCancellationRequested();
        await EnsurePublicationAllowedAsync(guard, requestedDirectory, true, cancellationToken).ConfigureAwait(false);
        RecoverInterruptedDirectoryReplacement(requestedDirectory, diagnostics);

        if (File.Exists(requestedDirectory)) {
            throw new IOException("A file already occupies the requested output directory path.");
        }
        if (!Directory.Exists(requestedDirectory)) {
            cancellationToken.ThrowIfCancellationRequested();
            OfficeFileCommit.MoveDirectory(stagingDirectory, requestedDirectory);
            return requestedDirectory;
        }

        string transactionId = Guid.NewGuid().ToString("N");
        string recoveryDirectory = requestedDirectory + ".officeimo-recovery-" + transactionId;
        string ownershipMarker = CreateDirectoryPublicationOwnershipMarker(requestedDirectory, transactionId);
        try {
            cancellationToken.ThrowIfCancellationRequested();
            OfficeFileCommit.MoveDirectory(requestedDirectory, recoveryDirectory);
        } catch (Exception exception) when (exception is not OutOfMemoryException and not StackOverflowException) {
            TryDeleteFile(ownershipMarker);
            throw;
        }
        try {
            cancellationToken.ThrowIfCancellationRequested();
            OfficeFileCommit.MoveDirectory(stagingDirectory, requestedDirectory);
        } catch (Exception publicationException) when (publicationException is not OutOfMemoryException and not StackOverflowException) {
            try {
                OfficeFileCommit.MoveDirectory(recoveryDirectory, requestedDirectory);
                TryDeleteFile(ownershipMarker);
            } catch (Exception rollbackException) when (rollbackException is not OutOfMemoryException and not StackOverflowException) {
                throw new DirectoryPublicationRecoveryException(
                    "The new output could not be published and the previous output could not be restored automatically.",
                    requestedDirectory,
                    [recoveryDirectory],
                    new AggregateException(publicationException, rollbackException));
            }
            throw;
        }

        Exception? publicationStateFailure = TryMarkDirectoryPublicationPublished(requestedDirectory, transactionId);
        string retiredDirectory = requestedDirectory + ".officeimo-retired-" + transactionId;
        try {
            OfficeFileCommit.MoveDirectory(recoveryDirectory, retiredDirectory);
        } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) {
            if (publicationStateFailure is not null) {
                Exception? cleanupFailure = TryDeleteDirectory(recoveryDirectory);
                if (cleanupFailure is null) {
                    TryDeleteFile(ownershipMarker);
                    return requestedDirectory;
                }
                exception = new AggregateException(exception, publicationStateFailure, cleanupFailure);
            }
            diagnostics.Add(WorkflowDiagnostics.Create(
                "PreviousOutputRetained",
                "The new output was published, but the previous output could not be retired automatically.",
                OfficeDiagnosticSeverity.Warning,
                "publish",
                new Dictionary<string, string>(StringComparer.Ordinal) {
                    ["destination"] = requestedDirectory,
                    ["recoveryPaths"] = recoveryDirectory,
                    ["exceptionType"] = exception.GetType().Name
                }));
            return requestedDirectory;
        }
        Exception? retirementCleanupFailure = TryDeleteDirectory(retiredDirectory);
        if (retirementCleanupFailure is not null) {
            diagnostics.Add(CreateRetainedOutputDiagnostic(requestedDirectory, retiredDirectory, retirementCleanupFailure));
        } else {
            TryDeleteFile(ownershipMarker);
        }
        return requestedDirectory;
    }

    private static void RecoverInterruptedDirectoryReplacement(
        string requestedDirectory,
        ICollection<OfficeDiagnostic> diagnostics) {
        string parent = Path.GetDirectoryName(requestedDirectory)!;
        string destinationName = Path.GetFileName(requestedDirectory);
        string recoveryPrefix = destinationName + ".officeimo-recovery-";
        string retiredPrefix = destinationName + ".officeimo-retired-";
        StringComparison pathComparison = OfficeWorkflowPathIdentity.GetComparison(parent);
        StringComparer pathComparer = OfficeWorkflowPathIdentity.GetComparer(parent);
        foreach (string retiredDirectory in Directory
            .EnumerateDirectories(parent, "*", SearchOption.TopDirectoryOnly)
            .Where(path => IsOwnedPublicationDirectory(requestedDirectory, path, retiredPrefix, pathComparison))
            .OrderBy(static path => path, pathComparer)
            .ThenBy(static path => path, StringComparer.Ordinal)) {
            Exception? cleanupFailure = TryDeleteDirectory(retiredDirectory);
            if (cleanupFailure is not null) {
                diagnostics.Add(CreateRetainedOutputDiagnostic(requestedDirectory, retiredDirectory, cleanupFailure));
            } else {
                TryDeleteFile(GetDirectoryPublicationOwnershipMarker(requestedDirectory, GetPublicationTransactionId(retiredDirectory)));
            }
        }

        string[] recoveryDirectories = Directory
            .EnumerateDirectories(parent, "*", SearchOption.TopDirectoryOnly)
            .Where(path => IsOwnedPublicationDirectory(requestedDirectory, path, recoveryPrefix, pathComparison))
            .OrderBy(static path => path, pathComparer)
            .ThenBy(static path => path, StringComparer.Ordinal)
            .ToArray();
        if (recoveryDirectories.Length == 0) return;

        bool destinationExists = Directory.Exists(requestedDirectory) || File.Exists(requestedDirectory);
        if (destinationExists) {
            foreach (string recoveryDirectory in recoveryDirectories.Where(path =>
                         TryGetDirectoryPublicationState(requestedDirectory, path, pathComparison, out DirectoryPublicationState state) &&
                         state == DirectoryPublicationState.Published)) {
                RetryPublishedRecoveryRetirement(requestedDirectory, recoveryDirectory, diagnostics);
            }
            recoveryDirectories = recoveryDirectories
                .Where(Directory.Exists)
                .ToArray();
            if (recoveryDirectories.Length == 0) return;
        }

        if (!destinationExists && recoveryDirectories.Length == 1) {
            string ownershipMarker = GetDirectoryPublicationOwnershipMarker(
                requestedDirectory,
                GetPublicationTransactionId(recoveryDirectories[0]));
            OfficeFileCommit.MoveDirectory(recoveryDirectories[0], requestedDirectory);
            TryDeleteFile(ownershipMarker);
            return;
        }

        throw new DirectoryPublicationRecoveryException(
            "A prior interrupted output replacement requires recovery before this destination can be replaced.",
            requestedDirectory,
            recoveryDirectories);
    }

    private static bool IsOwnedPublicationDirectory(
        string requestedDirectory,
        string path,
        string prefix,
        StringComparison comparison) {
        string name = Path.GetFileName(path);
        if (!name.StartsWith(prefix, comparison)) return false;
        string suffix = name.Substring(prefix.Length);
        if (suffix.Length != 32 || !Guid.TryParseExact(suffix, "N", out _)) return false;
        try {
            return TryGetDirectoryPublicationState(requestedDirectory, path, comparison, out _);
        } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) {
            return false;
        }
    }

    internal static string CreateDirectoryPublicationOwnershipMarker(string requestedDirectory, string transactionId) {
        if (!Guid.TryParseExact(transactionId, "N", out _)) {
            throw new ArgumentException("Directory publication transaction id must be a 32-character GUID.", nameof(transactionId));
        }
        string markerPath = GetDirectoryPublicationOwnershipMarker(requestedDirectory, transactionId);
        using var stream = new FileStream(markerPath, FileMode.CreateNew, FileAccess.Write, FileShare.None);
        using var writer = new StreamWriter(stream, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));
        writer.Write(GetDirectoryPublicationOwnershipContents(requestedDirectory, transactionId, DirectoryPublicationState.Prepared));
        return markerPath;
    }

    internal static void MarkDirectoryPublicationPublished(string requestedDirectory, string transactionId) {
        Exception? failure = TryMarkDirectoryPublicationPublished(requestedDirectory, transactionId);
        if (failure is not null) throw failure;
    }

    private static Exception? TryMarkDirectoryPublicationPublished(string requestedDirectory, string transactionId) {
        string markerPath = GetDirectoryPublicationOwnershipMarker(requestedDirectory, transactionId);
        string nextMarkerPath = markerPath + ".next";
        try {
            File.WriteAllText(
                nextMarkerPath,
                GetDirectoryPublicationOwnershipContents(requestedDirectory, transactionId, DirectoryPublicationState.Published),
                new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));
            OfficeIMO.Core.Internal.OfficeFileCommit.CommitTemporaryFileAtomically(nextMarkerPath, markerPath);
            return null;
        } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) {
            return exception;
        } finally {
            TryDeleteFile(nextMarkerPath);
        }
    }

    private static string GetDirectoryPublicationOwnershipMarker(string requestedDirectory, string transactionId) =>
        requestedDirectory + ".officeimo-publication-" + transactionId + ".owner";

    private static string GetDirectoryPublicationOwnershipContents(
        string requestedDirectory,
        string transactionId,
        DirectoryPublicationState state) =>
        "OfficeIMO.Workflows.DirectoryPublication.v2\n" +
        Path.GetFullPath(requestedDirectory) + "\n" +
        transactionId + "\n" +
        (state == DirectoryPublicationState.Published ? "published" : "prepared");

    private static bool TryGetDirectoryPublicationState(
        string requestedDirectory,
        string publicationDirectory,
        StringComparison comparison,
        out DirectoryPublicationState state) {
        state = DirectoryPublicationState.Prepared;
        string transactionId = GetPublicationTransactionId(publicationDirectory);
        string markerPath = GetDirectoryPublicationOwnershipMarker(requestedDirectory, transactionId);
        if (!File.Exists(markerPath) || new FileInfo(markerPath).Length > 4096L) return false;
        string contents = File.ReadAllText(markerPath, Encoding.UTF8);
        if (string.Equals(
                contents,
                GetDirectoryPublicationOwnershipContents(requestedDirectory, transactionId, DirectoryPublicationState.Published),
                comparison)) {
            state = DirectoryPublicationState.Published;
            return true;
        }
        if (string.Equals(
                contents,
                GetDirectoryPublicationOwnershipContents(requestedDirectory, transactionId, DirectoryPublicationState.Prepared),
                comparison)) {
            return true;
        }
        string legacyContents = "OfficeIMO.Workflows.DirectoryPublication.v1\n" + Path.GetFullPath(requestedDirectory) + "\n" + transactionId;
        return string.Equals(contents, legacyContents, comparison);
    }

    private static void RetryPublishedRecoveryRetirement(
        string requestedDirectory,
        string recoveryDirectory,
        ICollection<OfficeDiagnostic> diagnostics) {
        string transactionId = GetPublicationTransactionId(recoveryDirectory);
        string retiredDirectory = requestedDirectory + ".officeimo-retired-" + transactionId;
        try {
            OfficeFileCommit.MoveDirectory(recoveryDirectory, retiredDirectory);
        } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) {
            Exception? cleanupFailure = TryDeleteDirectory(recoveryDirectory);
            if (cleanupFailure is not null) {
                diagnostics.Add(CreateRetainedOutputDiagnostic(
                    requestedDirectory,
                    recoveryDirectory,
                    new AggregateException(exception, cleanupFailure)));
            } else {
                TryDeleteFile(GetDirectoryPublicationOwnershipMarker(requestedDirectory, transactionId));
            }
            return;
        }

        Exception? retiredCleanupFailure = TryDeleteDirectory(retiredDirectory);
        if (retiredCleanupFailure is not null) {
            diagnostics.Add(CreateRetainedOutputDiagnostic(requestedDirectory, retiredDirectory, retiredCleanupFailure));
        } else {
            TryDeleteFile(GetDirectoryPublicationOwnershipMarker(requestedDirectory, transactionId));
        }
    }

    private static string GetPublicationTransactionId(string publicationDirectory) =>
        Path.GetFileName(publicationDirectory).Substring(Path.GetFileName(publicationDirectory).Length - 32);

    private static void TryDeleteFile(string path) {
        try {
            if (File.Exists(path)) File.Delete(path);
        } catch (IOException) {
            // A leftover marker is inert without its matching transaction directory.
        } catch (UnauthorizedAccessException) {
            // A leftover marker is inert without its matching transaction directory.
        }
    }

    private static OfficeDiagnostic CreateRetainedOutputDiagnostic(
        string requestedDirectory,
        string retainedDirectory,
        Exception exception) => WorkflowDiagnostics.Create(
            "PreviousOutputRetained",
            "The new output is available, but a retired previous output remains and will be retried during the next replacement.",
            OfficeDiagnosticSeverity.Warning,
            "publish",
            new Dictionary<string, string>(StringComparer.Ordinal) {
                ["destination"] = requestedDirectory,
                ["recoveryPaths"] = retainedDirectory,
                ["exceptionType"] = exception.GetType().Name
            });

    private static async Task<FileStream> AcquireDirectoryPublicationLockAsync(
        string requestedDirectory,
        CancellationToken cancellationToken) {
        string lockRoot = Path.Combine(Path.GetTempPath(), "OfficeIMO", "directory-publication-locks");
        Directory.CreateDirectory(lockRoot);
        string identity = OfficeWorkflowPathIdentity.NormalizeDirectoryEntry(requestedDirectory);
        string lockName = OfficeRuntimeCompatibility.ToHexString(OfficeRuntimeCompatibility.HashSha256(Encoding.UTF8.GetBytes(identity))) + ".lock";
        string lockPath = Path.Combine(lockRoot, lockName);
        DateTime deadline = DateTime.UtcNow.AddSeconds(30D);

        while (true) {
            cancellationToken.ThrowIfCancellationRequested();
            try {
                return new FileStream(lockPath, FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.None, 1, FileOptions.Asynchronous);
            } catch (IOException) when (DateTime.UtcNow < deadline) {
                await Task.Delay(25, cancellationToken).ConfigureAwait(false);
            }
        }
    }

    private static IReadOnlyDictionary<string, string> CreateFailureDetails(Exception exception) {
        var details = new Dictionary<string, string>(StringComparer.Ordinal) {
            ["exceptionType"] = exception.GetType().Name
        };
        if (exception is OfficeIMO.Pdf.PdfMutationBlockedException blocked) {
            details["pdfOperation"] = blocked.Plan.Operation.ToString();
            details["pdfBlockerCodes"] = string.Join(",", blocked.Plan.BlockerCodes);
        }
        if (exception is DirectoryPublicationRecoveryException recoveryException) {
            details["destination"] = recoveryException.Destination;
            details["recoveryPaths"] = string.Join(Path.PathSeparator.ToString(), recoveryException.RecoveryPaths);
        }
        return details;
    }

    private static string AddDirectorySuffix(string path, int suffix) =>
        path.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar) +
        " (" + suffix.ToString(System.Globalization.CultureInfo.InvariantCulture) + ")";

    private static Exception? TryDeleteDirectory(string path) {
        try {
            if (Directory.Exists(path)) Directory.Delete(path, recursive: true);
            return null;
        } catch (IOException exception) {
            return exception;
        } catch (UnauthorizedAccessException exception) {
            return exception;
        }
    }

    private enum DirectoryPublicationState {
        Prepared,
        Published
    }

    private sealed class DirectoryPublicationRecoveryException : IOException {
        internal DirectoryPublicationRecoveryException(
            string message,
            string destination,
            IReadOnlyList<string> recoveryPaths,
            Exception? innerException = null)
            : base(message + " Destination: '" + destination + "'. Recovery path(s): " + string.Join(", ", recoveryPaths.Select(static path => "'" + path + "'")) + ".", innerException) {
            Destination = destination;
            RecoveryPaths = recoveryPaths.ToArray();
        }

        internal string Destination { get; }
        internal IReadOnlyList<string> RecoveryPaths { get; }
    }
}
