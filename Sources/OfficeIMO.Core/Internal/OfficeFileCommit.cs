using System.Runtime.InteropServices;
using System.Security.Cryptography;
using OfficeIMO.Internal;

namespace OfficeIMO.Core.Internal {
    /// <summary>
    /// Commits completed Office files without exposing a partially written destination.
    /// </summary>
    [System.ComponentModel.EditorBrowsable(System.ComponentModel.EditorBrowsableState.Never)]
    internal static partial class OfficeFileCommit {
        /// <summary>Controls whether an existing destination may be replaced.</summary>
        public enum ConflictPolicy {
            /// <summary>Fails when the destination already exists.</summary>
            FailIfExists,
            /// <summary>Atomically replaces the destination when it exists.</summary>
            Replace
        }

        /// <summary>
        /// Maps the public policy for a save that writes only to the path it was given. <see cref="OfficeFileConflictPolicy.Rename"/>
        /// needs a call that returns the written path, so it is rejected here.
        /// </summary>
        public static ConflictPolicy ForSave(OfficeFileConflictPolicy policy, string parameterName) => policy switch {
            OfficeFileConflictPolicy.Replace => ConflictPolicy.Replace,
            OfficeFileConflictPolicy.Fail => ConflictPolicy.FailIfExists,
            OfficeFileConflictPolicy.Rename => throw new ArgumentException(
                "FileConflict = Rename needs a call that returns the written path; this save writes only to the path it was given. Use Replace or Fail.",
                parameterName),
            _ => throw new ArgumentOutOfRangeException(parameterName, policy, "File conflict policy is not supported.")
        };

        /// <summary>
        /// Maps the policy and rejects a destination that already exists under <see cref="OfficeFileConflictPolicy.Fail"/>. Preparing a
        /// save can change the open document, such as removing invalidated signatures, so a save calls this first. The commit still
        /// refuses a file another writer creates in between.
        /// </summary>
        public static ConflictPolicy ForSave(OfficeFileConflictPolicy policy, string parameterName, string targetPath) {
            ConflictPolicy conflict = ForSave(policy, parameterName);
            if (conflict == ConflictPolicy.FailIfExists && File.Exists(targetPath))
                throw new IOException($"Destination file '{Path.GetFullPath(targetPath)}' already exists.");
            return conflict;
        }

        /// <summary>Produces a file in the destination directory and atomically commits it.</summary>
        public static void Write(string targetPath, Action<Stream> writer, ConflictPolicy conflictPolicy = ConflictPolicy.Replace) =>
            Write(targetPath, writer, CancellationToken.None, conflictPolicy);

        /// <summary>Stages a file and observes cancellation before atomically publishing the completed artifact.</summary>
        public static void Write(string targetPath, Action<Stream> writer, CancellationToken cancellationToken, ConflictPolicy conflictPolicy = ConflictPolicy.Replace) =>
            WriteCore(targetPath, writer, cancellationToken, conflictPolicy, requireAtomicReplacement: false);

        private static void WriteCore(string targetPath, Action<Stream> writer, CancellationToken cancellationToken,
            ConflictPolicy conflictPolicy, bool requireAtomicReplacement, Action<string>? beforePublish = null) {
            ArgumentNullException.ThrowIfNull(writer);

            cancellationToken.ThrowIfCancellationRequested();
            EnsureTargetDirectory(targetPath);
            string temporaryPath = string.Empty;
            try {
                using (var stream = CreateTemporaryFile(targetPath, FileOptions.None, out temporaryPath)) {
                    writer(stream);
                    cancellationToken.ThrowIfCancellationRequested();
                    stream.Flush();
                }

                cancellationToken.ThrowIfCancellationRequested();
                beforePublish?.Invoke(targetPath);
                CommitTemporaryFileCore(temporaryPath, targetPath, conflictPolicy,
                    allowNonAtomicReplacementFallback: !requireAtomicReplacement,
                    allowReadOnlyUnixDestination: false);
                temporaryPath = string.Empty;
            } finally {
                DeleteIfExists(temporaryPath);
            }
        }

        /// <summary>Atomically writes a completed byte array to a destination path.</summary>
        public static void WriteAllBytes(string targetPath, byte[] bytes, ConflictPolicy conflictPolicy = ConflictPolicy.Replace) {
            ArgumentNullException.ThrowIfNull(bytes);
            Write(targetPath, stream => stream.Write(bytes, 0, bytes.Length), conflictPolicy);
        }

        /// <summary>Writes completed bytes to a same-directory staging file for a later atomic commit.</summary>
        public static string StageAllBytes(string targetPath, byte[] bytes) =>
            StageAllBytesWithCancellation(targetPath, bytes, CancellationToken.None);

        /// <summary>Stages a complete sibling artifact and removes the stage if copying is cancelled.</summary>
        internal static string StageAllBytesWithCancellation(string targetPath, byte[] bytes, CancellationToken cancellationToken) {
            ArgumentNullException.ThrowIfNull(bytes);
            cancellationToken.ThrowIfCancellationRequested();
            EnsureTargetDirectory(targetPath);
            string fullTargetPath = GetFullTargetPath(targetPath);
            string temporaryPath = string.Empty;
            try {
                using (var stream = CreateTemporaryFile(fullTargetPath, FileOptions.None, out temporaryPath)) {
                    OfficeStreamWriter.CopyBytes(stream, bytes, cancellationToken);
                    stream.Flush();
                }

                cancellationToken.ThrowIfCancellationRequested();
                return temporaryPath;
            } catch {
                DeleteIfExists(temporaryPath);
                throw;
            }
        }

        /// <summary>Asynchronously writes a completed byte array and atomically commits it.</summary>
        public static async Task WriteAllBytesAsync(
            string targetPath,
            byte[] bytes,
            ConflictPolicy conflictPolicy = ConflictPolicy.Replace,
            CancellationToken cancellationToken = default) {
            ArgumentNullException.ThrowIfNull(bytes);

            EnsureTargetDirectory(targetPath);
            string temporaryPath = string.Empty;
            try {
                using (var stream = CreateTemporaryFile(targetPath, FileOptions.Asynchronous, out temporaryPath, 8192)) {
#if NET6_0_OR_GREATER
                    await stream.WriteAsync(bytes.AsMemory(), cancellationToken).ConfigureAwait(false);
#else
                    await stream.WriteAsync(bytes, 0, bytes.Length, cancellationToken).ConfigureAwait(false);
#endif
                    await stream.FlushAsync(cancellationToken).ConfigureAwait(false);
                }

                cancellationToken.ThrowIfCancellationRequested();
                CommitTemporaryFile(temporaryPath, targetPath, conflictPolicy);
                temporaryPath = string.Empty;
            } finally {
                DeleteIfExists(temporaryPath);
            }
        }

        /// <summary>Asynchronously writes completed bytes to a same-directory staging file.</summary>
        public static async Task<string> StageAllBytesAsync(
            string targetPath,
            byte[] bytes,
            CancellationToken cancellationToken = default) {
            ArgumentNullException.ThrowIfNull(bytes);
            cancellationToken.ThrowIfCancellationRequested();
            EnsureTargetDirectory(targetPath);
            string fullTargetPath = GetFullTargetPath(targetPath);
            string temporaryPath = string.Empty;
            try {
                using (var stream = CreateTemporaryFile(fullTargetPath, FileOptions.Asynchronous, out temporaryPath, 8192)) {
#if NET6_0_OR_GREATER
                    await stream.WriteAsync(bytes.AsMemory(), cancellationToken).ConfigureAwait(false);
#else
                    await stream.WriteAsync(bytes, 0, bytes.Length, cancellationToken).ConfigureAwait(false);
#endif
                    await stream.FlushAsync(cancellationToken).ConfigureAwait(false);
                }

                cancellationToken.ThrowIfCancellationRequested();
                return temporaryPath;
            } catch {
                DeleteIfExists(temporaryPath);
                throw;
            }
        }

        /// <summary>Produces a file directly, asynchronously flushes it, and atomically commits it.</summary>
        public static async Task WriteAsync(
            string targetPath,
            Action<Stream> writer,
            ConflictPolicy conflictPolicy = ConflictPolicy.Replace,
            CancellationToken cancellationToken = default) {
            ArgumentNullException.ThrowIfNull(writer);
            cancellationToken.ThrowIfCancellationRequested();
            EnsureTargetDirectory(targetPath);
            string temporaryPath = string.Empty;
            try {
                using (var stream = CreateTemporaryFile(targetPath, FileOptions.Asynchronous, out temporaryPath, 8192)) {
                    writer(stream);
                    cancellationToken.ThrowIfCancellationRequested();
                    await stream.FlushAsync(cancellationToken).ConfigureAwait(false);
                }

                cancellationToken.ThrowIfCancellationRequested();
                CommitTemporaryFile(temporaryPath, targetPath, conflictPolicy);
                temporaryPath = string.Empty;
            } finally {
                DeleteIfExists(temporaryPath);
            }
        }

        /// <summary>Produces a file asynchronously and atomically commits it.</summary>
        public static Task WriteAsync(
            string targetPath,
            Func<Stream, CancellationToken, Task> writer,
            ConflictPolicy conflictPolicy = ConflictPolicy.Replace,
            CancellationToken cancellationToken = default) =>
            WriteCoreAsync(targetPath, writer, conflictPolicy, cancellationToken, requireAtomicReplacement: false);

        private static async Task WriteCoreAsync(string targetPath, Func<Stream, CancellationToken, Task> writer,
            ConflictPolicy conflictPolicy, CancellationToken cancellationToken, bool requireAtomicReplacement) {
            ArgumentNullException.ThrowIfNull(writer);
            cancellationToken.ThrowIfCancellationRequested();
            EnsureTargetDirectory(targetPath);
            string temporaryPath = string.Empty;
            try {
                using (var stream = CreateTemporaryFile(targetPath, FileOptions.Asynchronous, out temporaryPath, 8192)) {
                    await writer(stream, cancellationToken).ConfigureAwait(false);
                    cancellationToken.ThrowIfCancellationRequested();
                    await stream.FlushAsync(cancellationToken).ConfigureAwait(false);
                }

                cancellationToken.ThrowIfCancellationRequested();
                CommitTemporaryFileCore(temporaryPath, targetPath, conflictPolicy,
                    allowNonAtomicReplacementFallback: !requireAtomicReplacement,
                    allowReadOnlyUnixDestination: false);
                temporaryPath = string.Empty;
            } finally {
                DeleteIfExists(temporaryPath);
            }
        }

        /// <summary>Creates a same-directory temporary path suitable for an atomic commit.</summary>
        public static string CreateTemporaryPath(string targetPath) {
            string fullTargetPath = GetFullTargetPath(targetPath);
            string? directory = Path.GetDirectoryName(fullTargetPath);
            if (string.IsNullOrEmpty(directory)) {
                directory = Directory.GetCurrentDirectory();
            }

            return Path.Combine(directory, $".officeimo-{Guid.NewGuid():N}.tmp");
        }

        /// <summary>Creates an owner-only same-directory staging file suitable for an atomic commit.</summary>
        public static FileStream CreateTemporaryFile(
            string targetPath,
            FileOptions options,
            out string temporaryPath,
            int bufferSize = 81920) {
            EnsureTargetDirectory(targetPath);
            temporaryPath = CreateTemporaryPath(targetPath);
            return OfficeTemporaryFile.CreateAtPath(temporaryPath, bufferSize, options);
        }

        /// <summary>Creates a same-directory staging path that preserves the destination extension.</summary>
        public static string CreateStagingPath(string targetPath) {
            string fullTargetPath = GetFullTargetPath(targetPath);
            string? directory = Path.GetDirectoryName(fullTargetPath);
            if (string.IsNullOrEmpty(directory)) directory = Directory.GetCurrentDirectory();

            string extension = Path.GetExtension(fullTargetPath);
            return Path.Combine(directory, $".officeimo-{Guid.NewGuid():N}{extension}");
        }

        /// <summary>Atomically publishes a completed staging directory to an absent sibling path.</summary>
        public static void CommitTemporaryDirectory(string temporaryPath, string targetPath) =>
            CommitTemporaryDirectoryCore(temporaryPath, targetPath, throwOnCollision: true);

        /// <summary>Publishes a complete Unix sibling file with its created permissions, without replacing an entry.</summary>
        /// <returns>False only when the file system lacks a supported atomic publication operation.</returns>
        internal static bool TryCommitCreatedUnixFileIfAbsent(string temporaryPath, string targetPath) {
            bool darwin = OfficePathIdentity.IsDarwinFileSystem;
            bool? published = darwin || RuntimeInformation.IsOSPlatform(OSPlatform.Linux)
                ? TryRenameUnixIfAbsent(temporaryPath, targetPath, darwin, treatLinkPermissionErrorAsUnsupported: false)
                : throw new PlatformNotSupportedException("Publishing a completed file without replacing its destination is unsupported on this platform.");
            if (published == false) throw new IOException($"Destination '{targetPath}' already exists.");
            return published == true;
        }

        /// <summary>Commits a completed temporary file to its destination.</summary>
        public static void CommitTemporaryFile(
            string temporaryPath,
            string targetPath,
            ConflictPolicy conflictPolicy = ConflictPolicy.Replace) {
            CommitTemporaryFileCore(temporaryPath, targetPath, conflictPolicy,
                allowNonAtomicReplacementFallback: true,
                allowReadOnlyUnixDestination: false);
        }

        /// <summary>
        /// Commits a completed temporary file without falling back to a replacement sequence that
        /// temporarily removes an existing destination pathname.
        /// </summary>
        public static void CommitTemporaryFileAtomically(
            string temporaryPath,
            string targetPath,
            ConflictPolicy conflictPolicy = ConflictPolicy.Replace) {
            CommitTemporaryFileCore(temporaryPath, targetPath, conflictPolicy,
                allowNonAtomicReplacementFallback: false,
                allowReadOnlyUnixDestination: false);
        }

        /// <summary>
        /// Atomically replaces a Unix destination whose inode is read-only when the caller owns a
        /// separate mutation lock and has already verified that the parent directory is writable.
        /// Windows destinations retain the ordinary read-only guard.
        /// </summary>
        internal static void CommitTemporaryFileAtomicallyForLockedMutation(
            string temporaryPath,
            string targetPath) {
            CommitTemporaryFileCore(temporaryPath, targetPath, ConflictPolicy.Replace,
                allowNonAtomicReplacementFallback: false,
                allowReadOnlyUnixDestination: true);
        }

        /// <summary>
        /// Atomically installs a completed staging file only when the displaced destination still
        /// matches the caller's expected snapshot and, when requested, the installed file matches
        /// the validated staging snapshot. A mismatch restores the displaced destination.
        /// </summary>
        public static bool TryCommitTemporaryFileAtomicallyIfDestinationUnchanged(
            string temporaryPath,
            string targetPath,
            Func<string, bool> destinationMatchesExpected,
            Func<string, bool>? installedFileMatchesExpected = null) =>
            TryCommitTemporaryFileAtomicallyIfDestinationUnchangedCore(
                temporaryPath,
                targetPath,
                destinationMatchesExpected,
                installedFileMatchesExpected,
                beforeCommitFinalized: null,
                afterFirstRollbackReplacement: null,
                backupCleanupFailed: null);

        /// <summary>
        /// Atomically installs a staging file and invokes a final validation callback while the
        /// displaced destination remains available for rollback.
        /// </summary>
        internal static bool TryCommitTemporaryFileAtomicallyIfDestinationUnchangedAndFinalize(
            string temporaryPath,
            string targetPath,
            Func<string, bool> destinationMatchesExpected,
            Func<string, bool>? installedFileMatchesExpected,
            Action<string> beforeCommitFinalized,
            Action<string, Exception>? backupCleanupFailed = null) =>
            TryCommitTemporaryFileAtomicallyIfDestinationUnchangedCore(
                temporaryPath,
                targetPath,
                destinationMatchesExpected,
                installedFileMatchesExpected,
                beforeCommitFinalized,
                afterFirstRollbackReplacement: null,
                backupCleanupFailed);

        internal static bool TryCommitTemporaryFileAtomicallyIfDestinationUnchangedForTesting(
            string temporaryPath,
            string targetPath,
            Func<string, bool> destinationMatchesExpected,
            Func<string, bool>? installedFileMatchesExpected,
            Action<string> afterFirstRollbackReplacement) =>
            TryCommitTemporaryFileAtomicallyIfDestinationUnchangedCore(
                temporaryPath,
                targetPath,
                destinationMatchesExpected,
                installedFileMatchesExpected,
                beforeCommitFinalized: null,
                afterFirstRollbackReplacement,
                backupCleanupFailed: null);

        private static bool TryCommitTemporaryFileAtomicallyIfDestinationUnchangedCore(
            string temporaryPath,
            string targetPath,
            Func<string, bool> destinationMatchesExpected,
            Func<string, bool>? installedFileMatchesExpected,
            Action<string>? beforeCommitFinalized,
            Action<string>? afterFirstRollbackReplacement,
            Action<string, Exception>? backupCleanupFailed) {
            ArgumentException.ThrowIfNullOrWhiteSpace(temporaryPath);
            ArgumentNullException.ThrowIfNull(destinationMatchesExpected);

            string fullTargetPath = GetFullTargetPath(targetPath);
            EnsureDestinationWritable(fullTargetPath);
            string backupPath = CreateTemporaryPath(fullTargetPath);
            string displacedPath = CreateTemporaryPath(fullTargetPath);
            bool targetContainsTemporary = false;
            bool preserveBackupPath = false;
            bool preserveDisplacedPath = false;
            string installedTemporaryIdentity = ComputeFileIdentity(temporaryPath);
            try {
#if NET6_0_OR_GREATER
                if (!OperatingSystem.IsWindows()) {
                    File.SetUnixFileMode(temporaryPath, File.GetUnixFileMode(fullTargetPath));
                }
#endif
                ExecuteWithRetry(() => File.Replace(temporaryPath, fullTargetPath, backupPath));
                targetContainsTemporary = true;
                if (destinationMatchesExpected(backupPath) &&
                    (installedFileMatchesExpected == null || installedFileMatchesExpected(fullTargetPath))) {
                    beforeCommitFinalized?.Invoke(fullTargetPath);
                    // The callback may have committed a companion file. Cleanup failures after it
                    // returns cannot roll back the file that the companion now describes.
                    targetContainsTemporary = false;
                    preserveBackupPath = true;
                    try {
                        if (File.Exists(backupPath)) File.Delete(backupPath);
                        preserveBackupPath = false;
                    } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) {
                        backupCleanupFailed?.Invoke(backupPath, exception);
                    }
                    return true;
                }

                RestoreDisplacedDestinationWithoutLosingConcurrentSave(
                    fullTargetPath,
                    backupPath,
                    displacedPath,
                    installedTemporaryIdentity,
                    ref targetContainsTemporary,
                    ref preserveBackupPath,
                    afterFirstRollbackReplacement,
                    ref preserveDisplacedPath);
                return false;
            } catch (Exception commitException) {
                if (targetContainsTemporary && File.Exists(backupPath)) {
                    try {
                        if (File.Exists(fullTargetPath)) {
                            RestoreDisplacedDestinationWithoutLosingConcurrentSave(
                                fullTargetPath,
                                backupPath,
                                displacedPath,
                                installedTemporaryIdentity,
                                ref targetContainsTemporary,
                                ref preserveBackupPath,
                                afterFirstRollbackReplacement,
                                ref preserveDisplacedPath);
                        } else {
                            RestoreMissingDisplacedDestination(
                                fullTargetPath,
                                backupPath,
                                ref targetContainsTemporary,
                                ref preserveBackupPath);
                        }
                    } catch (Exception rollbackException) {
                        throw new IOException(
                            "The guarded atomic commit failed and the displaced destination could not be restored. " +
                            "Its recoverable files remain at '" + backupPath + "' and '" + displacedPath + "'.",
                            new AggregateException(commitException, rollbackException));
                    }
                }
                throw;
            } finally {
                if (!targetContainsTemporary && !preserveBackupPath) DeleteIfExists(backupPath);
                if (!preserveDisplacedPath) DeleteIfExists(displacedPath);
            }
        }

        private static void RestoreMissingDisplacedDestination(
            string targetPath,
            string backupPath,
            ref bool targetContainsTemporary,
            ref bool preserveBackupPath) {
            try {
                File.Move(backupPath, targetPath);
                targetContainsTemporary = false;
            } catch (IOException) when (File.Exists(targetPath)) {
                targetContainsTemporary = false;
                preserveBackupPath = true;
                throw new IOException(
                    "A newer concurrent save claimed the destination while the displaced file was being restored. " +
                    "The original destination remains recoverable at '" + backupPath + "'.");
            }
        }

        private static void RestoreDisplacedDestinationWithoutLosingConcurrentSave(
            string targetPath,
            string backupPath,
            string displacedPath,
            string installedTemporaryIdentity,
            ref bool targetContainsTemporary,
            ref bool preserveBackupPath,
            Action<string>? afterFirstRollbackReplacement,
            ref bool preserveDisplacedPath) {
            string restoredDestinationIdentity = ComputeFileIdentity(backupPath);
            ExecuteWithRetry(() => File.Replace(backupPath, targetPath, displacedPath));
            targetContainsTemporary = false;
            afterFirstRollbackReplacement?.Invoke(targetPath);
            if (installedTemporaryIdentity.Length == 0 ||
                string.Equals(installedTemporaryIdentity, ComputeFileIdentity(displacedPath), StringComparison.Ordinal)) {
                DeleteIfExists(displacedPath);
                return;
            }

            // A different writer replaced or rewrote the target while the caller was checking the
            // displaced destination. Put that newer save back instead of silently overwriting it.
            preserveDisplacedPath = true;
            ExecuteWithRetry(() => File.Replace(displacedPath, targetPath, backupPath));
            preserveDisplacedPath = false;
            preserveBackupPath = true;
            if (string.Equals(restoredDestinationIdentity, ComputeFileIdentity(backupPath), StringComparison.Ordinal)) {
                preserveBackupPath = false;
                DeleteIfExists(backupPath);
                return;
            }

            throw new IOException(
                "A newer concurrent save was displaced during guarded rollback and remains recoverable at '" +
                backupPath + "'.");
        }

        private static string ComputeFileIdentity(string path) {
            using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete);
            using SHA256 sha256 = SHA256.Create();
            return Convert.ToBase64String(sha256.ComputeHash(stream));
        }

        private static void CommitTemporaryFileCore(
            string temporaryPath,
            string targetPath,
            ConflictPolicy conflictPolicy,
            bool allowNonAtomicReplacementFallback,
            bool allowReadOnlyUnixDestination,
            bool ownerOnlyUnixPermissions = false) {
            ArgumentException.ThrowIfNullOrWhiteSpace(temporaryPath);

            string fullTargetPath = GetFullTargetPath(targetPath);
            if (ownerOnlyUnixPermissions) OfficeTemporaryFile.ApplyOwnerOnlyUnixPermissions(temporaryPath);
            if (conflictPolicy == ConflictPolicy.FailIfExists) {
                if (!TryMoveIfAbsent(temporaryPath, fullTargetPath, applyDefaultPermissions: !ownerOnlyUnixPermissions)) {
                    throw new IOException($"Destination file '{fullTargetPath}' already exists.");
                }
                return;
            }

            if (!allowReadOnlyUnixDestination || RuntimeInformation.IsOSPlatform(OSPlatform.Windows)) {
                EnsureDestinationWritable(fullTargetPath);
            }

            if (!File.Exists(fullTargetPath)) {
                if (TryMoveIfAbsent(temporaryPath, fullTargetPath, waitForClaim: true,
                    applyDefaultPermissions: !ownerOnlyUnixPermissions)) {
                    return;
                }

                // The destination appeared after the existence check. Replace it below.
            }

            if (!ownerOnlyUnixPermissions && !RuntimeInformation.IsOSPlatform(OSPlatform.Windows)) {
                // A rename/replace installs the staging inode on Unix. Apply the existing
                // destination's mode first so a restrictive workbook or document cannot be
                // widened to the staging file's default umask-derived permissions.
                OfficeTemporaryFile.CopyUnixFileMode(fullTargetPath, temporaryPath);
            }

            try {
                ExecuteWithRetry(() => File.Replace(temporaryPath, fullTargetPath, destinationBackupFileName: null));
                return;
            } catch (PlatformNotSupportedException) when (allowNonAtomicReplacementFallback) {
                // Fall back to a backup-and-move commit on file systems without File.Replace.
            } catch (IOException) when (allowNonAtomicReplacementFallback) {
                // Some file systems reject File.Replace even though moves are supported.
            }

            // A move publishes the staging file's DACL; keep the replaced file's, as File.Replace does.
            if (!ownerOnlyUnixPermissions && RuntimeInformation.IsOSPlatform(OSPlatform.Windows)) {
                OfficeTemporaryFile.CopyWindowsPermissions(fullTargetPath, temporaryPath);
            }
            ReplaceUsingBackup(temporaryPath, fullTargetPath);
        }

        /// <summary>
        /// Atomically commits an existing staging file only when the destination can be claimed.
        /// </summary>
        /// <returns><c>false</c> when another writer already claimed the destination.</returns>
        public static bool TryCommitTemporaryFileIfAbsent(
            string temporaryPath,
            string targetPath) {
            ArgumentException.ThrowIfNullOrWhiteSpace(temporaryPath);

            EnsureTargetDirectory(targetPath);
            return TryMoveIfAbsent(temporaryPath, GetFullTargetPath(targetPath));
        }

        private const string ReadOnlyDestinationKey = "OfficeIMO.FileCommit.ReadOnlyDestination";

        private static void EnsureDestinationWritable(string targetPath) {
            if (File.Exists(targetPath) && new FileInfo(targetPath).IsReadOnly) {
                var error = new UnauthorizedAccessException($"Destination file '{targetPath}' is read-only.");
                error.Data[ReadOnlyDestinationKey] = true;
                throw error;
            }
        }

        /// <summary>True when a commit was refused because the existing destination file is marked read-only.</summary>
        internal static bool IsReadOnlyDestination(Exception error) =>
            error is UnauthorizedAccessException && error.Data[ReadOnlyDestinationKey] is true;

        /// <summary>Deletes a temporary file when it exists without hiding an earlier failure.</summary>
        public static void DeleteIfExists(string? path) {
            if (string.IsNullOrWhiteSpace(path)) return;

            try {
                if (File.Exists(path)) File.Delete(path);
            } catch {
                // Cleanup is best effort and must not hide the original save failure.
            }
        }

        private static string GetFullTargetPath(string targetPath) {
            ArgumentException.ThrowIfNullOrWhiteSpace(targetPath);

            string fullTargetPath = Path.GetFullPath(targetPath);
            if (string.IsNullOrEmpty(Path.GetFileName(fullTargetPath))) {
                throw new ArgumentException("Target path must include a file name.", nameof(targetPath));
            }

            return fullTargetPath;
        }

        /// <summary>Ensures the parent directory for a target file exists.</summary>
        public static void EnsureTargetDirectory(string targetPath) {
            string fullTargetPath = GetFullTargetPath(targetPath);
            string? directory = Path.GetDirectoryName(fullTargetPath);
            if (!string.IsNullOrEmpty(directory)) Directory.CreateDirectory(directory);
        }

        private static string CreateBackupPath(string targetPath) {
            string? directory = Path.GetDirectoryName(targetPath);
            if (string.IsNullOrEmpty(directory)) directory = Directory.GetCurrentDirectory();
            return Path.Combine(directory, $".officeimo-{Guid.NewGuid():N}.bak");
        }

        private static void ReplaceUsingBackup(string temporaryPath, string targetPath) {
            string backupPath = CreateBackupPath(targetPath);
            bool targetMoved = false;
            try {
                ExecuteWithRetry(() => File.Move(targetPath, backupPath));
                targetMoved = true;
                ExecuteWithRetry(() => File.Move(temporaryPath, targetPath));
                targetMoved = false;
                DeleteIfExists(backupPath);
            } catch (Exception commitException) {
                if (targetMoved && !File.Exists(targetPath) && File.Exists(backupPath)) {
                    try {
                        File.Move(backupPath, targetPath);
                        targetMoved = false;
                    } catch (Exception rollbackException) {
                        throw new IOException(
                            $"The new Office file could not be committed and the original destination could not be restored automatically. The original backup was retained at '{backupPath}'.",
                            new AggregateException(commitException, rollbackException));
                    }
                }

                throw;
            } finally {
                if (!targetMoved) DeleteIfExists(backupPath);
            }
        }

        private static void ExecuteWithRetry(Action operation) {
            for (int attempt = 0; ; attempt++) {
                try {
                    operation();
                    return;
                } catch (IOException) when (attempt < 9) {
                    Thread.Sleep(Math.Min(50 * (attempt + 1), 500));
                }
            }
        }

    }
}
