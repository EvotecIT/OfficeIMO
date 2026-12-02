using System.Runtime.InteropServices;
using OfficeIMO.Internal;

namespace OfficeIMO.Core.Internal {
    internal static partial class OfficeFileCommit {
        /// <summary>Replaces a destination only if the displaced directory entry passes validation.</summary>
        /// <remarks>Uses native exchange when available. Otherwise, separate the displaced entry before an exclusive install.</remarks>
        internal static bool TryCommitTemporaryFileWithDisplacedValidation(string temporaryPath, string targetPath,
            Func<string, bool> canReplace, Action<string> validateDestination) {
            string destination = GetFullTargetPath(targetPath);
            EnsureDestinationWritable(destination);
            if (RuntimeInformation.IsOSPlatform(OSPlatform.Windows)) {
                return CommitWithQuarantinedDestination(temporaryPath, destination, canReplace, validateDestination);
            }
            bool darwin = OfficePathIdentity.IsDarwinFileSystem;
            if (!darwin && !RuntimeInformation.IsOSPlatform(OSPlatform.Linux)) {
                throw new PlatformNotSupportedException("Guarded file replacement is unsupported on this platform.");
            }

            string exchange = CreateTemporaryPath(destination);
            string installedIdentity = OfficePathIdentity.GetPhysicalIdentityKey(temporaryPath);
            string installedContents = ComputeFileIdentity(temporaryPath);
            File.Move(temporaryPath, exchange);
            bool preserveExchange = false;
            try {
                OfficeTemporaryFile.CopyUnixFileMode(destination, exchange);
                bool? exchanged = TryRenameUnix(exchange, destination, darwin, exchange: true);
                if (!exchanged.HasValue) {
                    // Prove exclusive installation on this mount before moving the old output.
                    string candidate = CreateTemporaryPath(destination);
                    PublishGuardedFileIfAbsent(exchange, candidate, keepPermissions: true);
                    try {
                        return CommitWithQuarantinedDestination(candidate, destination, canReplace, validateDestination);
                    } finally {
                        DeleteIfExists(candidate);
                    }
                }
                if (!exchanged.Value) throw new IOException("The destination disappeared during guarded replacement.");
                preserveExchange = true;
                try {
                    if (OfficePathIdentity.GetMetadata(exchange).IsRegularFile
                        && canReplace(exchange) && HasInstalledIdentity(destination)) {
                        validateDestination(destination);
                        preserveExchange = false;
                        return true;
                    }
                } catch (Exception validationError) {
                    try { RestoreDisplacedEntry(); }
                    catch (Exception rollbackError) {
                        throw new IOException($"Guarded replacement could not be rolled back. The displaced file is recoverable at '{exchange}'.",
                            new AggregateException(validationError, rollbackError));
                    }
                    throw;
                }
                RestoreDisplacedEntry();
                return false;
            } finally {
                if (!preserveExchange) DeleteIfExists(exchange);
            }

            bool HasInstalledIdentity(string path) => File.Exists(path)
                && string.Equals(OfficePathIdentity.GetPhysicalIdentityKey(path), installedIdentity, StringComparison.Ordinal);

            bool IsUnchangedInstalledFile(string path) => HasInstalledIdentity(path)
                && string.Equals(ComputeFileIdentity(path), installedContents, StringComparison.Ordinal);

            void RestoreDisplacedEntry() {
                if (!File.Exists(destination)) {
                    PublishGuardedFileIfAbsent(exchange, destination, keepPermissions: true);
                } else if (!IsUnchangedInstalledFile(destination)
                    || TryRenameUnix(exchange, destination, darwin, exchange: true) != true
                    || !IsUnchangedInstalledFile(exchange)) {
                    throw new IOException($"The destination changed during rollback. The displaced file remains recoverable at '{exchange}'.");
                }
                preserveExchange = false;
            }
        }

        /// <summary>Installs a guarded file without replacing a directory entry created by a concurrent writer.</summary>
        internal static void PublishGuardedFileIfAbsent(string staged, string destination, bool keepPermissions = false) {
            if (!keepPermissions) OfficeTemporaryFile.ApplyDefaultCreationPermissions(staged);
            if (RuntimeInformation.IsOSPlatform(OSPlatform.Windows)) {
                File.Move(staged, destination);
                return;
            }
            bool darwin = OfficePathIdentity.IsDarwinFileSystem;
            if (!darwin && !RuntimeInformation.IsOSPlatform(OSPlatform.Linux)) {
                throw new PlatformNotSupportedException("Guarded file publication is unsupported on this platform.");
            }
            bool? installed = TryRenameUnixIfAbsent(staged, destination, darwin);
            if (installed == false) throw new IOException($"A concurrent save claimed '{destination}'.");
            if (!installed.HasValue) throw new IOException("The filesystem does not support exclusive file publication.");
        }

        private static bool CommitWithQuarantinedDestination(string staged, string destination,
            Func<string, bool> canReplace, Action<string> validateDestination) {
            string displaced = CreateBackupPath(destination);
            File.Move(destination, displaced);
            bool published = false;
            try {
                if (!OfficePathIdentity.GetMetadata(displaced).IsRegularFile || !canReplace(displaced)) return false;
                if (RuntimeInformation.IsOSPlatform(OSPlatform.Windows)) OfficeTemporaryFile.CopyWindowsPermissions(displaced, staged);
                else OfficeTemporaryFile.CopyUnixFileMode(displaced, staged);
                validateDestination(destination);
                PublishGuardedFileIfAbsent(staged, destination, keepPermissions: true);
                published = true;
                return true;
            } finally {
                if (published) {
                    DeleteIfExists(displaced);
                } else {
                    try { PublishGuardedFileIfAbsent(displaced, destination, keepPermissions: true); }
                    catch (Exception error) when (error is IOException or UnauthorizedAccessException) {
                        throw new IOException($"The destination could not be restored. The displaced file remains recoverable at '{displaced}'.", error);
                    }
                }
            }
        }
    }
}
