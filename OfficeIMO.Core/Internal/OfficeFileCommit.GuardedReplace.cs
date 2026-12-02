using System.Runtime.InteropServices;
using OfficeIMO.Internal;

namespace OfficeIMO.Core.Internal {
    internal static partial class OfficeFileCommit {
        /// <summary>Replaces a destination only if the displaced directory entry passes validation.</summary>
        /// <remarks>On Unix, use a real exchange so validation sees the inode that was replaced.</remarks>
        internal static bool TryCommitTemporaryFileWithDisplacedValidation(string temporaryPath, string targetPath,
            Func<string, bool> canReplace, Action<string> validateInstalled) {
            if (RuntimeInformation.IsOSPlatform(OSPlatform.Windows)) {
                return TryCommitTemporaryFileAtomicallyIfDestinationUnchangedAndFinalize(temporaryPath, targetPath,
                    canReplace, installedFileMatchesExpected: null, beforeCommitFinalized: validateInstalled);
            }
            bool darwin = OfficePathIdentity.IsDarwinFileSystem;
            if (!darwin && !RuntimeInformation.IsOSPlatform(OSPlatform.Linux)) {
                throw new PlatformNotSupportedException("Guarded file replacement is unsupported on this platform.");
            }

            string destination = GetFullTargetPath(targetPath);
            EnsureDestinationWritable(destination);
            string exchange = CreateTemporaryPath(destination);
            string installedIdentity = OfficePathIdentity.GetPhysicalIdentityKey(temporaryPath);
            File.Move(temporaryPath, exchange);
            bool preserveExchange = false;
            try {
                OfficeTemporaryFile.CopyUnixFileMode(destination, exchange);
                if (TryRenameUnix(exchange, destination, darwin, exchange: true) != true) {
                    throw new IOException("The destination changed or its filesystem does not support guarded replacement.");
                }
                preserveExchange = true;
                try {
                    if (OfficePathIdentity.GetMetadata(exchange).IsRegularFile
                        && canReplace(exchange) && HasInstalledIdentity(destination)) {
                        validateInstalled(destination);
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

            void RestoreDisplacedEntry() {
                if (!File.Exists(destination)) {
                    CommitTemporaryFileAtomically(exchange, destination, ConflictPolicy.FailIfExists);
                } else if (!HasInstalledIdentity(destination)
                    || TryRenameUnix(exchange, destination, darwin, exchange: true) != true
                    || !HasInstalledIdentity(exchange)) {
                    throw new IOException($"The destination changed during rollback. The displaced file remains recoverable at '{exchange}'.");
                }
                preserveExchange = false;
            }
        }
    }
}
