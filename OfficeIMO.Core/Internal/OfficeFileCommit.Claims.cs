using System.Runtime.InteropServices;
using OfficeIMO.Core.Internal.IO;
using OfficeIMO.Internal;

namespace OfficeIMO.Core.Internal {
    internal static partial class OfficeFileCommit {
        private static bool TryMoveIfAbsent(
            string sourcePath,
            string targetPath,
            bool waitForClaim = false,
            bool applyDefaultPermissions = true) {
            OfficeFileCommitClaim? claim = null;
            for (int attempt = 0; ; attempt++) {
                try {
                    if (!waitForClaim) {
                        if (!OfficeFileCommitClaim.TryAcquire(targetPath, out claim)) return false;
                        break;
                    }
                    claim = OfficeFileCommitClaim.Acquire(targetPath);
                    break;
                } catch (Exception exception) when (OfficeFileCommitClaim.IsContention(exception, targetPath)) {
                    if (!waitForClaim) return false;
                    if (attempt >= 9) throw;
                    Thread.Sleep(Math.Min(50 * (attempt + 1), 500));
                } catch (IOException) when (attempt < 9) {
                    Thread.Sleep(Math.Min(50 * (attempt + 1), 500));
                }
            }

            using (claim) {
                if (File.Exists(targetPath)) return false;
                if (applyDefaultPermissions) OfficeTemporaryFile.ApplyDefaultCreationPermissions(sourcePath);
                bool darwin = OfficePathIdentity.IsDarwinFileSystem;
                if (darwin || RuntimeInformation.IsOSPlatform(OSPlatform.Linux)) {
                    string fullSourcePath = Path.GetFullPath(sourcePath);
                    string? sourceParent = Path.GetDirectoryName(fullSourcePath);
                    string? targetParent = Path.GetDirectoryName(targetPath);
                    if (sourceParent != null && targetParent != null &&
                        (string.Equals(sourceParent, targetParent, StringComparison.Ordinal) ||
                         OfficePathIdentity.AreEquivalent(sourceParent, targetParent))) {
                        bool? published = TryRenameUnixIfAbsent(fullSourcePath, targetPath, darwin);
                        if (published.HasValue) return published.Value;

                        // Rename-only mounts use the legacy move while the publication claim is still held.
                        // An unrelated writer can still create the target between the check and an ordinary rename.
                        if (File.Exists(targetPath)) return false;
                    }
                }
                try {
                    ExecuteWithRetry(() => File.Move(sourcePath, targetPath));
                    return true;
                } catch (IOException) when (File.Exists(targetPath)) {
                    return false;
                }
            }
        }
    }
}
