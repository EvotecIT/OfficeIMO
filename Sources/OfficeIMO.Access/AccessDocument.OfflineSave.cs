using System.Security.Cryptography;
using System.Runtime.InteropServices;
using OfficeIMO.Core.Internal;
using OfficeIMO.Internal;

namespace OfficeIMO.Access {
    public sealed partial class AccessDocument {
        private FileStream? LockOfflineSource(CancellationToken cancellationToken, bool converting = false) {
            if (Inspection == null || _path == null || (!converting && _mutation == null)) return null;
            EnsureOfflineAccessSource(_path);
            var source = new FileStream(_path, FileMode.Open, FileAccess.Read,
                WindowsFileSharing ? FileShare.Read : FileShare.None, 81920, FileOptions.SequentialScan);
            try {
                ValidateOfflineSource(_path, source, cancellationToken);
                return source;
            } catch {
                source.Dispose();
                throw;
            }
        }

        private static bool WindowsFileSharing => RuntimeInformation.IsOSPlatform(OSPlatform.Windows);

        private static void WriteOffline(string path, Action<Stream> write, CancellationToken token,
            OfficeFileCommit.ConflictPolicy conflict, string? expected = null) {
            EnsureOfflineAccessSource(path);
            void Stage(Stream stream) {
                write(stream);
                token.ThrowIfCancellationRequested();
                EnsureOfflineAccessSource(path);
            }
            if (conflict != OfficeFileCommit.ConflictPolicy.Replace || !File.Exists(path)) {
                if (expected != null) throw new IOException("The associated Access database is missing.");
                // A new destination must still be new at publication, even under an explicit replace policy.
                OfficeFileCommit.WriteAtomically(path, Stage, token, OfficeFileCommit.ConflictPolicy.FailIfExists);
                return;
            }

            // Windows denies competing writers while allowing atomic replacement.
            // Unix needs an exclusive advisory lock. Reuse this handle for both identity checks.
            using var original = new FileStream(path, FileMode.Open, FileAccess.Read,
                WindowsFileSharing ? FileShare.Read | FileShare.Delete : FileShare.None);
            var identity = OfficePathIdentity.GetMetadata(path, original.SafeFileHandle).Identity;
            bool Matches(string current) {
                try {
                    EnsureOfflineAccessSource(path);
                    if (!OfficePathIdentity.AreIdentitiesEquivalent(identity, OfficePathIdentity.GetMetadata(current).Identity))
                        return false;
                    if (expected == null) return true;
                    original.Position = 0;
                    using var hash = SHA256.Create();
                    return string.Equals(BitConverter.ToString(hash.ComputeHash(original)).Replace("-", string.Empty),
                        expected, StringComparison.OrdinalIgnoreCase);
                } catch (IOException) { return false; }
            }
            OfficeFileCommit.WriteIfUnchangedAsync(path, (stream, _) => {
                Stage(stream);
                return Task.CompletedTask;
            }, Matches, token).GetAwaiter().GetResult();
        }

        private static FileStream OpenDatabaseFile(string path, CancellationToken token) {
            token.ThrowIfCancellationRequested();
            if (!OfficePathIdentity.SupportsPhysicalIdentity) return File.OpenRead(path);
            // Preserve the managed missing-file and missing-directory exceptions before a native open.
            _ = File.GetAttributes(path);
            string physical = OfficePathIdentity.ResolvePhysicalPath(path);
            return OfficePathIdentity.OpenRegularFileForRead(physical, Path.GetDirectoryName(physical)!, 81920);
        }

        // Staging consumers also check the original and the final filename, including numbered copies.
        internal static void EnsureOfflineAccessSource(string path) {
            string sidecar = Path.ChangeExtension(path, Path.GetExtension(path).Equals(".mdb", StringComparison.OrdinalIgnoreCase) ? ".ldb" : ".laccdb");
            if (File.Exists(sidecar)) throw new IOException("The Access database has a lock file. Close the database before saving changes.");
        }

        private void ValidateOfflineSource(string path, FileStream source, CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            EnsureOfflineAccessSource(path);
            source.Position = 0;
            using var hash = SHA256.Create();
            string fingerprint = BitConverter.ToString(hash.ComputeHash(source)).Replace("-", string.Empty);
            cancellationToken.ThrowIfCancellationRequested();
            if (!string.Equals(fingerprint, _savedSourceIdentity ?? Inspection!.Sha256, StringComparison.OrdinalIgnoreCase) ||
                (OfficePathIdentity.SupportsPhysicalIdentity && !OfficePathIdentity.AreIdentitiesEquivalent(
                    OfficePathIdentity.GetMetadata(path).Identity, OfficePathIdentity.GetMetadata(path, source.SafeFileHandle).Identity)))
                throw new IOException("The Access source changed after loading.");
        }
    }
}
