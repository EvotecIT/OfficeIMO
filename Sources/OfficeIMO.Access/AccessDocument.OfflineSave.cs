using System.Security.Cryptography;
using OfficeIMO.Core.Internal;
using OfficeIMO.Internal;

namespace OfficeIMO.Access {
    public sealed partial class AccessDocument {
        private AccessLockedInput? LockOfflineSource(CancellationToken cancellationToken, bool converting = false) {
            if (Inspection == null || _path == null || (!converting && _mutation == null)) return null;
            EnsureOfflineAccessSource(_path);
            var source = (AccessLockedInput)OpenRegularInput(_path, cancellationToken, writing: true);
            try {
                ValidateOfflineSource(_path, source, cancellationToken);
                return source;
            } catch {
                source.Dispose();
                throw;
            }
        }

        // Encoding is synchronous. An asynchronous save encodes into memory and awaits only the file writes.
        private static async Task WriteOffline(string path, Action<Stream> write, CancellationToken token,
            OfficeFileCommit.ConflictPolicy conflict, string? expected = null, bool asynchronous = false) {
            EnsureOfflineAccessSource(path);
            void Stage(Stream stream) {
                write(stream);
                token.ThrowIfCancellationRequested();
                EnsureOfflineAccessSource(path);
            }
            async Task StageAsync(Stream stream, CancellationToken cancellation) {
                if (!asynchronous) { Stage(stream); return; }
                using var buffer = new MemoryStream();
                Stage(buffer);
                await stream.WriteAsync(buffer.GetBuffer(), 0, checked((int)buffer.Length), cancellation).ConfigureAwait(false);
            }
            if (conflict != OfficeFileCommit.ConflictPolicy.Replace || !File.Exists(path)) {
                if (expected != null) throw new IOException("The associated Access database is missing.");
                // A new destination must still be new at publication, even under an explicit replace policy.
                if (asynchronous) await OfficeFileCommit.WriteAtomicallyAsync(path, StageAsync, token, OfficeFileCommit.ConflictPolicy.FailIfExists).ConfigureAwait(false);
                else OfficeFileCommit.WriteAtomically(path, Stage, token, OfficeFileCommit.ConflictPolicy.FailIfExists, EnsureOfflineAccessSource);
                return;
            }

            // Windows denies competing writers while allowing atomic replacement.
            // Unix needs an exclusive advisory lock. Reuse this handle for both identity checks.
            using var original = (AccessLockedInput)OpenRegularInput(path, token, writing: true, replacing: true);
            var identity = OfficePathIdentity.GetMetadata(path, original.Handle).Identity;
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
            await OfficeFileCommit.WriteIfUnchangedAsync(path, StageAsync, Matches, token).ConfigureAwait(false);
        }

        internal static Stream OpenSourceInput(string path, Func<string, FileStream>? open, CancellationToken token) {
            token.ThrowIfCancellationRequested();
            return open == null ? OpenRegularInput(path, token) : new AccessLockedInput(open(path), exclusive: false);
        }

        internal static Stream OpenRegularInput(string path, CancellationToken token, bool writing = false, bool replacing = false) {
            token.ThrowIfCancellationRequested();
            if (!OfficePathIdentity.SupportsPhysicalIdentity) {
                if (writing) throw new PlatformNotSupportedException("Offline Access editing requires file identity and locking.");
                return File.OpenRead(path);
            }
            // Preserve the managed missing-file and missing-directory exceptions before a native open.
            _ = File.GetAttributes(path);
            string physical = OfficePathIdentity.ResolvePhysicalPath(path);
            return new AccessLockedInput(OfficePathIdentity.OpenRegularFileForRead(physical, Path.GetDirectoryName(physical)!, 81920,
                replacing ? FileShare.Read | FileShare.Delete : FileShare.Read), exclusive: writing);
        }

        // Staging consumers also check the original and the final filename, including numbered copies.
        internal static void EnsureOfflineAccessSource(string path) {
            if (IsLocked(path)) throw new IOException("The Access database has a lock file. Close the database before saving changes.");
        }

        /// <summary>Returns whether Access has the database open, which it shows with a lock file (.ldb for .mdb, .laccdb otherwise)
        /// next to the database, or next to the file a link to it points to. Saving refuses a locked source or destination.</summary>
        /// <param name="path">The database path; it doesn't have to exist.</param>
        public static bool IsLocked(string path) {
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            return HasSidecar(path) || (File.Exists(path) && HasSidecar(OfficePathIdentity.ResolvePhysicalPath(path)));
        }

        private static bool HasSidecar(string path) =>
            File.Exists(Path.ChangeExtension(path, Path.GetExtension(path).Equals(".mdb", StringComparison.OrdinalIgnoreCase) ? ".ldb" : ".laccdb"));

        private void ValidateOfflineSource(string path, AccessLockedInput source, CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            EnsureOfflineAccessSource(path);
            source.Position = 0;
            using var hash = SHA256.Create();
            string fingerprint = BitConverter.ToString(hash.ComputeHash(source)).Replace("-", string.Empty);
            cancellationToken.ThrowIfCancellationRequested();
            if (!string.Equals(fingerprint, _savedSourceIdentity ?? Inspection!.Sha256, StringComparison.OrdinalIgnoreCase) ||
                (OfficePathIdentity.SupportsPhysicalIdentity && !OfficePathIdentity.AreIdentitiesEquivalent(
                    OfficePathIdentity.GetMetadata(path).Identity, OfficePathIdentity.GetMetadata(path, source.Handle).Identity)))
                throw new IOException("The Access source changed after loading.");
        }
    }
}
