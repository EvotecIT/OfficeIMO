using System.Security.Cryptography;
using System.Runtime.InteropServices;
using OfficeIMO.Core.Internal;
using OfficeIMO.Internal;

namespace OfficeIMO.Access {
    public sealed partial class AccessDocument {
        private FileStream? LockOfflineSource(CancellationToken cancellationToken, bool converting = false) {
            if (Inspection == null || _path == null || (!converting && _mutation == null)) return null;
            EnsureOfflineAccessSource(_path);
            var source = OpenRegularInput(_path, cancellationToken, writing: true);
            try {
                ValidateOfflineSource(_path, source, cancellationToken);
                return source;
            } catch {
                source.Dispose();
                throw;
            }
        }

        private static bool WindowsFileSharing => RuntimeInformation.IsOSPlatform(OSPlatform.Windows);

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
            using var original = OpenRegularInput(path, token, writing: true, replacing: true);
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
            await OfficeFileCommit.WriteIfUnchangedAsync(path, StageAsync, Matches, token).ConfigureAwait(false);
        }

        // The shared Unix regular-file opener returns an already-open descriptor. FileStream
        // does not acquire advisory locks on that path. Lock that same descriptor until close.
        [DllImport("libc", EntryPoint = "flock", SetLastError = true)]
        private static extern int LockUnixFile(Microsoft.Win32.SafeHandles.SafeFileHandle handle, int operation);

        internal static FileStream OpenRegularInput(string path, CancellationToken token, bool writing = false, bool replacing = false) {
            token.ThrowIfCancellationRequested();
            if (!OfficePathIdentity.SupportsPhysicalIdentity) {
                if (writing) throw new PlatformNotSupportedException("Offline Access editing requires file identity and locking.");
                return File.OpenRead(path);
            }
            // Preserve the managed missing-file and missing-directory exceptions before a native open.
            _ = File.GetAttributes(path);
            string physical = OfficePathIdentity.ResolvePhysicalPath(path);
            var stream = OfficePathIdentity.OpenRegularFileForRead(physical, Path.GetDirectoryName(physical)!, 81920,
                replacing ? FileShare.Read | FileShare.Delete : FileShare.Read);
            if (WindowsFileSharing) return stream;
            try {
                const int shared = 1, exclusive = 2, nonBlocking = 4;
                if (LockUnixFile(stream.SafeFileHandle, (writing ? exclusive : shared) | nonBlocking) != 0)
                    throw new IOException("Unable to lock the Access file for offline use.", Marshal.GetLastWin32Error());
                return stream;
            } catch {
                stream.Dispose();
                throw;
            }
        }

        // Staging consumers also check the original and the final filename, including numbered copies.
        internal static void EnsureOfflineAccessSource(string path) {
            CheckSidecar(path);
            if (File.Exists(path)) CheckSidecar(OfficePathIdentity.ResolvePhysicalPath(path));
        }

        private static void CheckSidecar(string path) {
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
