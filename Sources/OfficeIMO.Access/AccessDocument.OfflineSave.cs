using System.Security.Cryptography;
using OfficeIMO.Core.Internal;
using OfficeIMO.Internal;

namespace OfficeIMO.Access {
    public sealed partial class AccessDocument {
        private FileStream? LockOfflineSource(bool replacingSource, CancellationToken cancellationToken, bool converting = false) {
            if (Inspection == null || _path == null || (!converting && _mutation == null)) return null;
            EnsureOfflineAccessSource(_path);
            var source = new FileStream(_path, FileMode.Open, FileAccess.Read,
                replacingSource ? FileShare.Read | FileShare.Delete : FileShare.Read, 81920, FileOptions.SequentialScan);
            try {
                ValidateOfflineSource(_path, source, cancellationToken);
                return source;
            } catch {
                source.Dispose();
                throw;
            }
        }

        private static void EnsureOfflineAccessSource(string path) {
            string sidecar = Path.ChangeExtension(path, Path.GetExtension(path).Equals(".mdb", StringComparison.OrdinalIgnoreCase) ? ".ldb" : ".laccdb");
            if (File.Exists(sidecar)) throw new IOException("The Access source has a database lock file. Close the database before saving changes.");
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
