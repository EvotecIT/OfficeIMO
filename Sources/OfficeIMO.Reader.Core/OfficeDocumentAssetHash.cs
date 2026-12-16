using System.Security.Cryptography;
using System.Text;

namespace OfficeIMO.Reader;

/// <summary>
/// Hash helpers for materializable read-result assets.
/// </summary>
internal static class OfficeDocumentAssetHash {
    /// <summary>Hashes the remaining stream bytes while observing cancellation. Leaves the stream open at the consumed position.</summary>
    public static string ComputeSha256Hex(Stream stream, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        using var sha = SHA256.Create();
        var buffer = new byte[81920];
        while (true) {
            cancellationToken.ThrowIfCancellationRequested();
            int count = stream.Read(buffer, 0, buffer.Length);
            cancellationToken.ThrowIfCancellationRequested();
            if (count == 0) break;
            sha.TransformBlock(buffer, 0, count, buffer, 0);
        }
        sha.TransformFinalBlock(Array.Empty<byte>(), 0, 0);
        var builder = new StringBuilder(64);
        foreach (byte value in sha.Hash!) builder.Append(value.ToString("x2", System.Globalization.CultureInfo.InvariantCulture));
        return builder.ToString();
    }

    /// <summary>
    /// Computes a lowercase SHA-256 hex hash for asset payload bytes.
    /// </summary>
    /// <param name="payload">Asset payload bytes.</param>
    public static string ComputeSha256Hex(byte[] payload) {
        ArgumentNullException.ThrowIfNull(payload);

        using var sha = SHA256.Create();
        byte[] hash = sha.ComputeHash(payload);
        var builder = new StringBuilder(hash.Length * 2);
        for (int i = 0; i < hash.Length; i++) {
            builder.Append(hash[i].ToString("x2", System.Globalization.CultureInfo.InvariantCulture));
        }

        return builder.ToString();
    }
}
