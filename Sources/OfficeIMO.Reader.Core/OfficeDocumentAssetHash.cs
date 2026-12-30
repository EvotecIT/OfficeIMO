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
        return ToHex(sha.Hash!);
    }

    /// <summary>Hashes the remaining stream bytes without blocking. Leaves the stream open at the consumed position.</summary>
    public static async Task<string> ComputeSha256HexAsync(Stream stream, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(stream);
        using IncrementalHash hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        var buffer = new byte[81920];
        int count;
        while ((count = await stream.ReadAsync(buffer, 0, buffer.Length, cancellationToken).ConfigureAwait(false)) != 0)
            hash.AppendData(buffer, 0, count);
        cancellationToken.ThrowIfCancellationRequested();
        return ToHex(hash.GetHashAndReset());
    }

    /// <summary>Computes a lowercase SHA-256 hex hash for the UTF-8 bytes of a text.</summary>
    public static string ComputeSha256Hex(string value) {
        ArgumentNullException.ThrowIfNull(value);
        return ComputeSha256Hex(Encoding.UTF8.GetBytes(value));
    }

    /// <summary>
    /// Computes a lowercase SHA-256 hex hash for asset payload bytes.
    /// </summary>
    /// <param name="payload">Asset payload bytes.</param>
    public static string ComputeSha256Hex(byte[] payload) {
        ArgumentNullException.ThrowIfNull(payload);

        using var sha = SHA256.Create();
        return ToHex(sha.ComputeHash(payload));
    }

    private static string ToHex(byte[] hash) {
        var builder = new StringBuilder(hash.Length * 2);
        foreach (byte value in hash) builder.Append(value.ToString("x2", System.Globalization.CultureInfo.InvariantCulture));
        return builder.ToString();
    }
}
