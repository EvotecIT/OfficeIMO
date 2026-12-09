using OfficeIMO.Drawing;
namespace OfficeIMO.Email.Store;

internal static class PstCrc32 {
    internal static uint Compute(byte[] bytes) =>
        Compute(bytes, 0, bytes?.Length ?? 0);

    internal static uint Compute(byte[] bytes, int count) => Compute(bytes, 0, count);

    internal static uint Compute(byte[] bytes, int offset, int count) {
        ArgumentNullException.ThrowIfNull(bytes);
        if (offset < 0 || count < 0 || offset > bytes.Length - count) {
            throw new ArgumentOutOfRangeException(nameof(count));
        }
        // MS-PST block CRC: seed zero, no final inversion.
        return OfficeCrc32.Append(0, bytes, offset, count);
    }
}
