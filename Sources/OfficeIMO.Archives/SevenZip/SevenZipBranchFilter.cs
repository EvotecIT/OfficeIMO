using OfficeIMO.Archives.Compression;

namespace OfficeIMO.Archives.SevenZip;

internal readonly record struct SevenZipBranchFilter(ArchiveBranchFilter Kind, uint StartOffset) {
    // Older filters have four-byte IDs in 7z, distinct from their short XZ IDs.
    private static readonly (int Id, ArchiveBranchFilter Kind)[] Methods = {
        (0x03030103, ArchiveBranchFilter.X86),
        (0x03030205, ArchiveBranchFilter.PowerPC),
        (0x03030401, ArchiveBranchFilter.IA64),
        (0x03030501, ArchiveBranchFilter.Arm),
        (0x03030701, ArchiveBranchFilter.ArmThumb),
        (0x03030805, ArchiveBranchFilter.Sparc),
        (0x0a, ArchiveBranchFilter.Arm64),
        (0x0b, ArchiveBranchFilter.RiscV)
    };

    internal static bool TryIdentify(int id, out ArchiveBranchFilter kind) {
        foreach (var method in Methods) {
            if (method.Id != id) continue;
            kind = method.Kind;
            return true;
        }
        kind = ArchiveBranchFilter.None;
        return false;
    }

    internal static SevenZipBranchFilter Read(int id, byte[] properties) {
        if (!TryIdentify(id, out var kind))
            throw new NotSupportedException("The final 7z filter is unsupported.");
        if (properties.Length == 0) return new SevenZipBranchFilter(kind, 0);
        if (kind is not (ArchiveBranchFilter.Arm64 or ArchiveBranchFilter.RiscV) || properties.Length != 4)
            throw new NotSupportedException("The 7z branch filter properties are unsupported.");
        uint start = ArchiveLittleEndian.Read32(properties, 0);
        if (start % BranchFilter.Alignment(kind) != 0)
            throw new NotSupportedException("The 7z branch filter start is misaligned.");
        return new SevenZipBranchFilter(kind, start);
    }

    internal static void Write(BinaryWriter writer, ArchiveBranchFilter kind) {
        foreach (var method in Methods) {
            if (method.Kind != kind) continue;
            int width = method.Id < 256 ? 1 : 4;
            writer.Write((byte)width);
            for (int i = width - 1; i >= 0; i--) writer.Write((byte)(method.Id >> (8 * i)));
            return;
        }
        throw new ArgumentOutOfRangeException(nameof(kind));
    }
}
