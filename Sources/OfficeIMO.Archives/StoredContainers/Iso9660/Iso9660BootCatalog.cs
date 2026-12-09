using System.Buffers.Binary;
using static OfficeIMO.Archives.Iso9660Wire;

namespace OfficeIMO.Archives;

/// <summary>Publishes the boot images an El Torito boot catalog describes as read-only members under a <c>[BOOT]</c> folder.
/// Images are views of the disc and may overlap files in the tree, as boot loaders usually do.</summary>
internal static class Iso9660BootCatalog {
    private const int EntrySize = 32;
    private const int VirtualSector = 512;

    internal static void Publish(PackageArchiveIndex index, uint catalogSector, CancellationToken token) {
        long catalog = (long)catalogSector * Sector;
        var images = new List<(string Name, long Offset, long Length)>();
        var entry = new byte[EntrySize];
        Read(index, catalog, entry, token);
        if (entry[0] != 1 || entry[30] != 0x55 || entry[31] != 0xAA) throw Corrupt(catalog, "an El Torito validation entry");
        ushort sum = 0;
        for (int i = 0; i < EntrySize; i += 2) sum = unchecked((ushort)(sum + BinaryPrimitives.ReadUInt16LittleEndian(entry.AsSpan(i))));
        if (sum != 0) throw Corrupt(catalog + 28, "an El Torito validation entry checksum");
        byte platform = entry[1];

        long position = catalog + EntrySize;
        Read(index, position, entry, token);
        images.Add(Image(index, entry, position, platform, images.Count + 1, token));
        for (bool more = true; more;) {
            token.ThrowIfCancellationRequested();
            position += EntrySize;
            if (position + EntrySize > index.Length) break;
            Read(index, position, entry, token);
            if (entry[0] is not (0x90 or 0x91)) break;
            more = entry[0] == 0x90;
            platform = entry[1];
            int count = BinaryPrimitives.ReadUInt16LittleEndian(entry.AsSpan(2));
            for (int section = 0; section < count; section++) {
                position += EntrySize;
                Read(index, position, entry, token);
                images.Add(Image(index, entry, position, platform, images.Count + 1, token));
                // Selection criteria extensions (header 0x44) follow their entry and do not describe an image.
                for (bool extension = true; extension && position + 2 * EntrySize <= index.Length;) {
                    var next = new byte[EntrySize];
                    Read(index, position + EntrySize, next, token);
                    extension = next[0] == 0x44;
                    if (extension) position += EntrySize;
                }
            }
        }

        string folder = "[BOOT]";
        var paths = new HashSet<string>(index.Entries.Select(item => item.Path.TrimEnd('/')), StringComparer.OrdinalIgnoreCase);
        for (int suffix = 1; paths.Contains(folder); suffix++) folder = "[BOOT]~" + suffix;
        index.AddIsoMember(Entry(index.Entries.Count, folder + "/", ArchiveEntryKind.Directory, 0), Array.Empty<(long, long)>());
        foreach (var (name, offset, length) in images) {
            index.AddIsoMember(Entry(index.Entries.Count, folder + "/" + name, ArchiveEntryKind.File, length),
                length == 0 ? Array.Empty<(long, long)>() : new[] { (offset, length) });
        }
    }

    private static (string, long, long) Image(PackageArchiveIndex index, byte[] entry, long position, byte platform, int number,
        CancellationToken token) {
        if (entry[0] is not (0x88 or 0x00)) throw Corrupt(position, "an El Torito boot indicator of 0x88 or 0x00");
        long start = (long)BinaryPrimitives.ReadUInt32LittleEndian(entry.AsSpan(8)) * Sector;
        int media = entry[1] & 0x0F;
        (string kind, long length) = media switch {
            0 => ("NoEmulation", BinaryPrimitives.ReadUInt16LittleEndian(entry.AsSpan(6)) * (long)VirtualSector),
            1 => ("Floppy-1.2MB", 1_228_800L),
            2 => ("Floppy-1.44MB", 1_474_560L),
            3 => ("Floppy-2.88MB", 2_949_120L),
            4 => ("HardDisk", HardDiskLength(index, start, token)),
            _ => throw Corrupt(position + 1, "an El Torito media type from 0 to 4")
        };
        if (start > index.Length || length > index.Length - start) throw Corrupt(position + 8, "a boot image within the disc");
        string system = platform switch { 0 => "BIOS", 1 => "PowerPC", 2 => "Mac", 0xEF => "UEFI", _ => "Platform" + platform.ToString("X2") };
        return (number + "-" + system + "-" + kind + ".img", start, length);
    }

    /// <summary>A hard-disk image ends where its single MBR partition ends.</summary>
    private static long HardDiskLength(PackageArchiveIndex index, long start, CancellationToken token) {
        var mbr = new byte[VirtualSector];
        Read(index, start, mbr, token);
        if (mbr[510] != 0x55 || mbr[511] != 0xAA) throw Corrupt(start + 510, "a hard-disk boot image with a partition table");
        long end = 0;
        for (int slot = 446; slot < 510; slot += 16) {
            if (mbr[slot + 4] == 0) continue;
            long first = BinaryPrimitives.ReadUInt32LittleEndian(mbr.AsSpan(slot + 8));
            long sectors = BinaryPrimitives.ReadUInt32LittleEndian(mbr.AsSpan(slot + 12));
            end = Math.Max(end, (first + sectors) * VirtualSector);
        }
        if (end == 0) throw Corrupt(start + 446, "a hard-disk boot image with a partition");
        return end;
    }

    private static ArchiveEntry Entry(int ordinal, string path, ArchiveEntryKind kind, long length) =>
        new(ordinal, path, null, path, length, null, null, null, ArchiveCompression.Stored, null, null, null, null, null, null, null,
            compressedLength: length, kind: kind);

    private static void Read(PackageArchiveIndex index, long offset, byte[] buffer, CancellationToken token) {
        index.ChargeMetadata(buffer.Length);
        index.ChargeWork(buffer.Length);
        index.CheckSpan(offset, buffer.Length);
        index.Position = offset;
        index.Fill(buffer, buffer.Length, token);
    }
}
