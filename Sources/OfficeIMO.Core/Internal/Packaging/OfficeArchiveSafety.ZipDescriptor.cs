namespace OfficeIMO.Core.Internal;

internal static partial class OfficeArchiveSafety {
    // Deflate64, LZMA and XZ require the descriptor to end at the next physical record.
    private static bool RequiresExactZipDescriptor(ushort method) => method is 9 or 14 or 95;

    private static bool ValidateZipDescriptorLocalSizes(byte[] header, byte[] extra, uint checksum, long compressed, long expanded) {
        uint localChecksum = ReadZipUInt32(header, 14), localPacked = ReadZipUInt32(header, 18), localExpanded = ReadZipUInt32(header, 22);
        if (localChecksum != 0 && localChecksum != checksum
            || !TryResolveZip64Coordinates(localPacked, localExpanded, 0, 0, extra, 0, extra.Length, out var local)
            || local.Compressed != 0 && local.Compressed != (ulong)compressed
            || local.Expanded != 0 && local.Expanded != (ulong)expanded)
            throw new InvalidDataException("ZIP local and central checksums or sizes disagree.");
        return localPacked == uint.MaxValue || localExpanded == uint.MaxValue;
    }

    // The strict profile uses declared ZIP64 sizing and leaves no gap after the descriptor.
    // Existing compatibility readers can accept a wider descriptor that agrees with the central values.
    private static int ValidateZipDataDescriptor(Stream source, long offset, long bound, uint checksum, long compressed, long expanded,
        bool zip64, bool exactWidth, bool strictLayout, bool volumeDescriptor = false,
        bool allowWideDescriptorForZip64Offset = false) {
        if (offset > bound - 12) throw new InvalidDataException("ZIP data descriptor is missing or truncated.");
        var bytes = new byte[(int)Math.Min(24, bound - offset)];
        ReadExactlyAt(source, offset, bytes, bytes.Length);
        bool Matches(int start, bool wide) {
            if (bytes.Length - start < (wide ? 20 : 12) || ReadZipUInt32(bytes, start) != checksum) return false;
            if (wide) return ReadZipUInt64(bytes, start + 4) == (ulong)compressed && ReadZipUInt64(bytes, start + 12) == (ulong)expanded;
            return (ulong)ReadZipUInt32(bytes, start + 4) == (ulong)compressed && (ulong)ReadZipUInt32(bytes, start + 8) == (ulong)expanded;
        }
        int LengthAt(int start) {
            if (Matches(start, zip64)) return start + (zip64 ? 20 : 12);
            return !zip64 && Matches(start, wide: true) ? start + 20 : 0;
        }
        bool signature = ReadZipUInt32(bytes, 0) == 0x08074b50U;
        if (strictLayout) {
            long extent = bound - offset;
            // Measured method-14 ZIP64 offset-only records use both widths. Their exact extent identifies which one.
            bool wide = zip64 || allowWideDescriptorForZip64Offset && extent is 20 or 24;
            int width = wide ? 20 : 12;
            if (extent == width && Matches(0, wide)) return width;
            if (extent == width + 4 && signature && Matches(4, wide)) return width + 4;
            throw new InvalidDataException("ZIP data descriptor does not match the declared size fields and member boundary.");
        }
        if (volumeDescriptor) {
            bool unsigned = Matches(0, zip64);
            bool signed = signature && Matches(4, zip64);
            if (unsigned == signed)
                throw new InvalidDataException("ZIP data descriptor is ambiguous or disagrees with its central record.");
            return (zip64 ? 20 : 12) + (signed ? 4 : 0);
        }
        if (exactWidth) {
            int candidate = 0;
            int matches = 0;
            void Consider(int start, bool wide) {
                if (!Matches(start, wide)) return;
                int length = start + (wide ? 20 : 12);
                if (length == bound - offset) {
                    candidate = length;
                    matches = -1;
                } else if (matches >= 0) {
                    candidate = length;
                    matches++;
                }
            }
            if (!zip64) Consider(0, false);
            Consider(0, true);
            if (signature) {
                if (!zip64) Consider(4, false);
                Consider(4, true);
            }
            if (matches == -1 || matches == 1) return candidate;
            if (matches > 1) throw new NotSupportedException("An ambiguous ZIP data descriptor cannot be copied without its exact width.");
        } else {
            int length = LengthAt(0);
            if (length == 0 && signature) length = LengthAt(4);
            if (length != 0) return length;
        }
        throw new InvalidDataException("ZIP data descriptor disagrees with its central record.");
    }
}
