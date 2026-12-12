namespace OfficeIMO.Project;

/// <summary>Field IDs and offsets relative to the second length word, followed by UTF-16 slots.</summary>
internal static class ProjectNativeAliases {
    internal static Dictionary<uint, ProjectNativeValue> Read(ProjectNativeValue data, CancellationToken token, out int end) {
        int length = data.Int32();
        int count = data.Int32(8);
        if (length < 8 || length > data.Length - 4 || data.Int32(4) != length || count < 0 ||
            count > (length - 8) / 10 || count == 0 && length != 8)
            throw new InvalidDataException("Invalid native alias envelope.");
        end = length + 4;
        var entries = new Dictionary<uint, ProjectNativeValue>();
        int first = 8 + count * 8;
        // Older OfficeIMO output interleaved multiple padded slots with their IDs.
        bool interleaved = count > 1 && (length - 8) % 112 == 0 && (length - 8) / 112 == count && data.Int32(16) == 16;
        for (int i = 0; i < count; i++) {
            token.ThrowIfCancellationRequested();
            int offset = 12 + i * (interleaved ? 112 : 8);
            uint id = data.UInt32(offset);
            if (entries.ContainsKey(id)) throw new InvalidDataException("Duplicate custom-field alias.");
            int start = data.Int32(offset + 4);
            if (interleaved) {
                if (start != 16) throw new InvalidDataException("Invalid legacy alias offset.");
                start = offset + 4;
            }
            int next = interleaved ? start + 104 : i + 1 == count ? length : data.Int32(offset + 12);
            if (start < first && !interleaved || i == 0 && !interleaved && start != first ||
                next > length || start < 0 || start >= next || (next - start) % 2 != 0 || next - start > 104)
                throw new InvalidDataException("Invalid native alias offsets.");
            var slot = data.Slice(start + 4, next - start);
            if (slot.UInt16(slot.Length - 2) != 0) throw new InvalidDataException("Unterminated native alias.");
            entries.Add(id, slot);
        }
        return entries;
    }

    internal static void Write(BinaryWriter writer, Dictionary<uint, byte[]> entries, CancellationToken token) {
        int offset = checked(8 + entries.Count * 8);
        int length = checked(offset + entries.Values.Sum(bytes => bytes.Length));
        writer.Write(length);
        writer.Write(length);
        writer.Write(entries.Count);
        // Project discards the entire alias set if its ID directory is unsorted.
        var ordered = entries.OrderBy(entry => entry.Key).ToArray();
        foreach (var entry in ordered) {
            token.ThrowIfCancellationRequested();
            writer.Write(entry.Key);
            writer.Write(offset);
            offset += entry.Value.Length;
        }
        foreach (var entry in ordered) {
            var bytes = entry.Value;
            token.ThrowIfCancellationRequested();
            writer.Write(bytes);
        }
    }
}
