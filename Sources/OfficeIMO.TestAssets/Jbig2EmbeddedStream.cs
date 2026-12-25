namespace OfficeIMO.Tests;

/// <summary>
/// Turns a standalone JBIG2 file (Annex D, sequential or random access) into the segments of page 1 that a PDF embeds (D.3).
/// </summary>
internal static class Jbig2EmbeddedStream {
    internal static byte[] FromFile(byte[] file) {
        int position = 8;
        int flags = file[position++];
        if ((flags & 2) == 0) position += 4;
        bool sequential = (flags & 1) != 0;
        var output = new MemoryStream();
        var headers = new List<(int Start, int Length, uint DataLength, uint Page)>();
        while (position < file.Length) {
            int start = position;
            uint number = ReadUInt32(file, position);
            position += 4;
            int segmentFlags = file[position++];
            int referred = file[position] >> 5;
            if (referred == 7) {
                referred = (int)(ReadUInt32(file, position) & 0x1FFFFFFF);
                position += 4 + (referred + 8) / 8;
            } else {
                position++;
            }
            position += referred * (number <= 256 ? 1 : number <= 65536 ? 2 : 4);
            uint page = (segmentFlags & 0x40) != 0 ? ReadUInt32(file, position) : file[position];
            position += (segmentFlags & 0x40) != 0 ? 4 : 1;
            uint dataLength = ReadUInt32(file, position);
            position += 4;
            var header = (start, position - start, dataLength, page);
            if (sequential) {
                if (page <= 1) {
                    output.Write(file, start, position - start);
                    output.Write(file, position, (int)dataLength);
                }
                position += (int)dataLength;
            } else {
                headers.Add(header);
            }
            if ((segmentFlags & 0x3F) == 51) break;
        }
        foreach (var header in headers) {
            if (header.Page <= 1) {
                output.Write(file, header.Start, header.Length);
                output.Write(file, position, (int)header.DataLength);
            }
            position += (int)header.DataLength;
        }
        return output.ToArray();
    }

    private static uint ReadUInt32(byte[] data, int offset) =>
        (uint)(data[offset] << 24 | data[offset + 1] << 16 | data[offset + 2] << 8 | data[offset + 3]);
}
