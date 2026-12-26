namespace OfficeIMO.BrowserData;

/// <summary>The pages a write-ahead log holds up to its last complete transaction.</summary>
internal sealed class SqliteLog {
    internal const int HeaderLength = 32;
    private const int FrameHeaderLength = 24;

    private SqliteLog(int pageSize) => PageSize = pageSize;

    internal int PageSize { get; }

    /// <summary>Size of the database after the last complete transaction, in pages.</summary>
    internal uint PageCount { get; private set; }

    /// <summary>Where the newest content of each page starts.</summary>
    internal Dictionary<uint, long> Pages { get; } = new();

    /// <summary>
    /// Reads the frames that belong to the log's current use: their salts match its header and their checksums, which run
    /// from the start of the file, are right. What follows is older or incomplete.
    /// </summary>
    internal static SqliteLog? Read(Stream log, CancellationToken cancellationToken) {
        var header = new byte[HeaderLength];
        log.Position = 0;
        if (SqliteDatabase.Fill(log, header, header.Length) < header.Length) return null;
        uint signature = SqliteDatabase.Number(header, 0);
        long size = SqliteDatabase.Number(header, 8);
        if ((signature | 1) != 0x377F0683 || size is < 512 or > 65536 || (size & size - 1) != 0) return null;
        bool isBigEndian = (signature & 1) == 1;
        uint first = 0, second = 0;
        Add(header, 0, 24, isBigEndian, ref first, ref second);
        if (first != SqliteDatabase.Number(header, 24) || second != SqliteDatabase.Number(header, 28)) return null;
        if (SqliteDatabase.Number(header, 4) != 3007000) throw new NotSupportedException("The write-ahead log was made by a newer SQLite version that this library can't read.");

        var result = new SqliteLog((int)size);
        var frame = new byte[FrameHeaderLength + size];
        var open = new Dictionary<uint, long>();
        for (long position = HeaderLength; SqliteDatabase.Fill(log, frame, frame.Length) == frame.Length; position += frame.Length) {
            cancellationToken.ThrowIfCancellationRequested();
            uint page = SqliteDatabase.Number(frame, 0), count = SqliteDatabase.Number(frame, 4);
            if (page == 0 || SqliteDatabase.Number(frame, 8) != SqliteDatabase.Number(header, 16) || SqliteDatabase.Number(frame, 12) != SqliteDatabase.Number(header, 20)) break;
            Add(frame, 0, 8, isBigEndian, ref first, ref second);
            Add(frame, FrameHeaderLength, (int)size, isBigEndian, ref first, ref second);
            if (first != SqliteDatabase.Number(frame, 16) || second != SqliteDatabase.Number(frame, 20)) break;
            open[page] = position + FrameHeaderLength;
            // Only the last frame of a transaction states the size of the database.
            if (count == 0) continue;
            foreach (KeyValuePair<uint, long> changed in open) result.Pages[changed.Key] = changed.Value;
            open.Clear();
            result.PageCount = count;
        }
        return result;
    }

    private static void Add(byte[] bytes, int start, int length, bool isBigEndian, ref uint first, ref uint second) {
        unchecked {
            for (int position = start; position < start + length; position += 8) {
                first += Word(bytes, position, isBigEndian) + second;
                second += Word(bytes, position + 4, isBigEndian) + first;
            }
        }
    }

    private static uint Word(byte[] bytes, int position, bool isBigEndian) => isBigEndian ? SqliteDatabase.Number(bytes, position)
        : (uint)(bytes[position] | bytes[position + 1] << 8 | bytes[position + 2] << 16 | bytes[position + 3] << 24);
}
