namespace OfficeIMO.Archives;

/// <summary>How an xz or Zstandard writer splits its input into independently encoded parts.</summary>
internal readonly struct ArchivePartEncoding {
    internal const int MinimumPartSize = 64 * 1024;
    internal const int MaximumPartSize = 1 << 30;

    internal ArchivePartEncoding(int? partSize, int maxDegreeOfParallelism, bool seekTable = false) {
        PartSize = partSize ?? 0;
        MaxDegreeOfParallelism = maxDegreeOfParallelism;
        SeekTable = seekTable;
    }

    /// <summary>Bytes per part, or zero to encode the input as one sequential part.</summary>
    internal int PartSize { get; }
    internal int MaxDegreeOfParallelism { get; }
    internal bool Enabled => PartSize > 0;
    /// <summary>Zstandard only: each part is a whole frame, and a seek table follows the last one.</summary>
    internal bool SeekTable { get; }

    internal static int? ValidatePartSize(int? value) {
        if (value is < MinimumPartSize or > MaximumPartSize)
            throw new ArgumentOutOfRangeException(nameof(value), "A part holds from 64 KiB to 1 GiB.");
        return value;
    }

    internal static int ValidateParallelism(int value) {
        if (value < 1) throw new ArgumentOutOfRangeException(nameof(value), "At least one part is encoded at a time.");
        return value;
    }
}
