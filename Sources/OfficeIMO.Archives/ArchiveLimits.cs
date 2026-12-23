using OfficeIMO.Core.Internal.Cabinet;

namespace OfficeIMO.Archives;

internal sealed partial class ArchiveLimits {
    internal ArchiveLimits(ArchiveExtractionOptions options) {
        if (options.AllowedFormats != null) {
            AllowedFormats = new HashSet<ArchiveFormatKind>();
            foreach (ArchiveFormat format in options.AllowedFormats) {
                if (!format.TryGetKind(out ArchiveFormatKind kind)) throw new ArgumentOutOfRangeException(nameof(options.AllowedFormats));
                AllowedFormats.Add(kind);
            }
        }
        if (options.ZipLegacyCodePage <= 0) throw new ArgumentOutOfRangeException(nameof(options.ZipLegacyCodePage));
        ZipLegacyCodePage = options.ZipLegacyCodePage;
        if (options.TarLegacyCodePage <= 0) throw new ArgumentOutOfRangeException(nameof(options.TarLegacyCodePage));
        TarLegacyCodePage = options.TarLegacyCodePage;
        Rar5Dictionary = Positive(options.MaxRar5DictionaryBytes, nameof(options.MaxRar5DictionaryBytes));
        Window = Positive(options.MaxWindowBytes, nameof(options.MaxWindowBytes));
        ZipPassword = SevenZipPassword = Rar5Password = options.Password;
        if (options.MaxSevenZipPrefixBytes < 0 || options.MaxSevenZipPrefixBytes > SevenZip.SevenZipEnvelope.MaximumPrefix)
            throw new ArgumentOutOfRangeException(nameof(options.MaxSevenZipPrefixBytes));
        SevenZipPrefix = options.MaxSevenZipPrefixBytes;
        ArgumentOutOfRangeException.ThrowIfNegative(options.MaxZipPrefixBytes, nameof(options.MaxZipPrefixBytes));
        ZipPrefix = options.MaxZipPrefixBytes;
        Operation = options.OperationBudget ?? new ArchiveOperationBudget(new ArchiveOperationLimits {
            MaxInputBytes = long.MaxValue, MaxEntryCount = long.MaxValue, MaxExpandedBytes = long.MaxValue,
            MaxSelectedBytes = long.MaxValue, MaxDecompressionWorkBytes = long.MaxValue, MaxDepth = int.MaxValue
        });
        Operation.LimitCompressionRatio(options.MaxCompressionRatio);
        Input = Positive(options.MaxInputBytes, nameof(options.MaxInputBytes));
        Entries = checked((int)Positive(options.MaxEntryCount, nameof(options.MaxEntryCount)));
        Cabinets = checked((int)Positive(options.MaxCabinetCount, nameof(options.MaxCabinetCount)));
        Entry = Positive(options.MaxEntryBytes, nameof(options.MaxEntryBytes));
        Expanded = Positive(options.MaxExpandedBytes, nameof(options.MaxExpandedBytes));
        DecompressionWork = new OfficeCabinetWorkBudget(Positive(options.MaxDecompressionWorkBytes, nameof(options.MaxDecompressionWorkBytes)),
            (work, expanded) => Operation.Decode(expanded, work), bytes => Operation.Select(bytes),
            (expanded, work) => Operation.CheckRead(0, expanded, work));
        Metadata = Positive(options.MaxMetadataBytes, nameof(options.MaxMetadataBytes));
        Rows = checked((int)Positive(options.MaxTableRows, nameof(options.MaxTableRows)));
        Strings = checked((int)Positive(options.MaxStringPoolEntries, nameof(options.MaxStringPoolEntries)));
        Depth = checked((int)Positive(options.MaxPathDepth, nameof(options.MaxPathDepth)));
        PathLength = checked((int)Positive(options.MaxPathLength, nameof(options.MaxPathLength)));
        LinkPlan = new ArchiveLinkPlan(PathLength, Depth);
        Include = options.IncludeFile;
        if (options is ArchiveExtractionOptions extraction) {
            if (!Enum.IsDefined(typeof(ArchiveExtractionPermission), extraction.UnixPermissions))
                throw new ArgumentOutOfRangeException(nameof(extraction.UnixPermissions));
            if (!Enum.IsDefined(typeof(ArchiveExtractionLink), extraction.Links))
                throw new ArgumentOutOfRangeException(nameof(extraction.Links));
            Overwrite = extraction.FileConflict;
            UnixPermissions = extraction.UnixPermissions;
            Links = extraction.Links;
            if (!Enum.IsDefined(typeof(ArchiveUnsupportedMember), extraction.UnsupportedMembers))
                throw new ArgumentOutOfRangeException(nameof(extraction.UnsupportedMembers));
            UnsupportedMembers = extraction.UnsupportedMembers;
        }
        Progress = options.Progress;
        OpenDebAsPackage = options.OpenDebAsPackage;
        OpenPkgAsPackage = options.OpenPkgAsPackage;
        ArgumentOutOfRangeException.ThrowIfNegative(options.MaxTemporaryBytes, nameof(options.MaxTemporaryBytes));
        TemporaryBytes = options.MaxTemporaryBytes;
        DeferZipExpansionLimitsUntilRead = options.DeferZipExpansionLimitsUntilRead;
        DeferSevenZipEntrySizeLimitUntilRead = options.DeferSevenZipEntrySizeLimitUntilRead;
        DeferTarEntrySizeLimitUntilRead = options.DeferTarEntrySizeLimitUntilRead;
        DeferRar5EntrySizeLimitUntilRead = options.DeferRar5EntrySizeLimitUntilRead;
        DeferRarLegacyEntrySizeLimitUntilRead = options.DeferRarLegacyEntrySizeLimitUntilRead;
    }
    internal ArchiveOperationBudget Operation { get; }
    internal int? ZipLegacyCodePage { get; }
    internal int? TarLegacyCodePage { get; }
    internal long Rar5Dictionary { get; }
    internal long Window { get; }
    internal string? ZipPassword { get; }
    internal string? SevenZipPassword { get; private set; }
    internal string? Rar5Password { get; private set; }
    internal bool DeferZipExpansionLimitsUntilRead { get; }
    internal bool DeferSevenZipEntrySizeLimitUntilRead { get; }
    internal bool DeferTarEntrySizeLimitUntilRead { get; }
    internal bool DeferRar5EntrySizeLimitUntilRead { get; }
    internal bool DeferRarLegacyEntrySizeLimitUntilRead { get; }
    internal bool OpenDebAsPackage { get; }
    internal bool OpenPkgAsPackage { get; }
    internal int SevenZipPrefix { get; }
    internal int ZipPrefix { get; }
    internal long Input { get; }
    internal HashSet<ArchiveFormatKind>? AllowedFormats { get; }
    internal int Entries { get; }
    internal int Cabinets { get; }
    internal long Entry { get; }
    internal long TemporaryBytes { get; }
    internal long Expanded { get; }
    internal OfficeCabinetWorkBudget DecompressionWork { get; }
    internal long Metadata { get; }
    internal int Rows { get; }
    internal int Strings { get; }
    internal int Depth { get; }
    internal int PathLength { get; }
    internal Func<string, bool>? Include { get; }
    internal ArchiveExtractionPermission UnixPermissions { get; }
    internal ArchiveExtractionLink Links { get; }
    internal ArchiveUnsupportedMember UnsupportedMembers { get; }
    /// <summary>Members left out or moved by the unsupported member policy of the current extraction.</summary>
    internal List<ArchiveExtractionAdjustment> Adjusted { get; } = new();
    /// <summary>Link members staged by the current extraction, created after its files are published.</summary>
    internal ArchiveLinkPlan LinkPlan { get; }
    internal ArchiveExtractionConflict Overwrite { get; }
    internal IProgress<ArchiveProgress>? Progress { get; }
    private long _reportedBytes;

    internal void ReportFile(string path, int files, long length) {
        if (Progress == null) return;
        _reportedBytes += length;
        Progress.Report(new ArchiveProgress(path, files, null, _reportedBytes, null));
    }
    internal void ForgetPasswords() {
        SevenZipPassword = null;
        Rar5Password = null;
    }
    internal bool Select(string path, ArchiveEntryKind kind = ArchiveEntryKind.File) =>
        kind == ArchiveEntryKind.Directory ? Include == null : Include?.Invoke(path) ?? true;
    internal void CheckEntry(long bytes) {
        Check(bytes, Entry, nameof(ArchiveExtractionOptions.MaxEntryBytes));
    }
    internal static void Check(long value, long maximum, string limitName) {
        if (value < 0 || maximum < 0) throw ArchiveCorruption.Create("Archive sizes or counts cannot be negative.");
        if (value > maximum) throw Exceeded(limitName, maximum);
    }
    internal static OfficeLimitExceededException Exceeded(string limitName, long? maximum, Exception? inner = null) =>
        OfficeInspectionLimit.Exceeded("archives", limitName, maximum, inner);
    internal static void Add(ref long total, long bytes, long maximum, string limitName) {
        if (bytes < 0 || total < 0 || maximum < 0) throw ArchiveCorruption.Create("Archive aggregate sizes cannot be negative.");
        if (total > maximum || bytes > maximum - total) throw Exceeded(limitName, maximum);
        total += bytes;
    }
    /// <summary>Whether a member's declared size exceeds the ratio to its own compressed size, or to its containing
    /// folder's compressed size when members share a folder. Members without a known compressed size pass.</summary>
    internal static bool ExceedsCompressionRatio(ArchiveEntry entry, double ratio) {
        if (entry.CompressedLength is { } compressed && compressed > 0)
            return entry.Length > 0 && (double)entry.Length / compressed > ratio;
        if (entry.FolderCompressedBytes is { } folderCompressed && folderCompressed > 0 && entry.FolderExpandedBytes is { } folderExpanded)
            return (double)folderExpanded / folderCompressed > ratio;
        return false;
    }
    private static long Positive(long value, string name) => value > 0 ? value : throw new ArgumentOutOfRangeException(name);
}
