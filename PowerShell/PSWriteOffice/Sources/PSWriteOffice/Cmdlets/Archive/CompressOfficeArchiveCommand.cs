using System.Management.Automation;
using System.Threading;
using OfficeIMO.Archives;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Archive;

/// <summary>Creates an archive from files and folders.</summary>
/// <para>A file is stored under its name and a folder under its own name, with everything beneath it. The format follows the
/// destination's extension (.zip, .7z, .tar, .tar.gz, .tgz, .tar.zst, .tar.xz, .tar.bz2, .tar.lz4, .tar.lz, .cpio, .a,
/// .iso or .cab) unless -Format names one. The archive is written beside the destination and published only when complete.
/// An existing destination is replaced unless -NoClobber is given. Split output (-VolumeSize) needs unused destination paths.</para>
/// <example><summary>Archive a folder and a file as .tar.gz.</summary>
/// <code>Compress-OfficeArchive -Path ./reports, ./summary.xlsx -OutputPath ./reports.tar.gz</code></example>
/// <example><summary>Create an LZX cabinet and extract its files.</summary>
/// <code>Compress-OfficeArchive -Path ./reports -OutputPath ./reports.cab -CabCompression Lzx
/// Expand-OfficeArchive -Path ./reports.cab -OutputDirectory ./restored</code></example>
/// <example><summary>Archive a build folder as a split ZIP of 100 MB volumes.</summary>
/// <code>Compress-OfficeArchive -Path ./publish -OutputPath ./publish.zip -VolumeSize 100MB</code></example>
/// <example><summary>On Linux or macOS with PowerShell 7, archive a folder keeping Unix permissions and symbolic links.</summary>
/// <code>Compress-OfficeArchive -Path ./publish -OutputPath ./publish.tar.gz -PreserveUnixPermissions -StoreSymbolicLinks</code></example>
/// <example><summary>Archive the files Get-ChildItem returns, at the smallest size.</summary>
/// <code>Get-ChildItem ./logs -Filter *.log | Compress-OfficeArchive -OutputPath ./logs.7z -CompressionLevel Smallest</code></example>
/// <example><summary>Archive a folder as .tar.zst on eight threads, in 16 MB parts.</summary>
/// <code>Compress-OfficeArchive -Path ./data -OutputPath ./data.tar.zst -PartSize 16MB -ThrottleLimit 8</code></example>
[Cmdlet(VerbsData.Compress, "OfficeArchive", SupportsShouldProcess = true, DefaultParameterSetName = OfficeArchiveCmdletSupport.PathSet)]
[OutputType(typeof(FileInfo))]
public sealed class CompressOfficeArchiveCommand : OfficeCmdlet {
    private readonly CancellationTokenSource _stop = new();
    private readonly List<string> _sources = new();
    private bool _failed;

    /// <summary>Files and folders to archive, with FileSystem wildcard expansion.</summary>
    [Parameter(Mandatory = true, Position = 0, ValueFromPipeline = true, ParameterSetName = OfficeArchiveCmdletSupport.PathSet)]
    [SupportsWildcards, ValidateNotNullOrEmpty]
    public string[] Path { get; set; } = Array.Empty<string>();

    /// <summary>Literal paths of files and folders to archive. Binds from FullName and PSPath on pipeline input.</summary>
    [Parameter(Mandatory = true, ValueFromPipelineByPropertyName = true, ParameterSetName = OfficeArchiveCmdletSupport.LiteralPathSet)]
    [Alias("FullName", "PSPath"), ValidateNotNullOrEmpty]
    public string[] LiteralPath { get; set; } = Array.Empty<string>();

    /// <summary>The archive to create.</summary>
    [Parameter(Mandatory = true), ValidateNotNullOrEmpty]
    public string OutputPath { get; set; } = string.Empty;

    /// <summary>Refuse to replace an existing archive. Without it a single-file archive replaces the file; split volumes always need unused paths.</summary>
    [Parameter]
    public SwitchParameter NoClobber { get; set; }

    /// <summary>The archive format, such as Zip, TarGZip or SevenZip. Defaults to the one the destination's extension names.</summary>
    [Parameter]
    public ArchiveFormat? Format { get; set; }

    /// <summary>Compression for CAB files only. MsZip is the default. Lzx uses a 32 KiB window.</summary>
    [Parameter, ValidateSet("MsZip", "Lzx")]
    [PSDefaultValue(Help = nameof(ArchiveCompression.MsZip))]
    public ArchiveCompression CabCompression { get; set; } = ArchiveCompression.MsZip;

    /// <summary>Encoder effort. For CAB this applies only to MsZip.</summary>
    [Parameter]
    public ArchiveCompressionLevel CompressionLevel { get; set; } = ArchiveCompressionLevel.Default;

    /// <summary>For .tar.xz and .tar.zst: encodes the data in independent parts of this many bytes, from 64 KB to 1 GB, so -ThrottleLimit
    /// threads can encode them at once. The output depends only on the input, the level and this size, never on
    /// -ThrottleLimit. Without it the data is encoded as one part on one thread.</summary>
    [Parameter, ValidateRange(64 * 1024, 1 << 30)]
    public int PartSize { get; set; }

    /// <summary>How many parts -PartSize gives are encoded at once. Defaults to 1. It never changes the output.</summary>
    [Parameter, ValidateRange(1, int.MaxValue)]
    public int ThrottleLimit { get; set; } = 1;

    /// <summary>Records each file's last write time. Off by default so the same files always give the same archive bytes.</summary>
    [Parameter]
    public SwitchParameter PreserveFileTimes { get; set; }

    /// <summary>Records each file's and folder's Unix permission bits on Linux and macOS. Off by default, which writes rw-r--r--
    /// files and rwxr-xr-x folders.</summary>
    [Parameter]
    public SwitchParameter PreserveUnixPermissions { get; set; }

    /// <summary>Stores symbolic links inside archived folders as links, without following them. Off by default, which refuses
    /// folders that contain symbolic links. Needs PowerShell 7; Windows PowerShell 5.1 refuses it.</summary>
    [Parameter]
    public SwitchParameter StoreSymbolicLinks { get; set; }

    /// <summary>Splits the archive into volumes of at most this many bytes, 64 KB or more. A ZIP becomes a split ZIP whose last
    /// volume is the destination (name.z01, name.z02, ..., name.zip); other formats become numbered slices (name.001,
    /// name.002, ...). Every volume is returned.</summary>
    [Parameter, ValidateRange(ArchiveWriterOptions.MinimumVolumeSize, long.MaxValue)]
    public long VolumeSize { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        bool literal = ParameterSetName == OfficeArchiveCmdletSupport.LiteralPathSet;
        foreach (string path in literal ? LiteralPath : Path) {
            try { _sources.AddRange(OfficePath.ResolveInput(SessionState, path, literal, allowDirectory: true)); }
            catch (Exception error) when (error is IOException or UnauthorizedAccessException or ArgumentException) {
                // A missing source would leave the archive incomplete, so no archive is written.
                _failed = true;
                ItemError(error, "archive-source-unreadable", path);
            }
        }
    }

    /// <inheritdoc />
    protected override void EndProcessing() {
        if (_failed || _sources.Count == 0) return;
        string destination = ResolveOutputPath(OutputPath);
        ArchiveFormat? format = Format ?? ArchiveFormat.FromFileName(destination);
        if (format == null) {
            InvalidArgument(new ArgumentException("The destination's extension does not name an archive format. Use -Format."), OutputPath);
            return;
        }
        if (!ShouldProcess(destination, "Create " + format + " archive")) return;
        var progress = new OfficeArchiveProgress(this, "Compress archive");
        try {
            var entries = new List<ArchiveWriteEntry>();
            foreach (string source in _sources) {
                if (Directory.Exists(source)) {
                    string name = System.IO.Path.GetFileName(source.TrimEnd(System.IO.Path.DirectorySeparatorChar, System.IO.Path.AltDirectorySeparatorChar));
                    entries.AddRange(ArchiveWriteEntry.FromDirectory(source, PreserveFileTimes, PreserveUnixPermissions, name,
                        StoreSymbolicLinks, _stop.Token));
                } else {
                    entries.Add(ArchiveWriteEntry.FromFile(source, PreserveFileTimes, PreserveUnixPermissions));
                }
            }
            // CAB and ar hold files only; their folders come from the file paths.
            if (format.Value.Container is ArchiveContainer.Cab or ArchiveContainer.Ar) entries.RemoveAll(entry => entry.IsDirectory);
            ArchiveWriterOptions options = MyInvocation.BoundParameters.ContainsKey(nameof(CabCompression))
                ? new CabArchiveWriterOptions { Compression = CabCompression } : new ArchiveWriterOptions();
            options.FileConflict = NoClobber ? OfficeFileConflictPolicy.Fail : OfficeFileConflictPolicy.Replace;
            options.CompressionLevel = CompressionLevel;
            options.Progress = progress;
            options.MaxDegreeOfParallelism = ThrottleLimit;
            if (MyInvocation.BoundParameters.ContainsKey(nameof(PartSize))) options.PartSize = PartSize;
            if (MyInvocation.BoundParameters.ContainsKey(nameof(VolumeSize))) options.VolumeSize = VolumeSize;
            using ArchiveWriter writer = ArchiveWriter.Create(destination, format.Value, options);
            foreach (ArchiveWriteEntry entry in entries) writer.Add(entry, _stop.Token);
            writer.Complete();
            foreach (string published in writer.PublishedPaths) WriteObject(new FileInfo(published));
        } catch (OperationCanceledException) when (_stop.IsCancellationRequested) {
        } catch (Exception error) when (error is IOException or InvalidDataException or NotSupportedException or UnauthorizedAccessException or ArgumentException) {
            ItemError(error, "archive-creation-failed", OutputPath);
        } finally {
            progress.Complete();
        }
    }

    /// <inheritdoc />
    protected override void StopProcessing() => _stop.Cancel();
}
