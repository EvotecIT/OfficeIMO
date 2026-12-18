using System.Management.Automation;
using System.Text;
using System.Threading;
using OfficeIMO.Archives;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Archive;

/// <summary>Reads one archive member's content as text or as bytes.</summary>
/// <para>The member is decoded and verified before anything is returned. Text uses UTF-8 unless -Encoding names
/// another encoding. To write members to files, use Expand-OfficeArchive -Entry.</para>
/// <example><summary>Read a text member and the bytes of a binary one.</summary>
/// <code>Get-OfficeArchiveEntryContent -Path ./site.zip -Entry 'docs/readme.md'
/// $logo = Get-OfficeArchiveEntryContent -Path ./site.zip -Entry 'images/logo.png' -AsByteStream</code></example>
/// <example>
///   <summary>Save a member to a file.</summary>
///   <code>$bytes = Get-OfficeArchiveEntryContent -Path ./site.zip -Entry 'images/logo.png' -AsByteStream
/// [System.IO.File]::WriteAllBytes((Join-Path -Path $PWD -ChildPath 'logo.png'), $bytes)</code>
///   <para>Reads a verified member as bytes and writes them to a new file.</para>
/// </example>
[Cmdlet(VerbsCommon.Get, "OfficeArchiveEntryContent", DefaultParameterSetName = PathTextSet)]
[OutputType(typeof(string), ParameterSetName = new[] { PathTextSet, LiteralPathTextSet })]
[OutputType(typeof(byte[]), ParameterSetName = new[] { PathBytesSet, LiteralPathBytesSet })]
public sealed class GetOfficeArchiveEntryContentCommand : OfficeCmdlet {
    private const string PathTextSet = "PathText", PathBytesSet = "PathBytes", LiteralPathTextSet = "LiteralPathText", LiteralPathBytesSet = "LiteralPathBytes";
    private readonly CancellationTokenSource _stop = new();

    /// <summary>Path to the archive or its first volume, with FileSystem wildcard expansion. It must match one file.</summary>
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = PathTextSet)]
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = PathBytesSet)]
    [SupportsWildcards, ValidateNotNullOrEmpty]
    public string Path { get; set; } = string.Empty;

    /// <summary>Literal path to the archive or its first volume. Binds from the pipeline by property name, including FullName and PSPath.</summary>
    [Parameter(Mandatory = true, ValueFromPipelineByPropertyName = true, ParameterSetName = LiteralPathTextSet)]
    [Parameter(Mandatory = true, ValueFromPipelineByPropertyName = true, ParameterSetName = LiteralPathBytesSet)]
    [Alias("FullName", "PSPath"), ValidateNotNullOrEmpty]
    public string LiteralPath { get; set; } = string.Empty;

    /// <summary>Additional volume paths in archive order.</summary>
    [Parameter]
    public string[] AdditionalVolume { get; set; } = Array.Empty<string>();

    /// <summary>The member's path with forward slashes, matched exactly. A name shared by several members must be selected with -Ordinal.</summary>
    [Parameter(Position = 1)]
    public string? Entry { get; set; }

    /// <summary>The member's zero-based source ordinal, as Get-OfficeArchiveEntry reports it. Members piped from Get-OfficeArchiveEntry bind here.</summary>
    [Parameter(ValueFromPipelineByPropertyName = true)]
    public int? Ordinal { get; set; }

    /// <summary>Returns the content as one byte array instead of text.</summary>
    [Parameter(Mandatory = true, ParameterSetName = PathBytesSet)]
    [Parameter(Mandatory = true, ParameterSetName = LiteralPathBytesSet)]
    public SwitchParameter AsByteStream { get; set; }

    /// <summary>Text encoding: a name such as utf8 or unicode, a code page number or an Encoding object. Defaults to UTF-8.</summary>
    [Parameter(ParameterSetName = PathTextSet)]
    [Parameter(ParameterSetName = LiteralPathTextSet)]
    [OfficeEncodingTransformation]
    public Encoding? Encoding { get; set; }

    /// <summary>Finite inspection limits and an optional password.</summary>
    [Parameter, OfficeOptionsTransformation(typeof(ArchiveReaderOptions))]
    public ArchiveReaderOptions? Options { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        bool literal = ParameterSetName.StartsWith(OfficeArchiveCmdletSupport.LiteralPathSet, StringComparison.Ordinal);
        string input = literal ? LiteralPath : Path;
        if ((Entry == null) == (Ordinal == null)) {
            InvalidArgument(new ArgumentException("Supply either -Entry or -Ordinal."), input);
            return;
        }
        try {
            string archive = OfficeArchiveCmdletSupport.ResolveArchives(this, input, literal, single: true)[0];
            string[] paths = OfficeArchiveCmdletSupport.Volumes(this, archive, AdditionalVolume);
            using ArchiveReader inspection = ArchiveReader.Open(paths, Options, _stop.Token);
            int ordinal = Ordinal ?? OfficeArchiveCmdletSupport.FindOrdinal(inspection.Entries.Select(entry => entry.Path).ToArray(), Entry!);
            if (ordinal < 0) throw new FileNotFoundException("The archive has no member named '" + Entry + "'.", Entry);
            using var content = new MemoryStream();
            inspection.CopyTo(ordinal, content, _stop.Token);
            byte[] bytes = content.ToArray();
            if (AsByteStream) WriteObject(bytes, enumerateCollection: false);
            else {
                using var reader = new StreamReader(new MemoryStream(bytes), Encoding ?? new UTF8Encoding(false), detectEncodingFromByteOrderMarks: true);
                WriteObject(reader.ReadToEnd());
            }
        } catch (OperationCanceledException) when (_stop.IsCancellationRequested) {
        } catch (Exception error) when (error is IOException or InvalidDataException or NotSupportedException or UnauthorizedAccessException or ArgumentException) {
            ItemError(error, "archive-read-failed", input);
        }
    }

    /// <inheritdoc />
    protected override void StopProcessing() => _stop.Cancel();
}
