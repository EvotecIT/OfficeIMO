using System.Management.Automation;
using System.Text;
using System.Threading;
using OfficeIMO.Archives;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Archive;

/// <summary>Reads one archive member's content as text, as bytes, or into a file.</summary>
/// <para>The member is decoded and verified before anything is returned or written. Text uses UTF-8 unless -Encoding names
/// another encoding. -Destination writes the member to a new file; add -Force to replace an existing one.</para>
/// <example><summary>Read a text member and save a binary one.</summary>
/// <code>Get-OfficeArchiveEntryContent -LiteralPath ./site.zip -Entry 'docs/readme.md'
/// Get-OfficeArchiveEntryContent -LiteralPath ./site.zip -Entry 'images/logo.png' -Destination ./logo.png</code></example>
[Cmdlet(VerbsCommon.Get, "OfficeArchiveEntryContent", DefaultParameterSetName = "Text")]
[OutputType(typeof(string), ParameterSetName = new[] { "Text" })]
[OutputType(typeof(byte[]), ParameterSetName = new[] { "Bytes" })]
[OutputType(typeof(FileInfo), ParameterSetName = new[] { "File" })]
public sealed class GetOfficeArchiveEntryContentCommand : OfficeCmdlet {
    private readonly CancellationTokenSource _stop = new();

    /// <summary>Literal path to the archive or its first volume.</summary>
    [Parameter(Mandatory = true, Position = 0, ValueFromPipelineByPropertyName = true)]
    [Alias("FullName", "PSPath"), ValidateNotNullOrEmpty]
    public string LiteralPath { get; set; } = string.Empty;

    /// <summary>Additional volume paths in archive order.</summary>
    [Parameter]
    public string[] AdditionalVolume { get; set; } = Array.Empty<string>();

    /// <summary>The member's path with forward slashes, matched exactly. A name shared by several members must be selected with -Ordinal.</summary>
    [Parameter(Position = 1, ValueFromPipelineByPropertyName = true)]
    [Alias("Path")]
    public string? Entry { get; set; }

    /// <summary>The member's zero-based source ordinal, as Get-OfficeArchiveEntry reports it.</summary>
    [Parameter]
    public int? Ordinal { get; set; }

    /// <summary>Returns the content as one byte array.</summary>
    [Parameter(Mandatory = true, ParameterSetName = "Bytes")]
    public SwitchParameter AsByteStream { get; set; }

    /// <summary>Text encoding: a name such as utf8 or unicode, a code page number or an Encoding object. Defaults to UTF-8.</summary>
    [Parameter(ParameterSetName = "Text")]
    [OfficeEncodingTransformation]
    public Encoding? Encoding { get; set; }

    /// <summary>Writes the content to this file instead of returning it.</summary>
    [Parameter(Mandatory = true, ParameterSetName = "File"), ValidateNotNullOrEmpty]
    public string Destination { get; set; } = string.Empty;

    /// <summary>Replaces an existing destination file.</summary>
    [Parameter(ParameterSetName = "File")]
    public SwitchParameter Force { get; set; }

    /// <summary>Finite inspection limits and an optional password.</summary>
    [Parameter, OfficeOptionsTransformation(typeof(ArchiveReaderOptions))]
    public ArchiveReaderOptions? Options { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        if ((Entry == null) == (Ordinal == null)) {
            InvalidArgument(new ArgumentException("Supply either -Entry or -Ordinal."), LiteralPath);
            return;
        }
        try {
            string[] paths = GetOfficeArchiveCommand.ResolveVolumes(this, LiteralPath, AdditionalVolume);
            using ArchiveReader inspection = ArchiveReader.Open(paths, Options, _stop.Token);
            int ordinal = Ordinal ?? OfficeArchiveCmdletSupport.FindOrdinal(inspection.Entries.Select(entry => entry.Path).ToArray(), Entry!);
            if (ordinal < 0) throw new FileNotFoundException("The archive has no member named '" + Entry + "'.", Entry);
            if (ParameterSetName == "File") {
                string destination = ResolveOutputPath(Destination);
                OfficeCompressedFile.Write(destination, Force, output => inspection.CopyTo(ordinal, output, _stop.Token));
                WriteObject(new FileInfo(destination));
                return;
            }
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
            ItemError(error, "archive-read-failed", LiteralPath);
        }
    }

    /// <inheritdoc />
    protected override void StopProcessing() => _stop.Cancel();
}
