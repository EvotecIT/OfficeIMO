using System.Management.Automation;
using System.Threading;
using OfficeIMO.Archives;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Archive;

/// <summary>Trains a Zstandard dictionary from sample files, for compressing many small, similar inputs.</summary>
/// <para>Each file is one sample, such as a JSON record, log message or small document, as it will be compressed later. The
/// dictionary keeps content that several samples share, with entropy tables for them, so later inputs like them compress
/// far smaller. Pass it to -ZstandardDictionary of ConvertTo-OfficeCompressedData, and of ConvertFrom-OfficeCompressedData to
/// read the result. With -OutputPath it is also saved, in the format zstd -D reads, and both cmdlets take that file's
/// path in place of the dictionary.</para>
/// <example><summary>Train on sample records, then compress and decompress a record with the dictionary.</summary>
/// <code>$dictionary = New-OfficeZstandardDictionary -Path ./samples/*.json -OutputPath ./records.dict
/// $bytes = ConvertTo-OfficeCompressedData -LiteralPath ./record.json -OutputPath ./record.json.zst -Method Zstandard -ZstandardDictionary $dictionary
/// ConvertFrom-OfficeCompressedData -LiteralPath ./record.json.zst -OutputPath ./record.restored.json -ZstandardDictionary ./records.dict</code></example>
/// <example>
///   <summary>Train and save a dictionary.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>New-OfficeZstandardDictionary -Path ./samples/*.json -MaxSize 64KB -OutputPath ./records.dict -Force</code>
///   <para>Saves a 64 KB dictionary that zstd -D and the compression cmdlets read.</para>
/// </example>
[Cmdlet(VerbsCommon.New, "OfficeZstandardDictionary")]
[OutputType(typeof(ZstandardDictionary))]
public sealed class NewOfficeZstandardDictionaryCommand : OfficeCmdlet {
    private readonly CancellationTokenSource _stop = new();
    private readonly List<string> _paths = new();

    /// <summary>The sample files. Wildcards are expanded.</summary>
    [Parameter(Mandatory = true, Position = 0, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true), Alias("FullName"), SupportsWildcards, ValidateNotNullOrEmpty]
    public string[] Path { get; set; } = Array.Empty<string>();

    /// <summary>The largest dictionary to write, from 1 KB to 4 MB. Defaults to 110 KB.</summary>
    [Parameter, ValidateRange(1024, 4 * 1024 * 1024)]
    public int MaxSize { get; set; } = 110 * 1024;

    /// <summary>The dictionary ID that compressed data records. Defaults to one derived from the dictionary content.</summary>
    [Parameter, ValidateRange(1u, uint.MaxValue)]
    public uint Id { get; set; }

    /// <summary>Also saves the dictionary to this file. It must not exist unless -Force is given.</summary>
    [Parameter, ValidateNotNullOrEmpty]
    public string? OutputPath { get; set; }

    /// <summary>Replaces an existing -OutputPath file.</summary>
    [Parameter]
    public SwitchParameter Force { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() => _paths.AddRange(OfficePath.ResolveInputs(this, Path, literal: false));

    /// <inheritdoc />
    protected override void EndProcessing() {
        try {
            uint? id = MyInvocation.BoundParameters.ContainsKey(nameof(Id)) ? Id : null;
            ZstandardDictionary dictionary = ZstandardDictionary.Train(_paths.Select(File.ReadAllBytes), MaxSize, id, _stop.Token);
            _stop.Token.ThrowIfCancellationRequested();
            if (OutputPath != null) {
                byte[] bytes = dictionary.ToArray();
                OfficeFile.Write(ResolveOutputPath(OutputPath), output => output.Write(bytes, 0, bytes.Length),
                    Force ? OfficeFileConflictPolicy.Replace : OfficeFileConflictPolicy.Fail);
            }
            WriteObject(dictionary);
        } catch (OperationCanceledException) when (_stop.IsCancellationRequested) {
        } catch (Exception error) when (error is IOException or UnauthorizedAccessException or ArgumentException) {
            ItemError(error, "dictionary-training-failed", OutputPath);
        }
    }

    /// <inheritdoc />
    protected override void StopProcessing() => _stop.Cancel();
}
