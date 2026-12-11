using System.Management.Automation;
using System.Threading;
using OfficeIMO.Archives;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Archive;

/// <summary>Trains a Zstandard dictionary from sample files, for compressing many small, similar inputs.</summary>
/// <para>Each file is one sample, such as a JSON record, log message or small document, as it will be compressed later. The
/// dictionary keeps content that several samples share, with entropy tables for them, so later inputs like them compress
/// far smaller. Pass it to ConvertTo-OfficeCompressedData -ZstandardDictionary, and to ConvertFrom-OfficeCompressedData
/// through -Options to read the result. With -DestinationPath it is also saved, in the format zstd -D reads.</para>
/// <example><summary>Train on sample records, then compress and decompress a record with the dictionary.</summary>
/// <code>$dictionary = New-OfficeZstandardDictionary -Path ./samples/*.json -DestinationPath ./records.dict
/// $bytes = ConvertTo-OfficeCompressedData -LiteralPath ./record.json -DestinationPath ./record.json.zst -Method Zstandard -ZstandardDictionary $dictionary
/// ConvertFrom-OfficeCompressedData -LiteralPath ./record.json.zst -DestinationPath ./record.json -Options @{ ZstandardDictionary = $dictionary }</code></example>
/// <example><summary>Load a dictionary saved earlier or trained by zstd --train.</summary>
/// <code>$dictionary = [OfficeIMO.Archives.ZstandardDictionary]::Load([IO.File]::ReadAllBytes('./records.dict'))</code></example>
[Cmdlet(VerbsCommon.New, "OfficeZstandardDictionary")]
[OutputType(typeof(ZstandardDictionary))]
public sealed class NewOfficeZstandardDictionaryCommand : OfficeCmdlet {
    private readonly CancellationTokenSource _stop = new();
    private readonly List<string> _paths = new();

    /// <summary>The sample files. Wildcards are expanded.</summary>
    [Parameter(Mandatory = true, Position = 0, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true), Alias("FullName"), ValidateNotNullOrEmpty]
    public string[] Path { get; set; } = Array.Empty<string>();

    /// <summary>The largest dictionary to write, from 1 KB to 4 MB. Defaults to 110 KB.</summary>
    [Parameter, ValidateRange(1024, 4 * 1024 * 1024)]
    public int MaxSize { get; set; } = 110 * 1024;

    /// <summary>The dictionary ID that compressed data records. Defaults to one derived from the dictionary content.</summary>
    [Parameter, ValidateRange(1u, uint.MaxValue)]
    public uint Id { get; set; }

    /// <summary>Also saves the dictionary to this file. It must not exist unless -Force is given.</summary>
    [Parameter, ValidateNotNullOrEmpty]
    public string? DestinationPath { get; set; }

    /// <summary>Replaces an existing -DestinationPath file.</summary>
    [Parameter]
    public SwitchParameter Force { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() => _paths.AddRange(OfficePath.ResolveInputs(this, Path, literal: false));

    /// <inheritdoc />
    protected override void EndProcessing() {
        try {
            byte[][] samples = _paths.Select(File.ReadAllBytes).ToArray();
            uint? id = MyInvocation.BoundParameters.ContainsKey(nameof(Id)) ? Id : null;
            ZstandardDictionary dictionary = ZstandardDictionary.Train(samples, MaxSize, id, _stop.Token);
            if (DestinationPath != null) {
                byte[] bytes = dictionary.ToArray();
                OfficeCompressedFile.Write(ResolveOutputPath(DestinationPath), Force, output => output.Write(bytes, 0, bytes.Length));
            }
            WriteObject(dictionary);
        } catch (OperationCanceledException) when (_stop.IsCancellationRequested) {
        } catch (Exception error) when (error is IOException or UnauthorizedAccessException or ArgumentException) {
            ItemError(error, "dictionary-training-failed", DestinationPath);
        }
    }

    /// <inheritdoc />
    protected override void StopProcessing() => _stop.Cancel();
}
