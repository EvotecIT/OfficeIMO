using System.Management.Automation;
using System.Text;
using System.Threading;
using OfficeIMO.Archives;
using OfficeIMO.Core.Internal;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Archive;

/// <summary>Compresses a string, byte array or file into one gzip, Zstandard, xz, bzip2, LZ4, lzip or Brotli stream.</summary>
/// <para>Strings are encoded as UTF-8 unless -Encoding names another encoding. With -LiteralPath, the file is compressed into
/// -DestinationPath, which is published only when complete.</para>
/// <example><summary>Compress text to gzip bytes and a file to Zstandard.</summary>
/// <code>$bytes = ConvertTo-OfficeCompressedData -InputObject 'hello' -Method GZip
/// ConvertTo-OfficeCompressedData -LiteralPath ./data.json -DestinationPath ./data.json.zst -Method Zstandard</code></example>
/// <example><summary>Compress a small record against a trained dictionary.</summary>
/// <code>$dictionary = New-OfficeZstandardDictionary -Path ./samples/*.json
/// $bytes = ConvertTo-OfficeCompressedData -InputObject $json -Method Zstandard -ZstandardDictionary $dictionary</code></example>
/// <example><summary>Compress a large file to xz on eight threads, in 16 MB parts.</summary>
/// <code>ConvertTo-OfficeCompressedData -LiteralPath ./dump.sql -DestinationPath ./dump.sql.xz -Method Xz -PartSize 16MB -ThrottleLimit 8</code></example>
/// <example><summary>Compress a log to seekable Zstandard in 1 MB frames, so readers can decompress any range on its own.</summary>
/// <code>ConvertTo-OfficeCompressedData -LiteralPath ./app.log -DestinationPath ./app.log.zst -Method Zstandard -PartSize 1MB -SeekTable</code></example>
[Cmdlet(VerbsData.ConvertTo, "OfficeCompressedData", DefaultParameterSetName = "Data")]
[OutputType(typeof(byte[]), ParameterSetName = new[] { "Data" })]
[OutputType(typeof(FileInfo), ParameterSetName = new[] { "File" })]
public sealed class ConvertToOfficeCompressedDataCommand : OfficeCmdlet {
    private readonly CancellationTokenSource _stop = new();

    /// <summary>A string or byte array to compress.</summary>
    [Parameter(Mandatory = true, Position = 0, ValueFromPipeline = true, ParameterSetName = "Data"), ValidateNotNull]
    public object InputObject { get; set; } = string.Empty;

    /// <summary>The file to compress.</summary>
    [Parameter(Mandatory = true, ParameterSetName = "File"), ValidateNotNullOrEmpty]
    public string LiteralPath { get; set; } = string.Empty;

    /// <summary>The compressed file to create. It must not exist unless -Force is given.</summary>
    [Parameter(Mandatory = true, ParameterSetName = "File"), ValidateNotNullOrEmpty]
    public string DestinationPath { get; set; } = string.Empty;

    /// <summary>Replaces an existing destination file.</summary>
    [Parameter(ParameterSetName = "File")]
    public SwitchParameter Force { get; set; }

    /// <summary>GZip, Zstandard, Xz, BZip2, Lz4, Lzip or Brotli.</summary>
    [Parameter]
    public ArchiveCompression Method { get; set; } = ArchiveCompression.GZip;

    /// <summary>Encoder effort.</summary>
    [Parameter]
    public ArchiveCompressionLevel CompressionLevel { get; set; } = ArchiveCompressionLevel.Default;

    /// <summary>For Xz and Zstandard: encodes the data in independent parts of this many bytes, from 64 KB to 1 GB, so -ThrottleLimit
    /// threads can encode them at once. The output depends only on the input, the level and this size, never on
    /// -ThrottleLimit. Without it the data is encoded as one part on one thread.</summary>
    [Parameter, ValidateRange(64 * 1024, 1 << 30)]
    public int PartSize { get; set; }

    /// <summary>How many parts -PartSize gives are encoded at once. Defaults to 1. It never changes the output.</summary>
    [Parameter, ValidateRange(1, int.MaxValue)]
    public int ThrottleLimit { get; set; } = 1;

    /// <summary>For Zstandard with -PartSize: writes each part as its own frame and appends a seek table (the Zstandard seekable
    /// format), so a reader can decompress a range by decoding only the frames that hold it. Decoders that don't use the
    /// table decode the whole stream only if they read every frame of a multi-frame stream; one that stops after the first
    /// frame returns just the first part.</summary>
    [Parameter]
    public SwitchParameter SeekTable { get; set; }

    /// <summary>For Zstandard: compresses against this dictionary, from New-OfficeZstandardDictionary or a dictionary file
    /// such as one zstd --train wrote, so small inputs like its samples compress far smaller. Reading the result needs the
    /// same dictionary. It can't be combined with -PartSize.</summary>
    [Parameter, ZstandardDictionaryTransformation]
    public ZstandardDictionary? ZstandardDictionary { get; set; }

    /// <summary>Text encoding for a string: a name such as utf8 or unicode, a code page number or an Encoding object. Defaults to UTF-8 without a byte order mark.</summary>
    [Parameter(ParameterSetName = "Data")]
    [OfficeEncodingTransformation]
    public Encoding? Encoding { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        try {
            var options = new ArchiveCompressionOptions {
                CompressionLevel = CompressionLevel, MaxDegreeOfParallelism = ThrottleLimit, ZstandardSeekTable = SeekTable,
                ZstandardDictionary = ZstandardDictionary
            };
            if (MyInvocation.BoundParameters.ContainsKey(nameof(PartSize))) options.PartSize = PartSize;
            if (ParameterSetName == "File") {
                string source = OfficePath.ResolveInput(SessionState, LiteralPath, literal: true).Single();
                options.FileName = Path.GetFileName(source);
                string destination = ResolveOutputPath(DestinationPath);
                OfficeCompressedFile.Write(destination, Force, output => {
                    using var input = new FileStream(source, FileMode.Open, FileAccess.Read, FileShare.Read);
                    ArchiveCodec.Compress(input, output, Method, options, _stop.Token);
                });
                WriteObject(new FileInfo(destination));
                return;
            }
            byte[] bytes = OfficeArchiveCmdletSupport.ToBytes(InputObject, Encoding ?? new UTF8Encoding(false));
            using var compressed = new MemoryStream();
            ArchiveCodec.Compress(new MemoryStream(bytes, writable: false), compressed, Method, options, _stop.Token);
            WriteObject(compressed.ToArray(), enumerateCollection: false);
        } catch (OperationCanceledException) when (_stop.IsCancellationRequested) {
        } catch (Exception error) when (error is IOException or InvalidDataException or NotSupportedException or UnauthorizedAccessException or ArgumentException) {
            ItemError(error, "compression-failed", ParameterSetName == "File" ? LiteralPath : null);
        }
    }

    /// <inheritdoc />
    protected override void StopProcessing() => _stop.Cancel();
}

/// <summary>Decompresses one gzip, Zstandard, xz, bzip2, LZ4, lzip, Unix compress, Brotli or LZMA-alone stream.</summary>
/// <para>The method is detected from the content; Brotli and LZMA-alone have no signature and need -Method. The whole stream
/// is decoded and its checksums verified before anything is returned or published. With -LiteralPath, the result is written
/// to -DestinationPath.</para>
/// <example><summary>Decompress bytes to text and a file to a file.</summary>
/// <code>ConvertFrom-OfficeCompressedData -InputObject $bytes -AsString
/// ConvertFrom-OfficeCompressedData -LiteralPath ./data.json.zst -DestinationPath ./data.json</code></example>
/// <example><summary>Decompress a record compressed against a saved dictionary.</summary>
/// <code>ConvertFrom-OfficeCompressedData -LiteralPath ./record.json.zst -DestinationPath ./record.json -ZstandardDictionary ./records.dict</code></example>
[Cmdlet(VerbsData.ConvertFrom, "OfficeCompressedData", DefaultParameterSetName = "Data")]
[OutputType(typeof(byte[]), typeof(string), ParameterSetName = new[] { "Data" })]
[OutputType(typeof(FileInfo), ParameterSetName = new[] { "File" })]
public sealed class ConvertFromOfficeCompressedDataCommand : OfficeCmdlet {
    private readonly CancellationTokenSource _stop = new();

    /// <summary>The compressed bytes.</summary>
    [Parameter(Mandatory = true, Position = 0, ValueFromPipeline = true, ParameterSetName = "Data"), ValidateNotNull]
    public byte[] InputObject { get; set; } = Array.Empty<byte>();

    /// <summary>The compressed file.</summary>
    [Parameter(Mandatory = true, ParameterSetName = "File"), ValidateNotNullOrEmpty]
    public string LiteralPath { get; set; } = string.Empty;

    /// <summary>The file to create. It must not exist unless -Force is given.</summary>
    [Parameter(Mandatory = true, ParameterSetName = "File"), ValidateNotNullOrEmpty]
    public string DestinationPath { get; set; } = string.Empty;

    /// <summary>Replaces an existing destination file.</summary>
    [Parameter(ParameterSetName = "File")]
    public SwitchParameter Force { get; set; }

    /// <summary>The method, when it cannot be detected: Brotli or Lzma.</summary>
    [Parameter]
    public ArchiveCompression? Method { get; set; }

    /// <summary>Returns text instead of bytes.</summary>
    [Parameter(ParameterSetName = "Data")]
    public SwitchParameter AsString { get; set; }

    /// <summary>Text encoding for -AsString: a name such as utf8 or unicode, a code page number or an Encoding object. Defaults to UTF-8; a byte order mark selects its own encoding.</summary>
    [Parameter(ParameterSetName = "Data")]
    [OfficeEncodingTransformation]
    public Encoding? Encoding { get; set; }

    /// <summary>The Zstandard dictionary the data was compressed with, from New-OfficeZstandardDictionary or a dictionary
    /// file. It takes precedence over the one in -Options.</summary>
    [Parameter, ZstandardDictionaryTransformation]
    public ZstandardDictionary? ZstandardDictionary { get; set; }

    /// <summary>Finite limits for the decoded size and decoder memory.</summary>
    [Parameter, OfficeOptionsTransformation(typeof(ArchiveDecompressionOptions))]
    public ArchiveDecompressionOptions? Options { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        try {
            var options = Options ?? new ArchiveDecompressionOptions();
            ArchiveCompression? method = options.Method;
            ZstandardDictionary? dictionary = options.ZstandardDictionary;
            if (Method != null) options.Method = Method;
            if (ZstandardDictionary != null) options.ZstandardDictionary = ZstandardDictionary;
            try {
                if (ParameterSetName == "File") {
                    string source = OfficePath.ResolveInput(SessionState, LiteralPath, literal: true).Single();
                    string destination = ResolveOutputPath(DestinationPath);
                    OfficeCompressedFile.Write(destination, Force, output => {
                        using var input = new FileStream(source, FileMode.Open, FileAccess.Read, FileShare.Read);
                        ArchiveCodec.Decompress(input, output, options, _stop.Token);
                    });
                    WriteObject(new FileInfo(destination));
                    return;
                }
                using var decoded = new MemoryStream();
                ArchiveCodec.Decompress(new MemoryStream(InputObject, writable: false), decoded, options, _stop.Token);
                if (!AsString) {
                    WriteObject(decoded.ToArray(), enumerateCollection: false);
                    return;
                }
                decoded.Position = 0;
                using var reader = new StreamReader(decoded, Encoding ?? new UTF8Encoding(false), detectEncodingFromByteOrderMarks: true);
                WriteObject(reader.ReadToEnd());
            } finally {
                // The caller's options object is restored, so -Method and -ZstandardDictionary never change it.
                options.Method = method;
                options.ZstandardDictionary = dictionary;
            }
        } catch (OperationCanceledException) when (_stop.IsCancellationRequested) {
        } catch (Exception error) when (error is IOException or InvalidDataException or NotSupportedException or UnauthorizedAccessException or ArgumentException) {
            ItemError(error, "decompression-failed", ParameterSetName == "File" ? LiteralPath : null);
        }
    }

    /// <inheritdoc />
    protected override void StopProcessing() => _stop.Cancel();
}

/// <summary>Writes a file beside its destination and publishes it only when the write completes.</summary>
internal static class OfficeCompressedFile {
    internal static void Write(string destination, bool force, Action<Stream> write) {
        if (File.Exists(destination) && !force) throw new IOException("The destination exists. Use -Force to replace it: " + destination);
        string staged = destination + ".officeimo-" + Guid.NewGuid().ToString("N") + ".tmp";
        try {
            using (var output = new FileStream(staged, FileMode.CreateNew, FileAccess.Write)) write(output);
            // Without -Force a file created meanwhile is kept; with it the old file is replaced in one step.
            OfficeFileCommit.CommitTemporaryFileAtomically(staged, destination,
                force ? OfficeFileCommit.ConflictPolicy.Replace : OfficeFileCommit.ConflictPolicy.FailIfExists);
        } finally {
            if (File.Exists(staged)) File.Delete(staged);
        }
    }
}
