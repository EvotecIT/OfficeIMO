using OfficeIMO.Core.Internal;

namespace OfficeIMO.Csv;

/// <summary>
/// Writes to a temporary file beside the destination and publishes it when closed. A write that fails, such as one past
/// MaxOutputBytes, discards the temporary file and leaves an existing destination untouched.
/// </summary>
internal sealed class CsvStagedFileStream : Stream
{
    private readonly string _targetPath;
    private readonly string _temporaryPath;
    private readonly OfficeFileCommit.ConflictPolicy _conflictPolicy;
    private readonly OfficeLimitedWriteStream _staged;
    private bool _failed;
    private bool _closed;

    internal CsvStagedFileStream(string path, CsvSaveOptions options, int bufferSize)
    {
        _targetPath = Path.GetFullPath(path);
        if (options.RefusesExistingFile && File.Exists(_targetPath))
        {
            throw new IOException($"The file '{_targetPath}' already exists.");
        }

        _conflictPolicy = options.RefusesExistingFile
            ? OfficeFileCommit.ConflictPolicy.FailIfExists
            : OfficeFileCommit.ConflictPolicy.Replace;
        _temporaryPath = OfficeFileCommit.CreateTemporaryPath(_targetPath);
        var file = new FileStream(_temporaryPath, FileMode.CreateNew, FileAccess.Write, FileShare.Read, bufferSize, FileOptions.SequentialScan);
        _staged = new OfficeLimitedWriteStream(file, options.MaxOutputBytes, leaveOpen: false);
    }

    public override bool CanRead => false;
    public override bool CanSeek => false;
    public override bool CanWrite => !_closed;
    public override long Length => _staged.Length;
    public override long Position { get => _staged.Position; set => throw new NotSupportedException(); }

    public override void Flush() => _staged.Flush();
    public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
    public override void SetLength(long value) => throw new NotSupportedException();

    public override void Write(byte[] buffer, int offset, int count)
    {
        try
        {
            _staged.Write(buffer, offset, count);
        }
        catch
        {
            _failed = true;
            throw;
        }
    }

    protected override void Dispose(bool disposing)
    {
        if (!disposing || _closed)
        {
            base.Dispose(disposing);
            return;
        }

        _closed = true;
        try
        {
            _staged.Dispose();
            if (!_failed) OfficeFileCommit.CommitTemporaryFile(_temporaryPath, _targetPath, _conflictPolicy);
        }
        finally
        {
            OfficeFileCommit.DeleteIfExists(_temporaryPath);
            base.Dispose(disposing);
        }
    }
}
