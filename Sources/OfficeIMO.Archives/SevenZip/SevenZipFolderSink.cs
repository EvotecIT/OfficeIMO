using OfficeIMO.Archives.Compression;
using OfficeIMO.Drawing;

namespace OfficeIMO.Archives.SevenZip;

/// <summary>Checks incremental folder and substream CRCs while forwarding selected extents to private staging.</summary>
internal sealed class SevenZipFolderSink : LzmaOutputSink, IDisposable {
    private readonly SevenZipFolder _folder;
    private readonly Func<int, Stream?> _openOutput;
    private readonly bool _leaveOutputOpen;
    private readonly CancellationToken _token;
    private readonly DeltaFilter? _filter;
    private readonly BranchFilterDecoder? _branchFilter;
    private readonly byte[]? _filtered;
    private int _extentIndex;
    private Stream? _output;
    private bool _extentStarted;
    private long _extentWritten;
    private uint _folderCrc = OfficePngCrc32.Begin();
    private uint _extentCrc = OfficePngCrc32.Begin();

    internal SevenZipFolderSink(SevenZipFolder folder, Func<int, Stream?> openOutput, bool leaveOutputOpen,
        CancellationToken token) {
        _folder = folder;
        _openOutput = openOutput;
        _leaveOutputOpen = leaveOutputOpen;
        _token = token;
        if (folder.DeltaDistance is int distance) {
            _filter = new DeltaFilter(distance);
            _filtered = new byte[(int)Math.Min(65536, folder.Size)];
        }
        if (folder.BranchFilter is { } branch)
            _branchFilter = new BranchFilterDecoder(branch.Kind, branch.StartOffset, ConsumeFolderBytes);
    }

    internal override long MaximumTotal => _folder.Size;

    internal override void Admit(long total) {
        if (total > _folder.Size)
            throw SevenZipInput.Invalid("The 7z output exceeds its declared folder size.");
    }

    protected override void Consume(byte[] buffer, int offset, int count) {
        if (_branchFilter != null) {
            _branchFilter.Write(buffer, offset, count);
            return;
        }
        if (_filter == null) {
            ConsumeFolderBytes(buffer, offset, count);
            return;
        }

        // LZMA history must keep the original bytes even after filtering the selected output.
        while (count > 0) {
            _token.ThrowIfCancellationRequested();
            int chunk = Math.Min(_filtered!.Length, count);
            _filter.Decode(buffer, offset, _filtered, 0, chunk);
            ConsumeFolderBytes(_filtered, 0, chunk);
            offset += chunk;
            count -= chunk;
        }
    }

    private void ConsumeFolderBytes(byte[] buffer, int offset, int count) {
        while (count > 0) {
            _token.ThrowIfCancellationRequested();
            if (_extentIndex == _folder.Extents.Length)
                throw SevenZipInput.Invalid("The 7z substreams end before the folder output.");
            SevenZipExtent extent = _folder.Extents[_extentIndex];
            StartExtent();
            int take = (int)Math.Min(Math.Min(count, 65536), extent.Length - _extentWritten);
            if (take > 0) {
                if (_folder.Crc.HasValue) _folderCrc = OfficePngCrc32.Append(_folderCrc, buffer, offset, take);
                if (extent.Crc.HasValue) _extentCrc = OfficePngCrc32.Append(_extentCrc, buffer, offset, take);
                if (_output != null) WriteDestination(_output, buffer, offset, take, _token);
                offset += take;
                count -= take;
                _extentWritten += take;
            }
            if (_extentWritten == extent.Length) FinishExtent(extent);
        }
    }

    internal void Complete() {
        _token.ThrowIfCancellationRequested();
        if (Written != _folder.Size)
            throw SevenZipInput.Invalid("The 7z output is shorter than its declared folder size.");
        _branchFilter?.Finish();
        while (_extentIndex < _folder.Extents.Length) {
            _token.ThrowIfCancellationRequested();
            SevenZipExtent extent = _folder.Extents[_extentIndex];
            if (_extentWritten != extent.Length)
                throw SevenZipInput.Invalid("A 7z substream is shorter than its declared size.");
            StartExtent();
            FinishExtent(extent);
        }
        CheckCrc(_folderCrc, _folder.Crc, "folder");
    }

    private void StartExtent() {
        if (_extentStarted) return;
        _output = _openOutput(_extentIndex);
        _extentStarted = true;
    }

    private void FinishExtent(SevenZipExtent extent) {
        CheckCrc(_extentCrc, extent.Crc, "member");
        CloseOutput();
        _extentIndex++;
        _extentStarted = false;
        _extentWritten = 0;
        _extentCrc = OfficePngCrc32.Begin();
    }

    private static void CheckCrc(uint actual, uint? expected, string field) {
        if (expected.HasValue && OfficePngCrc32.Complete(actual) != expected.Value)
            throw SevenZipInput.Invalid("The 7z " + field + " checksum does not match.");
    }

    private void CloseOutput() {
        Stream? output = _output;
        _output = null;
        if (!_leaveOutputOpen) output?.Dispose();
    }

    public void Dispose() => CloseOutput();
}
