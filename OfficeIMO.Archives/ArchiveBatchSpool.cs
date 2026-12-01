namespace OfficeIMO.Archives;

/// <summary>One private file with bounded independent views of the selected payloads.</summary>
internal sealed class ArchiveBatchSpool : IDisposable {
    private readonly Stream _file;
    private readonly Dictionary<int, MemberStream> _streams;

    internal ArchiveBatchSpool(IReadOnlyList<ArchiveInspectionEntry> entries, CancellationToken token) {
        _streams = new Dictionary<int, MemberStream>(entries.Count);
        _file = ArchiveTemporaryFile.Create();
        try {
            long start = 0;
            foreach (ArchiveInspectionEntry entry in entries) {
                token.ThrowIfCancellationRequested();
                _streams.Add(entry.Ordinal, new MemberStream(_file, start, entry.Length));
                start = checked(start + entry.Length);
            }
        } catch { _file.Dispose(); throw; }
    }

    internal Stream Destination(int ordinal) => _streams[ordinal];

    internal List<ArchiveReadMember> Complete(IReadOnlyList<ArchiveInspectionEntry> entries, CancellationToken token) {
        _file.Flush();
        var members = new List<ArchiveReadMember>(entries.Count);
        foreach (ArchiveInspectionEntry entry in entries) {
            token.ThrowIfCancellationRequested();
            MemberStream stream = _streams[entry.Ordinal];
            stream.Complete();
            members.Add(new ArchiveReadMember(entry, stream));
        }
        return members;
    }

    public void Dispose() => _file.Dispose();

    private sealed class MemberStream : Stream {
        private readonly Stream _file;
        private readonly long _start;
        private readonly long _length;
        private long _position;
        private bool _written;
        private bool _disposed;

        internal MemberStream(Stream file, long start, long length) {
            _file = file; _start = start; _length = length;
        }

        internal void Complete() {
            if (_position != _length)
                throw new InvalidDataException("Staged archive member length differs from its declared size.");
            _written = true; _position = 0;
        }

        public override bool CanRead => !_disposed && _written;
        public override bool CanSeek => CanRead;
        public override bool CanWrite => !_disposed && !_written;
        public override long Length { get { ThrowIfDisposed(); return _length; } }
        public override long Position { get { ThrowIfDisposed(); return _position; } set => Seek(value, SeekOrigin.Begin); }

        public override int Read(byte[] buffer, int offset, int count) {
            ThrowIfDisposed();
            if (!_written) throw new NotSupportedException();
            CheckBuffer(buffer, offset, count);
            lock (_file) {
                int requested = (int)Math.Min(count, _length - _position);
                if (requested == 0) return 0;
                _file.Position = _start + _position;
                int read = _file.Read(buffer, offset, requested);
                _position += read;
                return read;
            }
        }

        public override void Write(byte[] buffer, int offset, int count) {
            ThrowIfDisposed();
            if (_written) throw new NotSupportedException();
            CheckBuffer(buffer, offset, count);
            if (count > _length - _position)
                throw new InvalidDataException("Staged archive member exceeds its declared size.");
            _file.Position = _start + _position;
            _file.Write(buffer, offset, count);
            _position += count;
        }

        public override long Seek(long offset, SeekOrigin origin) {
            ThrowIfDisposed();
            if (!_written) throw new NotSupportedException();
            long next = origin switch {
                SeekOrigin.Begin => offset,
                SeekOrigin.Current => checked(_position + offset),
                SeekOrigin.End => checked(_length + offset),
                _ => throw new ArgumentOutOfRangeException(nameof(origin))
            };
            if (next < 0 || next > _length) throw new IOException("Cannot seek outside the staged member.");
            return _position = next;
        }

        public override void Flush() => ThrowIfDisposed();
        public override void SetLength(long value) => throw new NotSupportedException();
        protected override void Dispose(bool disposing) { if (disposing) _disposed = true; base.Dispose(disposing); }
        private void ThrowIfDisposed() { if (_disposed) throw new ObjectDisposedException(nameof(MemberStream)); }

        private static void CheckBuffer(byte[] buffer, int offset, int count) {
            ArgumentNullException.ThrowIfNull(buffer);
            if (offset < 0 || count < 0 || offset > buffer.Length - count)
                throw new ArgumentOutOfRangeException(nameof(offset));
        }
    }
}
