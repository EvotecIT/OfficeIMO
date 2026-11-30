using System.Security.Cryptography;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Excel {
    /// <summary>
    /// An append-only worksheet spool that can be rewound for reading. Data above the memory limit is stored
    /// in a private file using AES-CTR with a fresh key and IV retained only for the lifetime of the spool.
    /// </summary>
    internal sealed class ExcelSpillStream : Stream {
        private const int BufferSize = 64 * 1024;

        private readonly int _memoryLimit;
        private readonly string _filePrefix;
        private readonly string _fileSuffix;
        private MemoryStream? _memory = new MemoryStream();
        private FileStream? _file;
        private Aes? _cipher;
        private ExcelSpoolCipherStream? _encrypted;
        private BufferedStream? _buffer;
        private long _length;
        private bool _reading;
        private bool _faulted;

        internal ExcelSpillStream(int memoryLimit, string filePrefix, string fileSuffix = ".xml") {
            _memoryLimit = memoryLimit;
            _filePrefix = filePrefix;
            _fileSuffix = fileSuffix;
        }

        private Stream Inner => (Stream?)_buffer ?? _memory ?? throw new ObjectDisposedException(nameof(ExcelSpillStream));
        private Stream Reader => _reading ? Inner : throw new InvalidOperationException("Rewind the worksheet spool before reading.");

        public override bool CanRead => _reading && (_memory != null || _buffer != null);
        public override bool CanSeek => false;
        private bool IsFaulted => _faulted || _encrypted?.WriteFailed == true;
        public override bool CanWrite => !_reading && !IsFaulted && (_memory != null || _buffer != null);
        public override long Length => _length;

        public override long Position {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }

        /// <summary>Finishes any pending writes and starts reading the spool from the beginning.</summary>
        internal void Rewind() {
            if (IsFaulted) throw new InvalidOperationException("The worksheet spool failed and cannot be read.");
            if (_memory != null) {
                _memory.Position = 0;
            } else {
                FileStream file = _file ?? throw new ObjectDisposedException(nameof(ExcelSpillStream));
                _faulted = true;
                CloseBuffer();
                file.Position = 0;
                OpenBuffer(reading: true);
                _faulted = false;
            }
            _reading = true;
        }

        public override void Write(byte[] buffer, int offset, int count) {
            GetWriter(count).Write(buffer, offset, count);
            _length += count;
        }

        public override void WriteByte(byte value) {
            GetWriter(1).WriteByte(value);
            _length++;
        }

        public override int Read(byte[] buffer, int offset, int count) => Reader.Read(buffer, offset, count);
        public override int ReadByte() => Reader.ReadByte();
        public override Task<int> ReadAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken) =>
            Reader.ReadAsync(buffer, offset, count, cancellationToken);

#if NET8_0_OR_GREATER
        public override void Write(ReadOnlySpan<byte> buffer) {
            GetWriter(buffer.Length).Write(buffer);
            _length += buffer.Length;
        }

        public override int Read(Span<byte> buffer) => Reader.Read(buffer);
        public override ValueTask<int> ReadAsync(Memory<byte> buffer, CancellationToken cancellationToken = default) =>
            Reader.ReadAsync(buffer, cancellationToken);
#endif

        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Flush() => Inner.Flush();

        private Stream GetWriter(int count) {
            if (_reading || IsFaulted) throw new InvalidOperationException("The worksheet spool cannot accept writes.");
            if (_memory != null && _length + count > _memoryLimit) MoveToFile();
            return Inner;
        }

        private void MoveToFile() {
            MemoryStream memory = _memory!;
            // The spool already buffers writes and reads around the encryption transform.
            _file = OfficeTemporaryFile.CreateHandleOnly(_filePrefix, _fileSuffix, bufferSize: 1, FileOptions.SequentialScan);
            try {
                _cipher = Aes.Create();
                _cipher.KeySize = 128;
                _cipher.Mode = CipherMode.ECB;
                _cipher.Padding = PaddingMode.None;
                _cipher.GenerateKey();
                _cipher.GenerateIV();
                OpenBuffer(reading: false);
                byte[] data = memory.GetBuffer();
                _buffer!.Write(data, 0, checked((int)memory.Length));
            } catch {
                DisposeFile();
                throw;
            }
            memory.Dispose();
            _memory = null;
        }

        private void OpenBuffer(bool reading) {
            // Every replay starts at the original counter. Writing ends before the first replay.
            _encrypted = new ExcelSpoolCipherStream(_file!, _cipher!, reading);
            _buffer = new BufferedStream(_encrypted, BufferSize);
        }

        private void CloseBuffer() {
            ExcelSpoolCipherStream? encrypted = _encrypted;
            BufferedStream? buffer = _buffer;
            _encrypted = null;
            _buffer = null;
            if (buffer == null || encrypted?.WriteFailed == true) {
                encrypted?.Dispose();
            } else {
                buffer.Dispose();
            }
        }

        private void DisposeFile() {
            using FileStream? file = _file;
            using Aes? cipher = _cipher;
            _file = null;
            _cipher = null;
            CloseBuffer();
        }

        protected override void Dispose(bool disposing) {
            if (disposing) {
                _memory?.Dispose();
                _memory = null;
                DisposeFile();
            }
            base.Dispose(disposing);
        }
    }
}
