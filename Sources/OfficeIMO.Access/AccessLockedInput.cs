using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;

namespace OfficeIMO.Access {
    /// <summary>A database file opened for reading and locked until disposal. Windows uses the sharing mode, other systems an advisory lock.</summary>
    internal sealed class AccessLockedInput : Stream {
        private const int Shared = 1, Exclusive = 2, NonBlocking = 4, Unlock = 8;
        private const int Interrupted = 4, BusyLinux = 11, BusyDarwin = 35;
        private readonly FileStream _file;
        private readonly bool _locked;
        private bool _disposed;

        internal AccessLockedInput(FileStream file, bool exclusive) {
            _file = file;
            if (RuntimeInformation.IsOSPlatform(OSPlatform.Windows)) return;
            // The regular-file opener returns an already-open descriptor, so FileStream takes no lock of its own.
            int operation = (exclusive ? Exclusive : Shared) | NonBlocking, error;
            // A signal can interrupt the call before the lock is decided; only a held lock or a real failure is final.
            do error = LockFile(file.SafeFileHandle, operation) == 0 ? 0 : Marshal.GetLastWin32Error();
            while (error == Interrupted);
            if (error != 0) {
                file.Dispose();
                throw new IOException("Unable to lock the Access file for offline use (" +
                    (error is BusyLinux or BusyDarwin ? "another process or handle holds it" : "OS error " + error) + ").", error);
            }
            _locked = true;
        }

        internal SafeFileHandle Handle => _file.SafeFileHandle;
        public override bool CanRead => _file.CanRead;
        public override bool CanSeek => _file.CanSeek;
        public override bool CanWrite => false;
        public override long Length => _file.Length;
        public override long Position { get => _file.Position; set => _file.Position = value; }
        public override int Read(byte[] buffer, int offset, int count) => _file.Read(buffer, offset, count);
        public override Task<int> ReadAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken) =>
            _file.ReadAsync(buffer, offset, count, cancellationToken);
        public override long Seek(long offset, SeekOrigin origin) => _file.Seek(offset, origin);
        public override void Flush() { }
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();

        protected override void Dispose(bool disposing) {
            if (disposing && !_disposed) {
                _disposed = true;
                // A process started by another thread holds a copy of this descriptor until it runs its program.
                // Closing the file alone would leave the database locked for that time.
                if (_locked) LockFile(_file.SafeFileHandle, Unlock);
                _file.Dispose();
            }
            base.Dispose(disposing);
        }

        [DllImport("libc", EntryPoint = "flock", SetLastError = true)]
        private static extern int LockFile(SafeFileHandle handle, int operation);
    }
}
