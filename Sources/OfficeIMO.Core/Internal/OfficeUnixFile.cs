using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;
using OfficeIMO.Internal;

namespace OfficeIMO.Core.Internal {
    /// <summary>Unix file calls with platform-correct variadic argument placement.</summary>
    internal static class OfficeUnixFile {
        private static bool UsesAppleArm64Abi => OfficePathIdentity.IsDarwinFileSystem
            && RuntimeInformation.ProcessArchitecture == Architecture.Arm64;

        /// <summary>Opens a Unix path with native flags and an explicit creation mode.</summary>
        /// <remarks>The caller owns a successful descriptor and reads the last native error on failure.</remarks>
        internal static int OpenWithMode(string path, int flags, uint mode) => UsesAppleArm64Abi
            ? AppleArm64Open(path, flags, UIntPtr.Zero, UIntPtr.Zero, UIntPtr.Zero,
                UIntPtr.Zero, UIntPtr.Zero, UIntPtr.Zero, (UIntPtr)mode)
            : UnixOpen(path, flags, mode);

        /// <summary>Opens a Unix path relative to an already-open directory with an explicit creation mode.</summary>
        /// <remarks>The caller owns a successful descriptor and reads the last native error on failure.</remarks>
        internal static int OpenAtWithMode(int directory, string path, int flags, uint mode) => UsesAppleArm64Abi
            ? AppleArm64OpenAt(directory, path, flags, UIntPtr.Zero, UIntPtr.Zero,
                UIntPtr.Zero, UIntPtr.Zero, UIntPtr.Zero, (UIntPtr)mode)
            : UnixOpenAt(directory, path, flags, mode);

        /// <summary>Returns a regular file's descriptor to blocking mode before a stream takes it over.</summary>
        /// <remarks>
        /// Opening with O_NONBLOCK keeps a FIFO from blocking the open. From .NET 11 a FileStream reads a
        /// descriptor that still has the flag as a pipe, so changing its position no longer moves the next read.
        /// Call this only after checking that the descriptor refers to a regular file.
        /// </remarks>
        internal static void RestoreBlockingMode(SafeFileHandle handle) {
            const int getStatusFlags = 3;
            const int setStatusFlags = 4;
            int nonBlocking = OfficePathIdentity.IsDarwinFileSystem ? 0x0004 : 0x0800;
            int descriptor = checked((int)handle.DangerousGetHandle().ToInt64());
            int flags = UnixFcntl(descriptor, getStatusFlags, 0);
            if (flags >= 0 && (flags & nonBlocking) == 0) return;
            if (flags < 0 || SetStatusFlags(descriptor, setStatusFlags, flags & ~nonBlocking) < 0) {
                throw new IOException("Unable to restore blocking mode on an opened file (OS error "
                    + Marshal.GetLastWin32Error() + ").");
            }
        }

        private static int SetStatusFlags(int descriptor, int command, int flags) => UsesAppleArm64Abi
            ? AppleArm64Fcntl(descriptor, command, UIntPtr.Zero, UIntPtr.Zero, UIntPtr.Zero,
                UIntPtr.Zero, UIntPtr.Zero, UIntPtr.Zero, (UIntPtr)(uint)flags)
            : UnixFcntl(descriptor, command, flags);

        // Apple ARM64 passes variadic arguments on the stack. Fixed P/Invoke signatures otherwise
        // put mode in x2/x3, where libc does not read it. Fill the eight integer argument registers
        // so the ninth argument occupies the first stack slot required by open, openat and fcntl.
        [DllImport("libc", EntryPoint = "open", SetLastError = true, CharSet = CharSet.Ansi)]
        private static extern int AppleArm64Open(string path, int flags, UIntPtr register2,
            UIntPtr register3, UIntPtr register4, UIntPtr register5, UIntPtr register6,
            UIntPtr register7, UIntPtr mode);

        [DllImport("libc", EntryPoint = "openat", SetLastError = true, CharSet = CharSet.Ansi)]
        private static extern int AppleArm64OpenAt(int directory, string path, int flags,
            UIntPtr register3, UIntPtr register4, UIntPtr register5, UIntPtr register6,
            UIntPtr register7, UIntPtr mode);

        [DllImport("libc", EntryPoint = "open", SetLastError = true, CharSet = CharSet.Ansi)]
        private static extern int UnixOpen(string path, int flags, uint mode);

        [DllImport("libc", EntryPoint = "openat", SetLastError = true, CharSet = CharSet.Ansi)]
        private static extern int UnixOpenAt(int directory, string path, int flags, uint mode);

        [DllImport("libc", EntryPoint = "fcntl", SetLastError = true)]
        private static extern int AppleArm64Fcntl(int descriptor, int command, UIntPtr register2,
            UIntPtr register3, UIntPtr register4, UIntPtr register5, UIntPtr register6,
            UIntPtr register7, UIntPtr argument);

        [DllImport("libc", EntryPoint = "fcntl", SetLastError = true)]
        private static extern int UnixFcntl(int descriptor, int command, int argument);
    }
}
