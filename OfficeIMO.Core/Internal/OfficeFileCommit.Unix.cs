using System.ComponentModel;
using System.Runtime.InteropServices;

namespace OfficeIMO.Core.Internal {
    internal static partial class OfficeFileCommit {
        private const int UnixOperationNotPermitted = 1;
        private const int UnixNoEntry = 2;
        private const int UnixInterrupted = 4;
        private const int UnixAccessDenied = 13;
        private const int UnixAlreadyExists = 17;
        private const int UnixInvalidArgument = 22;
        private const int LinuxNameTooLong = 36;
        private const int LinuxFunctionNotImplemented = 38;
        private const int LinuxOperationNotSupported = 95;
        private const int DarwinNotSupported = 45;
        private const int DarwinNameTooLong = 63;
        private const int DarwinFunctionNotImplemented = 78;
        private const int DarwinOperationNotSupported = 102;

        /// <summary>Publishes a completed same-directory staging file without replacing another directory entry.</summary>
        private static bool TryRenameUnixIfAbsent(string sourcePath, string targetPath, bool darwin) {
            try {
                const int linuxCurrentDirectory = -100; // AT_FDCWD
                const uint linuxNoReplace = 1; // RENAME_NOREPLACE
                const uint darwinExclusive = 4; // RENAME_EXCL
                int error;
                do {
                    int result = darwin
                        ? RenameExclusiveDarwin(sourcePath, targetPath, darwinExclusive)
                        : RenameExclusiveLinux(linuxCurrentDirectory, sourcePath, linuxCurrentDirectory, targetPath, linuxNoReplace);
                    if (result == 0) return true;
                    error = Marshal.GetLastWin32Error();
                } while (error == UnixInterrupted);
                if (error == UnixAlreadyExists) return false;
                bool unsupported = darwin
                    ? error is DarwinNotSupported or DarwinFunctionNotImplemented or DarwinOperationNotSupported
                    : error is UnixInvalidArgument or LinuxFunctionNotImplemented or LinuxOperationNotSupported;
                if (!unsupported) throw UnixPublicationError(sourcePath, targetPath, error, darwin);
            } catch (EntryPointNotFoundException) {
                // Older Unix runtimes may expose only hard-link publication.
            }

            // A hard link makes the completed file visible at once. A copy would expose unfinished output.
            int linkError;
            do {
                if (LinkUnix(sourcePath, targetPath) == 0) {
                    DeleteIfExists(sourcePath);
                    return true;
                }
                linkError = Marshal.GetLastWin32Error();
            } while (linkError == UnixInterrupted);
            if (linkError == UnixAlreadyExists) return false;
            throw UnixPublicationError(sourcePath, targetPath, linkError, darwin);
        }

        private static Exception UnixPublicationError(string sourcePath, string targetPath, int error, bool darwin) {
            string message = $"Unable to publish '{targetPath}' (OS error {error}).";
            var inner = new Win32Exception(error);
            if (error is UnixOperationNotPermitted or UnixAccessDenied) return new UnauthorizedAccessException(message, inner);
            if (error == (darwin ? DarwinNameTooLong : LinuxNameTooLong)) return new PathTooLongException(message, inner);
            if (error == UnixNoEntry) {
                return Directory.Exists(Path.GetDirectoryName(targetPath))
                    ? new FileNotFoundException(message, sourcePath, inner)
                    : new DirectoryNotFoundException(message, inner);
            }
            return new IOException(message, inner);
        }

        [DllImport("libc", EntryPoint = "renameat2", SetLastError = true, CharSet = CharSet.Ansi)]
        private static extern int RenameExclusiveLinux(int sourceDirectory, string sourcePath, int targetDirectory,
            string targetPath, uint flags);

        [DllImport("libc", EntryPoint = "renamex_np", SetLastError = true, CharSet = CharSet.Ansi)]
        private static extern int RenameExclusiveDarwin(string sourcePath, string targetPath, uint flags);

        [DllImport("libc", EntryPoint = "link", SetLastError = true, CharSet = CharSet.Ansi)]
        private static extern int LinkUnix(string sourcePath, string targetPath);
    }
}
