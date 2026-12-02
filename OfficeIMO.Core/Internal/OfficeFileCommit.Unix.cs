using System.ComponentModel;
using System.Runtime.InteropServices;

namespace OfficeIMO.Core.Internal {
    internal static partial class OfficeFileCommit {
        private const int UnixOperationNotPermitted = 1;
        private const int UnixNoEntry = 2;
        private const int UnixInterrupted = 4;
        private const int UnixAccessDenied = 13;
        private const int UnixBusy = 16;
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
        /// <returns>True when published, false on collision, or null when both operations are unavailable.</returns>
        private static bool? TryRenameUnixIfAbsent(string sourcePath, string targetPath, bool darwin,
            bool treatLinkPermissionErrorAsUnsupported = true) {
            bool? renamed = TryRenameExclusiveUnix(sourcePath, targetPath, darwin);
            if (renamed.HasValue) return renamed.Value;

            // A hard link makes the completed file visible at once. A copy would expose unfinished output.
            int linkError;
            do {
                if (LinkUnix(sourcePath, targetPath) == 0) {
                    RemoveUnixPublicationStaging(sourcePath, targetPath);
                    return true;
                }
                linkError = Marshal.GetLastWin32Error();
            } while (linkError == UnixInterrupted);
            if (linkError == UnixAlreadyExists) return false;
            // Some filesystems report EPERM when they do not support hard links.
            if (IsUnixOperationUnsupported(linkError, darwin) ||
                (treatLinkPermissionErrorAsUnsupported && linkError == UnixOperationNotPermitted)) return null;
            throw UnixPublicationError(sourcePath, targetPath, linkError, darwin);
        }

        private static bool? TryRenameExclusiveUnix(string sourcePath, string targetPath, bool darwin) =>
            TryRenameUnix(sourcePath, targetPath, darwin, exchange: false);

        private static bool? TryRenameUnix(string sourcePath, string targetPath, bool darwin, bool exchange) {
            try {
                const int linuxCurrentDirectory = -100; // AT_FDCWD
                const uint linuxNoReplace = 1; // RENAME_NOREPLACE
                const uint linuxExchange = 2; // RENAME_EXCHANGE
                const uint darwinExclusive = 4; // RENAME_EXCL
                const uint darwinExchange = 2; // RENAME_SWAP
                int error;
                do {
                    int result = darwin
                        ? RenameDarwin(sourcePath, targetPath, exchange ? darwinExchange : darwinExclusive)
                        : RenameLinux(linuxCurrentDirectory, sourcePath, linuxCurrentDirectory, targetPath,
                            exchange ? linuxExchange : linuxNoReplace);
                    if (result == 0) return true;
                    error = Marshal.GetLastWin32Error();
                } while (error == UnixInterrupted);
                if (exchange ? error == UnixNoEntry : error == UnixAlreadyExists) return false;
                bool unsupported = IsUnixOperationUnsupported(error, darwin) || (!darwin && error == UnixInvalidArgument);
                if (!unsupported) throw UnixPublicationError(sourcePath, targetPath, error, darwin);
            } catch (EntryPointNotFoundException) {
                // Older Unix runtimes can lack exclusive rename or exchange.
            }
            return null;
        }

        private static bool IsUnixOperationUnsupported(int error, bool darwin) =>
            darwin ? error is DarwinNotSupported or DarwinFunctionNotImplemented or DarwinOperationNotSupported
                   : error is LinuxFunctionNotImplemented or LinuxOperationNotSupported;

        private static void RemoveUnixPublicationStaging(string sourcePath, string targetPath) {
            for (int attempt = 0; ; attempt++) {
                if (UnlinkUnix(sourcePath) == 0) return;
                int error = Marshal.GetLastWin32Error();
                if (error == UnixNoEntry) return;
                if (attempt >= 9 || error is not (UnixInterrupted or UnixBusy)) {
                    throw new OfficeFilePublicationCleanupException(targetPath, sourcePath, error);
                }
                if (error == UnixBusy) Thread.Sleep(Math.Min(50 * (attempt + 1), 500));
            }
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
        private static extern int RenameLinux(int sourceDirectory, string sourcePath, int targetDirectory,
            string targetPath, uint flags);

        [DllImport("libc", EntryPoint = "renamex_np", SetLastError = true, CharSet = CharSet.Ansi)]
        private static extern int RenameDarwin(string sourcePath, string targetPath, uint flags);

        [DllImport("libc", EntryPoint = "link", SetLastError = true, CharSet = CharSet.Ansi)]
        private static extern int LinkUnix(string sourcePath, string targetPath);

        [DllImport("libc", EntryPoint = "unlink", SetLastError = true, CharSet = CharSet.Ansi)]
        private static extern int UnlinkUnix(string path);
    }
}
