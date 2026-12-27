using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Win32.SafeHandles;

namespace OfficeIMO.Core.Internal {
    internal static partial class OfficeFileCommit {
        private const int WindowsSharingViolation = 32;
        private const int WindowsLockViolation = 33;

        /// <summary>
        /// Puts the staged file in the destination's place with one rename, so the destination name always refers to a complete
        /// file. File.Replace takes several steps, and a program that opens the file between them does not find it.
        /// </summary>
        /// <returns>
        /// False when the file system has no such rename, or when the destination has something only File.Replace carries over,
        /// such as alternate data streams, encryption or compression.
        /// </returns>
        private static bool TryRenameOverWindows(string temporaryPath, string targetPath, bool ownerOnly) {
            const FileAttributes needsReplace = FileAttributes.Encrypted | FileAttributes.Compressed | FileAttributes.SparseFile |
                FileAttributes.ReparsePoint | FileAttributes.Offline | FileAttributes.IntegrityStream | FileAttributes.NoScrubData |
                (FileAttributes)0x00040000 | (FileAttributes)0x00400000; // Recall on open and on data access: cloud files.
            const FileAttributes kept = FileAttributes.Hidden | FileAttributes.System | FileAttributes.NotContentIndexed;
            string target = OfficeTemporaryFile.ToExtendedPath(targetPath);
            string temporary = OfficeTemporaryFile.ToExtendedPath(temporaryPath);
            try {
                FileAttributes attributes = File.GetAttributes(targetPath);
                // Owner-only output takes nothing else from the file it replaces.
                if (!ownerOnly && ((attributes & needsReplace) != 0 || HasAlternateStreams(target))) return false;
                File.SetCreationTimeUtc(temporaryPath, File.GetCreationTimeUtc(targetPath));
                File.SetAttributes(temporaryPath, (attributes & kept) | FileAttributes.Archive);

                // Opened before the permissions change, which can leave this account without the right to rename the file.
                using SafeFileHandle handle = OpenForDeletion(temporary);
                if (handle.IsInvalid) return false;
                int error = 0;
                bool Rename() => (error = RenameOver(handle, target)) == 0;
                if (ownerOnly) Rename();
                else OfficeTemporaryFile.PublishWithWindowsPermissions(targetPath, temporaryPath, Rename);
                if (error == 0) return true;
                if (error is WindowsSharingViolation or WindowsLockViolation)
                    throw new IOException($"'{targetPath}' is open in another program.", unchecked((int)0x80070000) | error);
                return false;
            } catch (Exception exception) when ((exception is IOException or UnauthorizedAccessException) &&
                (exception.HResult & 0xFFFF) is not (WindowsSharingViolation or WindowsLockViolation)) {
                // File.Replace decides: it either succeeds or reports the reason.
                return false;
            }
        }

        /// <summary>Replaces the destination and keeps the staged file's own permissions, where the single rename isn't available.</summary>
        private static void MoveOverWindows(string temporaryPath, string targetPath) {
            const int replaceExisting = 1;
            if (MoveFileEx(OfficeTemporaryFile.ToExtendedPath(temporaryPath), OfficeTemporaryFile.ToExtendedPath(targetPath), replaceExisting)) return;
            int error = Marshal.GetLastWin32Error();
            string message = $"Unable to replace '{targetPath}' (OS error {error}).";
            const int accessDenied = 5;
            throw error == accessDenied ? new UnauthorizedAccessException(message) : new IOException(message, unchecked((int)0x80070000) | error);
        }

#pragma warning disable CA1416 // Only the Windows replacement calls this.
        private static void KeepEncryption(string temporaryPath, string targetPath) {
            if ((File.GetAttributes(targetPath) & FileAttributes.Encrypted) != 0 &&
                (File.GetAttributes(temporaryPath) & FileAttributes.Encrypted) == 0) File.Encrypt(temporaryPath);
        }
#pragma warning restore CA1416

        // Asks for the access a replacement needs. Handles that allow deletion don't get in its way, and missing rights
        // are reported as access denied, so only a program that really blocks the replacement counts.
        private static bool IsDeletionBlockedByAnotherHandle(string path) {
            using SafeFileHandle handle = OpenForDeletion(OfficeTemporaryFile.ToExtendedPath(path));
            return handle.IsInvalid && Marshal.GetLastWin32Error() is (WindowsSharingViolation or WindowsLockViolation);
        }

        private static SafeFileHandle OpenForDeletion(string path) {
            const uint delete = 0x00010000;
            const uint synchronize = 0x00100000;
            const uint shareAll = 7;
            const uint openExisting = 3;
            const uint openReparsePoint = 0x00200000;
            return OpenForRename(path, delete | synchronize, shareAll, IntPtr.Zero, openExisting, openReparsePoint, IntPtr.Zero);
        }

        private static int RenameOver(SafeFileHandle handle, string target) {
            const int fileRenameInfoEx = 22;
            const int replaceIfExists = 1;
            const int posixSemantics = 2;
            // FILE_RENAME_INFO: flags, root directory handle, name length in bytes, name.
            int lengthOffset = IntPtr.Size == 8 ? 16 : 8;
            byte[] name = Encoding.Unicode.GetBytes(target);
            byte[] info = new byte[lengthOffset + sizeof(int) + name.Length + sizeof(char)];
            BitConverter.GetBytes(replaceIfExists | posixSemantics).CopyTo(info, 0);
            BitConverter.GetBytes(name.Length).CopyTo(info, lengthOffset);
            name.CopyTo(info, lengthOffset + sizeof(int));
            return SetFileInformationByHandle(handle, fileRenameInfoEx, info, info.Length) ? 0 : Marshal.GetLastWin32Error();
        }

        private static bool HasAlternateStreams(string path) {
            IntPtr search = FindFirstStream(path, 0, out _, 0);
            if (search == new IntPtr(-1)) return false; // The file system has no alternate streams.
            try {
                return FindNextStream(search, out _);
            } finally {
                FindClose(search);
            }
        }

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct StreamData {
            internal long Size;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 296)] internal string Name;
        }

        [DllImport("kernel32.dll", EntryPoint = "CreateFileW", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern SafeFileHandle OpenForRename(string path, uint access, uint share, IntPtr security,
            uint creationDisposition, uint flags, IntPtr templateFile);

        [DllImport("kernel32.dll", EntryPoint = "MoveFileExW", CharSet = CharSet.Unicode, SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool MoveFileEx(string from, string to, int flags);

        [DllImport("kernel32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool SetFileInformationByHandle(SafeFileHandle handle, int informationClass, byte[] information, int length);

        [DllImport("kernel32.dll", EntryPoint = "FindFirstStreamW", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern IntPtr FindFirstStream(string path, int level, out StreamData data, uint flags);

        [DllImport("kernel32.dll", EntryPoint = "FindNextStreamW", CharSet = CharSet.Unicode, SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool FindNextStream(IntPtr search, out StreamData data);

        [DllImport("kernel32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool FindClose(IntPtr search);
    }
}
