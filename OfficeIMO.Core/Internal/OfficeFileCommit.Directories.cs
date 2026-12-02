using OfficeIMO.Internal;

namespace OfficeIMO.Core.Internal {
    internal static partial class OfficeFileCommit {
        private const int WindowsFileExists = unchecked((int)0x80070050);
        private const int WindowsAlreadyExists = unchecked((int)0x800700B7);

        /// <summary>Atomically publishes a completed staging directory to an absent entry on the same filesystem.</summary>
        /// <returns>True when published or false when the destination entry already exists.</returns>
        /// <exception cref="NotSupportedException">The platform cannot rename directories without replacing a destination.</exception>
        internal static bool TryCommitTemporaryDirectoryIfAbsent(string stagingDirectory, string destinationDirectory) {
            ArgumentException.ThrowIfNullOrWhiteSpace(stagingDirectory);
            ArgumentException.ThrowIfNullOrWhiteSpace(destinationDirectory);
            string staging = OfficeRuntimeCompatibility.TrimEndingDirectorySeparator(Path.GetFullPath(stagingDirectory));
            string destination = OfficeRuntimeCompatibility.TrimEndingDirectorySeparator(Path.GetFullPath(destinationDirectory));
            if ((File.GetAttributes(staging) & FileAttributes.Directory) == 0) {
                throw new IOException("The staging path must be a directory.");
            }
            return CommitTemporaryDirectoryCore(staging, destination, throwOnCollision: false);
        }

        private static bool CommitTemporaryDirectoryCore(string staging, string destination, bool throwOnCollision) {
            if (OfficeRuntimeCompatibility.IsWindows) {
                try {
                    Directory.Move(staging, destination);
                    return true;
                } catch (IOException exception) when (!throwOnCollision &&
                    exception.HResult is WindowsFileExists or WindowsAlreadyExists) {
                    return false;
                }
            }

            bool darwin = OfficePathIdentity.IsDarwinFileSystem;
            bool? renamed = darwin || OfficeRuntimeCompatibility.IsLinux
                ? TryRenameExclusiveUnix(staging, destination, darwin)
                : null;
            if (renamed == false && throwOnCollision) throw new IOException($"Destination '{destination}' already exists.");
            return renamed ?? throw new NotSupportedException(
                "The file system does not support publishing a directory without replacing its destination.");
        }
    }
}
