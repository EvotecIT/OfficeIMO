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

        /// <summary>Moves a directory on the same volume. A virus scanner or indexer can briefly hold a file that was
        /// just written into the source, which makes Windows refuse the move, so a refused move is retried while the
        /// source is still there and the destination is still free. An occupied destination fails at once.</summary>
        internal static void MoveDirectory(string source, string destination) =>
            RetryDirectoryMove(() => Directory.Move(source, destination), source, destination, pauseUnitMilliseconds: 50);

        internal static void RetryDirectoryMove(Action move, string source, string destination, int pauseUnitMilliseconds) {
            for (int attempt = 0; ; attempt++) {
                try {
                    move();
                    return;
                } catch (Exception exception) when (attempt < 9 && exception is IOException or UnauthorizedAccessException
                    && exception is not DirectoryNotFoundException && Directory.Exists(source)
                    && !Directory.Exists(destination) && !File.Exists(destination)) {
                    Thread.Sleep(Math.Min(pauseUnitMilliseconds * (attempt + 1), 10 * pauseUnitMilliseconds));
                }
            }
        }

        private static bool CommitTemporaryDirectoryCore(string staging, string destination, bool throwOnCollision) {
            if (OfficeRuntimeCompatibility.IsWindows) {
                try {
                    MoveDirectory(staging, destination);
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
