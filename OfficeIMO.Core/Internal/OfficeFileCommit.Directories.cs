using OfficeIMO.Internal;

namespace OfficeIMO.Core.Internal {
    internal static partial class OfficeFileCommit {
        private const int WindowsFileExists = unchecked((int)0x80070050);
        private const int WindowsAlreadyExists = unchecked((int)0x800700B7);

        /// <summary>Atomically publishes a completed staging directory to an absent entry on the same filesystem.</summary>
        /// <returns>True when published or false when the destination entry already exists.</returns>
        /// <exception cref="PlatformNotSupportedException">The platform cannot rename directories without replacing a destination.</exception>
        internal static bool TryCommitTemporaryDirectoryIfAbsent(string stagingDirectory, string destinationDirectory) {
            ArgumentException.ThrowIfNullOrWhiteSpace(stagingDirectory);
            ArgumentException.ThrowIfNullOrWhiteSpace(destinationDirectory);
            string staging = OfficeRuntimeCompatibility.TrimEndingDirectorySeparator(Path.GetFullPath(stagingDirectory));
            string destination = OfficeRuntimeCompatibility.TrimEndingDirectorySeparator(Path.GetFullPath(destinationDirectory));
            if ((File.GetAttributes(staging) & FileAttributes.Directory) == 0) {
                throw new IOException("The staging path must be a directory.");
            }

            if (OfficeRuntimeCompatibility.IsWindows) {
                try {
                    Directory.Move(staging, destination);
                    return true;
                } catch (IOException exception) when (exception.HResult is WindowsFileExists or WindowsAlreadyExists) {
                    return false;
                }
            }

            bool darwin = OfficePathIdentity.IsDarwinFileSystem;
            if (darwin || OfficeRuntimeCompatibility.IsLinux) {
                return TryRenameUnixExclusively(staging, destination, darwin) ??
                    throw new PlatformNotSupportedException("The destination filesystem requires exclusive directory rename support.");
            }
            throw new PlatformNotSupportedException("Atomic directory publication requires exclusive rename support.");
        }
    }
}
