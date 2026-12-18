using System.Diagnostics;

namespace OfficeIMO.Core.Internal {
    /// <summary>Launches saved Office artifacts through the operating system's registered application.</summary>
    internal static class OfficeFileLauncher {
        /// <summary>Opens an existing file through the operating system shell.</summary>
        public static void Open(string path) {
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            string fullPath = Path.GetFullPath(path);
            if (!File.Exists(fullPath)) {
                throw new FileNotFoundException("File not found.", fullPath);
            }

            Process.Start(new ProcessStartInfo(fullPath) { UseShellExecute = true });
        }
    }
}
