using System.Collections.Concurrent;
using System.Runtime.CompilerServices;

namespace OfficeIMO.Access.Tests {
    internal static class AccessTestFiles {
        private static readonly ConcurrentDictionary<string, Lazy<string>> Copies = new();

        internal static string ColorProfile([CallerFilePath] string caller = "") =>
            Path.Combine(Path.GetDirectoryName(caller)!, "..", "OfficeIMO.Drawing.Tests", "TestAssets", "IccColorCorpus", "icc-dci-p3-matrix.icc");

        /// <summary>
        /// Returns a copy of a fixture that belongs to the calling test class. Saving a loaded database keeps its file locked meanwhile,
        /// and test classes run at the same time.
        /// </summary>
        internal static string Get(string name, [CallerFilePath] string caller = "") {
            string file = Path.GetFileNameWithoutExtension(caller.Substring(caller.LastIndexOfAny(new[] { '/', '\\' }) + 1));
            string target = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "FixtureCopies", file, name));
            return Copies.GetOrAdd(target, path => new Lazy<string>(() => {
                Directory.CreateDirectory(Path.GetDirectoryName(path)!);
                File.Copy(Path.Combine(AppContext.BaseDirectory, "Fixtures", name), path, overwrite: true);
                return path;
            })).Value;
        }
    }
}
