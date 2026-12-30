using System.IO;
using System.Runtime.InteropServices;

namespace PSWriteOffice.Foundation;

/// <summary>Finds outputs that would replace a selected source, without comparing every output with every source.</summary>
/// <remarks>
/// A source is found by the file itself and by its path, so another name, a link, a change to its content or a newer file
/// in its place does not hide it.
/// </remarks>
internal sealed class OfficeSelectedSources {
    private readonly HashSet<string> _files = new(OfficeIMO.OfficeFile.PathComparer);
    private readonly HashSet<string> _paths = new(RuntimeInformation.IsOSPlatform(OSPlatform.Linux)
        ? StringComparer.Ordinal : StringComparer.OrdinalIgnoreCase);

    internal OfficeSelectedSources(IReadOnlyList<string> sources) {
        foreach (string source in sources) {
            _paths.Add(Path.GetFullPath(source));
            try { _files.Add(source); }
            catch (Exception error) when (error is IOException or UnauthorizedAccessException) {
                // A source that cannot be inspected fails on its own when it is opened. Its path stays protected.
            }
        }
    }

    internal bool Contains(string output) => _paths.Contains(Path.GetFullPath(output)) || _files.Contains(output);
}
