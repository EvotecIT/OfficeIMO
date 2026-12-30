using System.IO;
using System.Runtime.InteropServices;
using OfficeIMO.Internal;

namespace PSWriteOffice.Foundation;

/// <summary>Finds outputs that would replace a selected source, without comparing every output with every source.</summary>
/// <remarks>
/// A source is found by the identity of the file itself and by its place, so another name, a link, a change to its content
/// or a newer file in its place does not hide it.
/// </remarks>
internal sealed class OfficeSelectedSources {
    private readonly HashSet<string> _sources = new(StringComparer.Ordinal);

    internal OfficeSelectedSources(IReadOnlyList<string> sources) {
        foreach (string source in sources) {
            try {
                string physical = OfficePathIdentity.ResolvePhysicalPath(source);
                _sources.Add(OfficePathIdentity.GetPathIdentityKey(physical));
                _sources.Add(PlaceKey(physical));
            } catch (Exception error) when (error is IOException or UnauthorizedAccessException) {
                // A source that cannot be inspected fails on its own when it is opened. Its place stays protected.
                _sources.Add(PlaceKey(source));
            }
        }
    }

    internal bool Contains(string output) {
        string physical = OfficePathIdentity.ResolvePhysicalPath(output);
        return _sources.Contains(OfficePathIdentity.GetPathIdentityKey(physical)) || _sources.Contains(PlaceKey(physical));
    }

    private static string PlaceKey(string path) => "place:" + OfficePathIdentity.Normalize(path,
        caseInsensitive: !RuntimeInformation.IsOSPlatform(OSPlatform.Linux));
}
