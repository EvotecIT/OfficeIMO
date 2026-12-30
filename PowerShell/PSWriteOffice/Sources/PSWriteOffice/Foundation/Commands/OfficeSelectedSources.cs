using System.IO;

namespace PSWriteOffice.Foundation;

/// <summary>Finds outputs that would replace a selected source, without comparing every output with every source.</summary>
/// <remarks>
/// One file has one length and one last write time under all its names, so only sources that match an existing output in
/// both are compared by identity.
/// </remarks>
internal sealed class OfficeSelectedSources {
    private readonly IReadOnlyList<string> _sources;
    private readonly ILookup<(long Length, DateTime Written), string> _files;

    internal OfficeSelectedSources(IReadOnlyList<string> sources) {
        _sources = sources;
        _files = sources.Select(source => new FileInfo(source)).Where(file => file.Exists)
            .ToLookup(file => (file.Length, file.LastWriteTimeUtc), file => file.FullName);
    }

    internal bool Contains(string output) {
        var file = new FileInfo(output);
        if (!file.Exists) return Directory.Exists(output) && _sources.Any(source => OfficePath.AreEquivalent(source, output));
        // A link reports its own length and time.
        IEnumerable<string> candidates = (file.Attributes & FileAttributes.ReparsePoint) != 0
            ? _sources : _files[(file.Length, file.LastWriteTimeUtc)];
        return candidates.Any(source => OfficePath.AreEquivalent(source, output));
    }
}
