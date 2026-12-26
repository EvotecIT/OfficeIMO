using System.Security.Cryptography;

namespace OfficeIMO.BrowserData;

/// <summary>What a restore plan depends on, to notice any change before the plan is applied.</summary>
internal sealed class ProfileState {
    // A larger file isn't read for a plan either.
    private static readonly long MaximumBytes = new BrowserBookmarksLoadOptions().MaxInputBytes;

    private readonly Func<CancellationToken, string> _describe;
    private readonly string _planned;

    /// <param name="describe">Describes the profile's files or bookmarks, now and again for every comparison.</param>
    /// <param name="cancellationToken">Cancels reading them.</param>
    internal ProfileState(Func<CancellationToken, string> describe, CancellationToken cancellationToken) : this(describe, describe(cancellationToken)) { }

    /// <param name="describe">Describes the profile's bookmarks for every comparison.</param>
    /// <param name="planned">The same description of the bookmarks the plan was made from.</param>
    internal ProfileState(Func<CancellationToken, string> describe, string planned) => (_describe, _planned) = (describe, planned);

    internal void ThrowIfChanged(CancellationToken cancellationToken) {
        if (_describe(cancellationToken) != _planned) throw Changed();
    }

    internal static InvalidOperationException Changed() => new("The profile's bookmarks changed after the restore was planned. Plan it again.");

    internal static string Describe(IEnumerable<ProfileFile> files, CancellationToken cancellationToken) =>
        string.Join("\n", files.Select(file => Describe(file, cancellationToken)));

    private static string Describe(ProfileFile file, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        var info = new FileInfo(file.Path);
        if (!info.Exists) return file.Path + "|missing";
        try {
            string state = file.Path + "|" + info.Length.ToString(CultureInfo.InvariantCulture) + "|" + info.LastWriteTimeUtc.Ticks.ToString(CultureInfo.InvariantCulture);
            if (!file.IsReadable) return state;
            using var stream = new FileStream(file.Path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
            using SHA256 algorithm = SHA256.Create();
            var buffer = new byte[81920];
            long total = 0;
            for (int read; (read = stream.Read(buffer, 0, buffer.Length)) > 0;) {
                cancellationToken.ThrowIfCancellationRequested();
                if ((total += read) > MaximumBytes) return state + "|too large";
                algorithm.TransformBlock(buffer, 0, read, null, 0);
            }
            algorithm.TransformFinalBlock(buffer, 0, 0);
            return state + "|" + ChromiumFormat.Hex(algorithm.Hash!);
        } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) {
            return file.Path + "|unreadable";
        }
    }
}

/// <summary>A file a plan depends on. An encrypted one isn't readable: it's only looked at from outside, never opened.</summary>
internal readonly struct ProfileFile {
    internal ProfileFile(string path, bool isReadable) => (Path, IsReadable) = (path, isReadable);

    internal string Path { get; }
    internal bool IsReadable { get; }
}
