using System.Security.Cryptography;

namespace OfficeIMO.Browser;

/// <summary>What the files a restore plan depends on looked like, to notice any change before the plan is applied.</summary>
internal sealed class ProfileState {
    private readonly Func<IEnumerable<ProfileFile>> _files;
    private readonly string _planned;

    /// <param name="files">Lists the files, now and again for every comparison.</param>
    /// <param name="cancellationToken">Cancels reading them.</param>
    internal ProfileState(Func<IEnumerable<ProfileFile>> files, CancellationToken cancellationToken) {
        _files = files;
        _planned = Describe(cancellationToken);
    }

    internal void ThrowIfChanged(CancellationToken cancellationToken) {
        if (Describe(cancellationToken) != _planned) throw new InvalidOperationException("The profile's bookmarks changed after the restore was planned. Plan it again.");
    }

    private string Describe(CancellationToken cancellationToken) => string.Join("\n", _files().Select(file => Describe(file, cancellationToken)));

    private static string Describe(ProfileFile file, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        var info = new FileInfo(file.Path);
        if (!info.Exists) return file.Path + "|missing";
        try {
            string state = file.Path + "|" + info.Length.ToString(CultureInfo.InvariantCulture) + "|" + info.LastWriteTimeUtc.Ticks.ToString(CultureInfo.InvariantCulture);
            if (!file.IsReadable) return state;
            using var stream = new FileStream(file.Path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
            using SHA256 algorithm = SHA256.Create();
            return state + "|" + ChromiumFormat.Hex(algorithm.ComputeHash(stream));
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
