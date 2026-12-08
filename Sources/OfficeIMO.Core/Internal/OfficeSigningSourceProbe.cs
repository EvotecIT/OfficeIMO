namespace OfficeIMO.Core.Internal;

/// <summary>Opens the package a signing operation is about to change and reads its length.</summary>
internal static class OfficeSigningSourceProbe {
    /// <summary>
    /// Returns the source length. Throws <see cref="FileNotFoundException"/> only when the file is confirmed absent;
    /// access and other I/O failures return <see langword="false"/> with the reason, so signing can report them in its result.
    /// </summary>
    internal static bool TryGetLength(string fullPath, out long length, out string failure) {
        length = 0;
        failure = string.Empty;
        try {
            using var stream = new FileStream(fullPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
            length = stream.Length;
            return true;
        } catch (Exception exception) when (exception is FileNotFoundException or DirectoryNotFoundException) {
            throw new FileNotFoundException("The package file does not exist.", fullPath, exception);
        } catch (Exception exception) when (exception is UnauthorizedAccessException or IOException) {
            failure = "The package file could not be opened: " + exception.Message;
            return false;
        }
    }
}
