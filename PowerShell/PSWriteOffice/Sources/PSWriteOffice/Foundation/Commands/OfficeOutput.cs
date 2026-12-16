using OfficeIMO;

namespace PSWriteOffice.Foundation;

/// <summary>Applies shared overwrite policy to a completed Export-/Convert- or New- file write.</summary>
/// <remarks>Call after provider resolution and ShouldProcess on the pipeline thread.</remarks>
internal static class OfficeOutput {
    internal static void Write(string path, Action<Stream> writer, bool noClobber, CancellationToken cancellationToken = default) {
        OfficePath.ValidateDestination(path, noClobber);
        OfficeFile.Write(path, writer, noClobber ? OfficeFileConflictPolicy.Fail : OfficeFileConflictPolicy.Replace, cancellationToken);
    }
    internal static void WriteNew(string path, Action<Stream> writer, bool force, CancellationToken cancellationToken = default) =>
        Write(path, writer, noClobber: !force, cancellationToken);
}
