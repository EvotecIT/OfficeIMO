using OfficeIMO.Archives.LinuxPackages;

namespace OfficeIMO.Archives;

public sealed partial class ArchiveReader {
    /// <summary>Reads the metadata of an RPM or Debian binary package: identity, dependencies, scripts, and configuration
    /// files. Files are neither decompressed nor listed; open the package for those.</summary>
    /// <remarks>Scripts are returned as data and never run. OpenPGP signatures are never verified. A Debian
    /// package needs no option here; <see cref="ArchiveReaderOptions.OpenPackagesAsInstalledFiles"/> only affects opening.</remarks>
    /// <exception cref="OfficeLimitExceededException">A configured limit is exhausted.</exception>
    /// <exception cref="OfficeInvalidFileException">The package is malformed or its header does not match its digest.</exception>
    /// <exception cref="NotSupportedException">The input is not an RPM or Debian binary package, or uses an unsupported version.</exception>
    public static LinuxPackageInfo ReadLinuxPackageInfo(string path, ArchiveReaderOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        using var source = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        return ReadLinuxPackageInfo(source, options, cancellationToken);
    }

    /// <summary>Reads the metadata of an RPM or Debian binary package from a stream. Seekable inputs are read from their
    /// beginning and restored to their original position. Nonseekable inputs are snapshotted from their current position.</summary>
    /// <remarks>The stream remains open. Keep seekable input bytes unchanged for the duration of this call.</remarks>
    /// <inheritdoc cref="ReadLinuxPackageInfo(string, ArchiveReaderOptions?, CancellationToken)" path="/exception"/>
    public static LinuxPackageInfo ReadLinuxPackageInfo(Stream stream, ArchiveReaderOptions? options = null,
        CancellationToken cancellationToken = default) {
        try {
            ArchiveLimits limits = CreateLimits(options ?? new ArchiveReaderOptions());
            return InspectPackage(stream, limits, input => {
                input.Position = 0;
                if (ArchiveExtractor.DetectLeadingMagic(input, cancellationToken) == ArchiveFormatKind.Rpm)
                    return new RpmPackage(input, limits, cancellationToken).ReadMetadata(cancellationToken);
                if (DebPackage.HasSignature(input, cancellationToken))
                    return new DebPackage(input, limits, cancellationToken).ReadMetadata(cancellationToken);
                throw new NotSupportedException("The input is not an RPM or Debian binary package.");
            }, cancellationToken);
        } catch (InvalidDataException error) { throw ArchiveCorruption.From(error); }
    }

    // Seekable input is read from its beginning and gets its position back; other input is copied first.
    private static T InspectPackage<T>(Stream stream, ArchiveLimits limits, Func<Stream, T> read, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanRead) throw new ArgumentException("Inspection requires a readable stream.", nameof(stream));
        cancellationToken.ThrowIfCancellationRequested();
        if (!stream.CanSeek) {
            using Stream snapshot = ArchiveFormatReader.Snapshot(stream, limits, cancellationToken);
            return read(snapshot);
        }
        long length = stream.Length;
        ArchiveLimits.Check(length, limits.Input, nameof(ArchiveReaderOptions.MaxInputBytes));
        limits.Operation.AdmitInput(length);
        long position = stream.Position;
        try { return read(stream); }
        finally { stream.Position = position; }
    }
}
