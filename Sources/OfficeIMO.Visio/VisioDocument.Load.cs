using OfficeIMO.Drawing;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.IO;

namespace OfficeIMO.Visio {
    // Load orchestrator for VisioDocument.
    public partial class VisioDocument {
        /// <summary>Loads an existing Visio file.</summary>
        /// <param name="path">
        /// Path to the file: an Open XML package (<c>.vsdx</c>, <c>.vssx</c>, <c>.vstx</c>, <c>.vsdm</c>, <c>.vssm</c>, <c>.vstm</c>),
        /// Visio 2003 XML (<c>.vdx</c>, <c>.vsx</c>, <c>.vtx</c>) or a Visio 2003–2010 binary file (<c>.vsd</c>, <c>.vss</c>, <c>.vst</c>).
        /// The content decides how it is read; the extension names the family of a legacy source.
        /// </param>
        /// <param name="options">Input limits, package-security options and the report callback.</param>
        /// <param name="cancellationToken">Cancels the load.</param>
        /// <returns>
        /// The document, associated with the file. A binary source is not associated, because Visio binary files can't be written;
        /// save it to a new path.
        /// </returns>
        public static VisioDocument Load(string path, VisioLoadOptions? options = null, CancellationToken cancellationToken = default) =>
            OfficeReportDelivery.Load(options?.OnReport, () => OfficeInvalidFile.Read(OfficeLimitOwners.Visio, () => LoadFile(path, options, cancellationToken)),
                (document, elapsed) => document.CreateLoadReport(path, elapsed), DiscardLoaded);

        private static VisioDocument LoadFile(string path, VisioLoadOptions? options, CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            ArgumentNullException.ThrowIfNull(path);
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            string fullPath = Path.GetFullPath(path);
            if (!File.Exists(fullPath)) throw new FileNotFoundException($"File '{fullPath}' doesn't exist.", fullPath);

            VisioLoadOptions resolved = options ?? new VisioLoadOptions();
            using var source = OpenLoadFile(fullPath, resolved, useAsync: false, out bool canBorrow);
            if (PeekSourceKind(source) is var kind && kind != SourceKind.Package) {
                byte[] legacy = ReadInput(source, resolved, cancellationToken);
                return LoadLegacy(legacy, kind, fullPath, resolved, cancellationToken);
            }
            if (canBorrow && CanLoadInPlace(source, resolved)) {
                return LoadDocumentInPlace(source, fullPath, sourceStream: null, resolved, cancellationToken);
            }
            byte[] bytes = ReadInput(source, resolved, cancellationToken);
            return LoadBuffered(bytes, fullPath, sourceStream: null, resolved, cancellationToken);
        }

        /// <summary>Loads an existing Visio document from a stream.</summary>
        /// <param name="stream">Readable source. The caller keeps ownership and disposes it.</param>
        /// <param name="options">Input limits, package-security options, the family of a legacy source and the report callback.</param>
        /// <param name="cancellationToken">Cancels the load.</param>
        /// <remarks>
        /// The content decides the format: an Open XML package, Visio 2003 XML or a Visio 2003–2010 binary file. A seekable Open XML
        /// stream is inspected and read in place. Keep it unchanged and give the loader exclusive use until it returns. The caller's
        /// position is restored and the diagram is fully loaded by then. Other streams are buffered. A writable, seekable Open XML
        /// stream becomes the destination of <see cref="Save(VisioSaveOptions?, System.Threading.CancellationToken)"/>.
        /// </remarks>
        public static VisioDocument Load(Stream stream, VisioLoadOptions? options = null, CancellationToken cancellationToken = default) =>
            OfficeReportDelivery.Load(options?.OnReport,
                () => OfficeInvalidFile.Read(OfficeLimitOwners.Visio, () => Load(stream, options, cancellationToken, allowInPlace: true)),
                (document, elapsed) => document.CreateLoadReport("Visio stream", elapsed), DiscardLoaded);

        internal static VisioDocument Load(Stream stream, VisioLoadOptions? options, CancellationToken cancellationToken,
            bool allowInPlace) {
            ArgumentNullException.ThrowIfNull(stream);
            cancellationToken.ThrowIfCancellationRequested();
            if (!stream.CanRead) throw new ArgumentException("Stream must be readable.", nameof(stream));

            VisioLoadOptions resolved = options ?? new VisioLoadOptions();
            SourceKind kind = PeekSourceKind(stream);
            Stream? associatedStream = OfficeDocumentLifecycle.ResolveAssociatedDestination(
                stream,
                OfficeDocumentAccessMode.ReadWrite);
            if (kind == SourceKind.Package && allowInPlace && CanLoadInPlace(stream, resolved)) {
                return LoadDocumentInPlace(stream, filePath: null, associatedStream, resolved, cancellationToken);
            }
            byte[] bytes = ReadInput(stream, resolved, cancellationToken);
            return LoadBuffered(bytes, filePath: null, sourceStream: associatedStream, resolved, cancellationToken);
        }

        /// <summary>Asynchronously loads an existing Visio file.</summary>
        /// <inheritdoc cref="Load(string, VisioLoadOptions?, CancellationToken)"/>
        public static Task<VisioDocument> LoadAsync(
            string path,
            VisioLoadOptions? options = null,
            CancellationToken cancellationToken = default) =>
            OfficeReportDelivery.LoadAsync(options?.OnReport, () => OfficeInvalidFile.ReadAsync(OfficeLimitOwners.Visio, async () => {
                ArgumentNullException.ThrowIfNull(path);
                ArgumentException.ThrowIfNullOrWhiteSpace(path);
                string fullPath = Path.GetFullPath(path);
                if (!File.Exists(fullPath)) throw new FileNotFoundException($"File '{fullPath}' doesn't exist.", fullPath);
                VisioLoadOptions resolved = options ?? new VisioLoadOptions();
                using var source = OpenLoadFile(fullPath, resolved, useAsync: true, out bool canBorrow);
                if (await PeekSourceKindAsync(source, cancellationToken).ConfigureAwait(false) is var kind && kind != SourceKind.Package) {
                    byte[] legacy = await ReadInputAsync(source, resolved, cancellationToken).ConfigureAwait(false);
                    return LoadLegacy(legacy, kind, fullPath, resolved, cancellationToken);
                }
                if (canBorrow && await CanLoadInPlaceAsync(source, resolved, cancellationToken).ConfigureAwait(false)) {
                    return await OfficePackageLoadSource.LoadInPlaceAsync(source,
                        () => LoadDocumentInPlace(source, fullPath, sourceStream: null, resolved, cancellationToken),
                        cancellationToken).ConfigureAwait(false);
                }
                byte[] bytes = await ReadInputAsync(source, resolved, cancellationToken).ConfigureAwait(false);
                return LoadBuffered(bytes, fullPath, sourceStream: null, resolved, cancellationToken);
            }), (document, elapsed) => document.CreateLoadReport(path, elapsed), DiscardLoaded);

        /// <summary>Asynchronously loads an existing Visio document from a caller-owned stream.</summary>
        /// <remarks>Stream handling follows <see cref="Load(Stream, VisioLoadOptions?, CancellationToken)"/>. The async
        /// in-place path applies to standard <see cref="MemoryStream"/> and <see cref="FileStream"/> sources.
        /// Custom streams are buffered.</remarks>
        public static Task<VisioDocument> LoadAsync(
            Stream stream,
            VisioLoadOptions? options = null,
            CancellationToken cancellationToken = default) =>
            OfficeReportDelivery.LoadAsync(options?.OnReport, () => OfficeInvalidFile.ReadAsync(OfficeLimitOwners.Visio, async () => {
                ArgumentNullException.ThrowIfNull(stream);
                if (!stream.CanRead) throw new ArgumentException("Stream must be readable.", nameof(stream));
                VisioLoadOptions resolved = options ?? new VisioLoadOptions();
                SourceKind kind = await PeekSourceKindAsync(stream, cancellationToken).ConfigureAwait(false);
                Stream? associatedStream = OfficeDocumentLifecycle.ResolveAssociatedDestination(stream, OfficeDocumentAccessMode.ReadWrite);
                if (kind == SourceKind.Package && await CanLoadInPlaceAsync(stream, resolved, cancellationToken).ConfigureAwait(false)) {
                    return await OfficePackageLoadSource.LoadInPlaceAsync(stream,
                        () => LoadDocumentInPlace(stream, filePath: null, associatedStream, resolved, cancellationToken),
                        cancellationToken).ConfigureAwait(false);
                }
                byte[] bytes = await ReadInputAsync(stream, resolved, cancellationToken).ConfigureAwait(false);
                return LoadBuffered(bytes, filePath: null, sourceStream: associatedStream, resolved, cancellationToken);
            }), (document, elapsed) => document.CreateLoadReport("Visio stream", elapsed), DiscardLoaded);

        private static void DiscardLoaded(VisioDocument document) => document.Dispose();

        private OfficeConversionReport CreateLoadReport(string source, TimeSpan elapsed) =>
            _importReport ?? new OfficeConversionReport(source, "Visio", itemsWritten: _pages.Count, elapsed: elapsed);

        /// <summary>How a Visio source is encoded.</summary>
        private enum SourceKind { Package, LegacyXml, LegacyBinary }

        private const int SignatureLength = 8;

        private static SourceKind Classify(byte[] head, int count) =>
            HasCompoundSignature(head, count) ? SourceKind.LegacyBinary
            : LooksLikeXml(head, count) ? SourceKind.LegacyXml
            : SourceKind.Package;

        /// <summary>
        /// Reads the first bytes of a seekable source, which is read from its beginning like the rest of the load, and restores its
        /// position. A non-seekable source is classified once buffered.
        /// </summary>
        private static SourceKind PeekSourceKind(Stream stream) {
            if (!stream.CanSeek) return SourceKind.Package;
            long position = stream.Position;
            byte[] head = new byte[SignatureLength];
            int count = 0;
            try {
                stream.Position = 0;
                int read;
                while (count < head.Length && (read = stream.Read(head, count, head.Length - count)) > 0) count += read;
            } finally {
                stream.Position = position;
            }
            return Classify(head, count);
        }

        private static async Task<SourceKind> PeekSourceKindAsync(Stream stream, CancellationToken cancellationToken) {
            if (!stream.CanSeek) return SourceKind.Package;
            long position = stream.Position;
            byte[] head = new byte[SignatureLength];
            int count = 0;
            try {
                stream.Position = 0;
                int read;
                while (count < head.Length && (read = await stream.ReadAsync(head, count, head.Length - count, cancellationToken).ConfigureAwait(false)) > 0) count += read;
            } finally {
                stream.Position = position;
            }
            return Classify(head, count);
        }

        /// <summary>Loads buffered bytes, which may hold any of the Visio encodings.</summary>
        private static VisioDocument LoadBuffered(byte[] bytes, string? filePath, Stream? sourceStream, VisioLoadOptions options,
            CancellationToken cancellationToken) {
            SourceKind kind = Classify(bytes, Math.Min(bytes.Length, SignatureLength));
            return kind == SourceKind.Package
                ? LoadDocument(bytes, filePath, sourceStream, options, cancellationToken)
                : LoadLegacy(bytes, kind, filePath, options, cancellationToken);
        }

        /// <summary>
        /// Imports a legacy source. A Visio 2003 XML file stays associated, because <see cref="Save(VisioSaveOptions?, CancellationToken)"/>
        /// can write it again; a binary file and a legacy stream are not.
        /// </summary>
        private static VisioDocument LoadLegacy(byte[] bytes, SourceKind kind, string? filePath, VisioLoadOptions options,
            CancellationToken cancellationToken) {
            if (kind == SourceKind.LegacyBinary) {
                return LoadLegacyBinary(bytes, LegacyBinaryFamily(filePath, options), options, cancellationToken);
            }
            VisioDocument document = LoadLegacyXml(bytes, LegacyXmlFamily(filePath, options), options, cancellationToken);
            if (filePath != null && IsLegacyXmlPath(filePath)) document._filePath = filePath;
            return document;
        }

        private static VisioDocument LoadDocument(
            byte[] bytes,
            string? filePath,
            Stream? sourceStream,
            VisioLoadOptions options,
            CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            ValidatePackageSecurity(bytes, options);
            cancellationToken.ThrowIfCancellationRequested();
            long maxPackageXmlCharacters = (options.Limits ?? throw new ArgumentNullException(nameof(options.Limits))).MaxPackageXmlCharacters;
            using var buffer = new MemoryStream(bytes, writable: false);
            using VisioPackage package = VisioPackage.Open(buffer);
            VisioDocument document = LoadCore(package, filePath, cancellationToken, maxPackageXmlCharacters);
            document._loadedSignatureInfo = InspectPackageSignatures(bytes);
            document._sourceStream = sourceStream;
            cancellationToken.ThrowIfCancellationRequested();
            return document;
        }

        // A secure load borrows a file only while it can exclude writers. Keep accepting a shared
        // file when a competing handle prevents that open, by checking and reading one snapshot.
        private static FileStream OpenLoadFile(string path, VisioLoadOptions options, bool useAsync, out bool canBorrow) {
            const FileShare sharedWriters = FileShare.ReadWrite | FileShare.Delete;
            int bufferSize = useAsync ? 81920 : 4096;
            FileStream? stable = options.PackageSecurity == null ? null : OfficeStableFileRead.TryOpen(path, bufferSize, useAsync);
            canBorrow = options.PackageSecurity == null || stable != null;
            return stable ?? new FileStream(path, FileMode.Open, FileAccess.Read, sharedWriters, bufferSize, useAsync);
        }

        // The diagram is materialized while the package is open, so a seekable source can be read in place.
        private static bool CanLoadInPlace(Stream stream, VisioLoadOptions options) =>
            OfficePackageLoadSource.CanReadInPlace(stream, OfficeDocumentAccessMode.ReadOnly, ResolveInputLimit(options));

        private static Task<bool> CanLoadInPlaceAsync(Stream stream, VisioLoadOptions options,
            CancellationToken cancellationToken) =>
            OfficePackageLoadSource.CanReadInPlaceAsync(stream, OfficeDocumentAccessMode.ReadOnly, ResolveInputLimit(options), cancellationToken);

        private static VisioDocument LoadDocumentInPlace(
            Stream stream,
            string? filePath,
            Stream? sourceStream,
            VisioLoadOptions options,
            CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            long originalPosition = stream.Position;
            try {
                using OfficePackageSourceView view = OfficePackageLoadSource.OpenInPlace(stream);
                OfficePackageLoadSource.InspectInPlace(view, options.PackageSecurity, capture: false, cancellationToken);
                long maxPackageXmlCharacters = (options.Limits ?? throw new ArgumentNullException(nameof(options.Limits))).MaxPackageXmlCharacters;
                using VisioPackage package = VisioPackage.Open(view);
                VisioDocument document = LoadCore(package, filePath, cancellationToken, maxPackageXmlCharacters);
                document._loadedSignatureInfo = InspectPackageSignatures(view);
                document._sourceStream = sourceStream;
                cancellationToken.ThrowIfCancellationRequested();
                return document;
            } finally {
                stream.Position = originalPosition;
            }
        }

        private static byte[] ReadInput(Stream source, VisioLoadOptions options, CancellationToken cancellationToken) {
            long limit = ResolveInputLimit(options);
            try {
                return OfficeStreamReader.ReadAllBytes(source, cancellationToken, limit);
            } catch (InvalidDataException exception) when (IsPackageSizeLimit(exception, limit, options)) {
                throw PackageSizeLimit(limit, exception);
            }
        }

        private static async Task<byte[]> ReadInputAsync(Stream source, VisioLoadOptions options, CancellationToken cancellationToken) {
            long limit = ResolveInputLimit(options);
            try {
                return await OfficeStreamReader.ReadAllBytesAsync(source, cancellationToken, limit).ConfigureAwait(false);
            } catch (InvalidDataException exception) when (IsPackageSizeLimit(exception, limit, options)) {
                throw PackageSizeLimit(limit, exception);
            }
        }

        // The smaller of the two byte limits stops the read, and the failure names the one that did. The loader names MaxInputBytes itself.
        private static bool IsPackageSizeLimit(InvalidDataException exception, long limit, VisioLoadOptions options) =>
            limit < options.MaxInputBytes && OfficeStreamReader.IsSizeLimitException(exception);

        private static OfficeLimitExceededException PackageSizeLimit(long limit, InvalidDataException exception) =>
            OfficePackageSecurityInspector.LimitExceeded(OfficePackageSecurityRule.PackageSize, exception.Message, null, limit,
                owner: OfficeLimitOwners.Visio, innerException: exception);

        private static long ResolveInputLimit(VisioLoadOptions options) {
            long configured = options.MaxInputBytes;
            if (configured < 1) {
                throw new ArgumentOutOfRangeException(nameof(VisioLoadOptions.MaxInputBytes));
            }
            if (options.PackageSecurity == null) return configured;
            long packageLimit = options.PackageSecurity.MaxPackageBytes;
            if (packageLimit < 1) {
                throw new ArgumentOutOfRangeException(nameof(OfficePackageSecurityOptions.MaxPackageBytes));
            }
            return Math.Min(configured, packageLimit);
        }

        private static void ValidatePackageSecurity(byte[] bytes, VisioLoadOptions options) {
            if (options.PackageSecurity != null) {
                OfficePackageSecurityInspector.Validate(bytes, options.PackageSecurity);
            } else {
                OfficePackageSecurityInspector.ValidateDefaultExpandedSize(bytes);
            }
        }
    }
}
