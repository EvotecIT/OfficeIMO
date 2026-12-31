using OfficeIMO.Core.Internal.OpenXml;
using System.IO.Compression;
using System.Buffers;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Provides bounded, exact-size reads for package parts whose OPC streams do not expose
    /// their declared uncompressed length. This avoids repeated growth copies on large sheets.
    /// </summary>
    internal sealed partial class OpenXmlPackagePartBufferReader : IDisposable {
        private readonly Stream _stream;
        private ZipArchive? _archive;
        private readonly Dictionary<string, PartEntry> _entries;
        private int _archiveEntryCount;
        private readonly bool _sharedEntryIndex;
        private readonly object _prefetchSync = new object();
        private ExcelBackgroundWork<PrefetchedPartBuffer?>? _prefetchTask;
        private CancellationTokenSource? _prefetchCancellation;
        private string? _prefetchPartName;
        private bool _disposed;
        // Opens another stream over the same package bytes, for a reader with its own archive cursor.
        private Func<Stream>? _openSiblingStream;

        private OpenXmlPackagePartBufferReader(Stream stream, bool allowPipelining = false, bool ignoreWhitespaceNames = false) {
            AllowsPipelining = allowPipelining;
            _stream = stream;
            Dictionary<string, PartEntry>? scanned = TryIndexScannedDirectory(ignoreWhitespaceNames);
            if (scanned != null) {
                _entries = scanned;
                return;
            }
            _archive = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);
            try {
                _entries = IndexArchive(_archive, ignoreWhitespaceNames);
                _archiveEntryCount = _archive.Entries.Count;
                _zipCoordinates = null;
                _checkedZipCoordinates = false;
            } catch {
                _archive.Dispose();
                throw;
            }
        }

        /// <summary>
        /// Opens a ZIP reader that takes ownership of the supplied stream, including when
        /// the stream does not contain a readable ZIP archive.
        /// </summary>
        internal static OpenXmlPackagePartBufferReader? TryOpen(Stream stream, bool allowPipelining = false, bool ignoreWhitespaceNames = false) {
            ArgumentNullException.ThrowIfNull(stream);
            try {
                var reader = new OpenXmlPackagePartBufferReader(stream, allowPipelining, ignoreWhitespaceNames) {
                    _openSiblingStream = SharedReadOnlyFileSnapshot.GetViewFactory(stream)
                };
                return reader;
            } catch (OpenXmlPackagePartIndexException) {
                stream.Dispose();
                throw;
            } catch (InvalidDataException) {
                stream.Dispose();
                return null;
            } catch (IOException) {
                stream.Dispose();
                return null;
            } catch (UnauthorizedAccessException) {
                stream.Dispose();
                return null;
            } catch (NotSupportedException) {
                stream.Dispose();
                return null;
            } catch (ArgumentException) {
                stream.Dispose();
                return null;
            }
        }

        internal static OpenXmlPackagePartBufferReader? TryOpen(byte[] bytes, bool allowPipelining = false, bool ignoreWhitespaceNames = false) {
            MemoryStream? stream = null;
            try {
                stream = new MemoryStream(bytes, 0, bytes.Length, writable: false, publiclyVisible: false);
                var reader = new OpenXmlPackagePartBufferReader(stream, allowPipelining, ignoreWhitespaceNames) {
                    _openSiblingStream = () => new MemoryStream(bytes, 0, bytes.Length, writable: false, publiclyVisible: false)
                };
                stream = null;
                return reader;
            } catch (OpenXmlPackagePartIndexException) {
                stream?.Dispose();
                throw;
            } catch (InvalidDataException) {
                stream?.Dispose();
                return null;
            } catch (ArgumentException) {
                stream?.Dispose();
                return null;
            }
        }

        internal bool TryRead(
            Uri partUri,
            int maximumBytes,
            CancellationToken cancellationToken,
            out byte[]? buffer,
            out int length) {
            if (_disposed) {
                throw new ObjectDisposedException(nameof(OpenXmlPackagePartBufferReader));
            }
            cancellationToken.ThrowIfCancellationRequested();
            buffer = null;
            length = 0;
            return TryRead(
                partUri.OriginalString,
                maximumBytes,
                cancellationToken,
                out buffer,
                out length);
        }

        internal bool TryRead(
            string partName,
            int maximumBytes,
            CancellationToken cancellationToken,
            out byte[]? buffer,
            out int length,
            Func<byte[], int, bool>? acceptPrefix = null) =>
            TryRead(partName, maximumBytes, cancellationToken, out buffer, out length, out _, acceptPrefix);

        internal bool TryRead(
            string partName,
            int maximumBytes,
            CancellationToken cancellationToken,
            out byte[]? buffer,
            out int length,
            out bool validatedIndexedXml,
            Func<byte[], int, bool>? acceptPrefix = null,
            OpenXmlPartProgress? progress = null) {
            validatedIndexedXml = false;
            if (_disposed) {
                throw new ObjectDisposedException(nameof(OpenXmlPackagePartBufferReader));
            }
            ArgumentOutOfRangeException.ThrowIfNegative(maximumBytes);
            cancellationToken.ThrowIfCancellationRequested();
            buffer = null;
            length = 0;
            string normalizedPartName = NormalizePartName(partName);
            _entries.TryGetValue(normalizedPartName, out PartEntry? entry);
            if (entry == null || entry.Length < 0 || entry.Length > maximumBytes || entry.Length > int.MaxValue) {
                return false;
            }

            ExcelBackgroundWork<PrefetchedPartBuffer?>? prefetchTask = null;
            CancellationTokenSource? prefetchCancellation = null;
            lock (_prefetchSync) {
                if (string.Equals(_prefetchPartName, normalizedPartName, StringComparison.OrdinalIgnoreCase)) {
                    prefetchTask = _prefetchTask;
                    prefetchCancellation = _prefetchCancellation;
                    _prefetchTask = null;
                    _prefetchCancellation = null;
                    _prefetchPartName = null;
                }
            }

            PrefetchedPartBuffer? prefetched;
            if (prefetchTask != null) {
                try {
                    prefetched = prefetchTask.GetResult();
                } finally {
                    prefetchCancellation?.Dispose();
                }
            } else {
                prefetched = ReadPart(entry, normalizedPartName, cancellationToken, acceptPrefix, progress);
            }
            if (prefetched == null) return false;
            using (prefetched) {
                // Prefetch may already have completed without the caller's prefix filter.
                if (prefetchTask != null && acceptPrefix != null && !prefetched.AcceptsPrefix(acceptPrefix)) return false;
                validatedIndexedXml = prefetched.ValidatedIndexedXml;
                prefetched.Detach(out buffer, out length);
                return true;
            }
        }

        internal void BeginPrefetch(
            string partName,
            int maximumBytes,
            CancellationToken cancellationToken,
            Func<byte[], int, bool>? acceptPrefix = null) {
            string normalizedPartName = NormalizePartName(partName);
            if (_disposed) throw new ObjectDisposedException(nameof(OpenXmlPackagePartBufferReader));
            ArgumentOutOfRangeException.ThrowIfNegative(maximumBytes);
            cancellationToken.ThrowIfCancellationRequested();
            if (!_entries.TryGetValue(normalizedPartName, out PartEntry? entry)
                || entry.Length < 0
                || entry.Length > maximumBytes
                || entry.Length > int.MaxValue) {
                return;
            }

            lock (_prefetchSync) {
                if (_prefetchTask != null) {
                    throw new InvalidOperationException("A package-part prefetch is already active.");
                }
                var linked = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
                _prefetchCancellation = linked;
                _prefetchPartName = normalizedPartName;
                _prefetchTask = new ExcelBackgroundWork<PrefetchedPartBuffer?>(
                    () => ReadPart(entry, normalizedPartName, linked.Token, acceptPrefix));
            }
        }

        /// <summary>
        /// Transfers one already-read part to the next buffered read. Snapshot qualification
        /// and indexing keep their own validation, but need not inflate the same bytes twice.
        /// The existing single prefetch slot bounds retention and owns disposal after transfer.
        /// </summary>
        internal bool TryRetainReadBuffer(string partName, byte[] buffer, int length, bool validatedIndexedXml) {
            string normalizedPartName = NormalizePartName(partName);
            lock (_prefetchSync) {
                if (_disposed || _prefetchTask != null) return false;
                _prefetchPartName = normalizedPartName;
                _prefetchTask = ExcelBackgroundWork<PrefetchedPartBuffer?>.FromResult(new PrefetchedPartBuffer(buffer, length, validatedIndexedXml));
                return true;
            }
        }

        /// <summary>Gets whether a retained or prefetched buffer is waiting for the next read of the part.</summary>
        internal bool HoldsReadBuffer(string partName) {
            string normalizedPartName = NormalizePartName(partName);
            lock (_prefetchSync) {
                return _prefetchTask != null
                    && string.Equals(_prefetchPartName, normalizedPartName, StringComparison.OrdinalIgnoreCase);
            }
        }

        private PrefetchedPartBuffer? ReadPart(
            PartEntry entry,
            string normalizedPartName,
            CancellationToken cancellationToken,
            Func<byte[], int, bool>? acceptPrefix = null,
            OpenXmlPartProgress? progress = null) {
            int length = checked((int)entry.Length);
            byte[]? prefix = null;
            try {
                using Stream input = OpenEntry(entry, cancellationToken);
                int prefixLength = acceptPrefix == null ? 0 : Math.Min(length, 256);
                if (acceptPrefix != null) {
                    prefix = ArrayPool<byte>.Shared.Rent(Math.Max(1, prefixLength));
                    ReadPartPrefix(input, prefix, prefixLength, normalizedPartName, cancellationToken);
                    if (!acceptPrefix(prefix, prefixLength)) return null;
                }
                byte[] output = OpenXmlPartBufferPool.Rent(length);
                try {
                    if (prefixLength != 0) Buffer.BlockCopy(prefix!, 0, output, 0, prefixLength);
                    ReadPartContents(input, output, length, normalizedPartName, cancellationToken, prefixLength,
                        progress == null ? null : written => progress.Written(output, written, length));
                    return new PrefetchedPartBuffer(output, length);
                } catch {
                    progress?.Stop();
                    OpenXmlPartBufferPool.Return(output);
                    throw;
                }
            } finally {
                if (prefix != null) ArrayPool<byte>.Shared.Return(prefix, clearArray: true);
            }
        }

        private static void ReadPartPrefix(Stream input, byte[] prefix, int length,
            string normalizedPartName, CancellationToken cancellationToken) {
            int offset = 0;
            while (offset < length) {
                cancellationToken.ThrowIfCancellationRequested();
                int read = input.Read(prefix, offset, length - offset);
                if (read == 0) {
                    throw new EndOfStreamException(
                        $"Package part '{FormatPartNameForDisplay(normalizedPartName)}' ended within its {length}-byte prefix.");
                }
                offset += read;
            }
            cancellationToken.ThrowIfCancellationRequested();
        }

        internal bool ContainsPart(string partName) {
            if (_disposed) {
                throw new ObjectDisposedException(nameof(OpenXmlPackagePartBufferReader));
            }

            return _entries.ContainsKey(NormalizePartName(partName));
        }

        /// <summary>Gets the ZIP-declared uncompressed length without reading the part.</summary>
        internal bool TryGetLength(string partName, out long length) {
            if (_disposed) throw new ObjectDisposedException(nameof(OpenXmlPackagePartBufferReader));
            if (_entries.TryGetValue(NormalizePartName(partName), out PartEntry? entry)) {
                length = entry.Length;
                return true;
            }
            length = 0;
            return false;
        }

        /// <summary>Whether the part's size lies in this range and its stored data is not larger than the part itself.</summary>
        internal bool HasOrdinarySize(string partName, int minimumBytes, int maximumBytes) =>
            _entries.TryGetValue(NormalizePartName(partName), out PartEntry? entry)
            && entry.Length >= minimumBytes && entry.Length <= maximumBytes && entry.CompressedLength <= entry.Length;

        internal Stream OpenPart(
            string partName,
            int maximumBytes,
            CancellationToken cancellationToken = default,
            int maximumBufferedBytes = 8192,
            Func<byte[], int, bool>? acceptBufferedPrefix = null,
            string limitName = "MaxPackagePartBytes",
            OpenXmlPartProgress? progress = null) {
            string normalizedPartName = NormalizePartName(partName);
            PartEntry entry = GetReadableEntry(normalizedPartName, maximumBytes, cancellationToken, limitName);

            // Small parts use the standard pool. Opted-in larger parts use the exact-size
            // part pool only when their prefix qualifies for the caller's indexed parser.
            if (entry.Length > 8192) {
                if (entry.Length <= maximumBufferedBytes
                    && TryRead(normalizedPartName, Math.Min(maximumBytes, maximumBufferedBytes),
                        cancellationToken, out byte[]? buffered, out int bufferedLength, out _, acceptBufferedPrefix, progress)) {
                    return new OpenXmlPooledPartStream(buffered!, bufferedLength, usesPartBufferPool: true);
                }
                return new OpenXmlPartLengthStream(OpenEntry(entry, cancellationToken), entry.Length, normalizedPartName);
            }

            int length = checked((int)entry.Length);
            byte[] buffer = ArrayPool<byte>.Shared.Rent(Math.Max(1, length));
            try {
                using Stream input = OpenEntry(entry, cancellationToken);
                ReadPartContents(input, buffer, length, normalizedPartName, cancellationToken);
                return new OpenXmlPooledPartStream(buffer, length);
            } catch {
                ArrayPool<byte>.Shared.Return(buffer, clearArray: true);
                throw;
            }
        }

        internal OfficePooledBytes ReadMetadataPart(string partName, int maximumBytes, CancellationToken cancellationToken) {
            string normalizedPartName = NormalizePartName(partName);
            PartEntry entry = GetReadableEntry(normalizedPartName, maximumBytes, cancellationToken,
                nameof(ExcelReaderOptions.MaxMetadataPartBytes));
            OfficePooledBytes content = OfficePooledBytes.Rent(checked((int)entry.Length));
            try {
                using Stream input = OpenEntry(entry, cancellationToken);
                ReadPartContents(input, content.Array, content.Length, normalizedPartName, cancellationToken);
                return content;
            } catch {
                content.Dispose();
                throw;
            }
        }

        private PartEntry GetReadableEntry(string normalizedPartName, int maximumBytes, CancellationToken cancellationToken, string limitName) {
            if (_disposed) {
                throw new ObjectDisposedException(nameof(OpenXmlPackagePartBufferReader));
            }
            ArgumentOutOfRangeException.ThrowIfNegative(maximumBytes);
            cancellationToken.ThrowIfCancellationRequested();

            if (!_entries.TryGetValue(normalizedPartName, out PartEntry? entry)) {
                throw new InvalidDataException($"Package part '{FormatPartNameForDisplay(normalizedPartName)}' is missing.");
            }
            if (entry.Length < 0) {
                throw new InvalidDataException($"Package part '{FormatPartNameForDisplay(normalizedPartName)}' declares a negative length.");
            }
            if (entry.Length > maximumBytes) {
                throw ExcelReadLimitFailure.Create(limitName, maximumBytes,
                    $"Package part '{FormatPartNameForDisplay(normalizedPartName)}' declares {entry.Length} bytes, exceeding the supported limit of {maximumBytes} bytes.");
            }

            return entry;
        }

        private static void ReadPartContents(
            Stream input,
            byte[] output,
            int length,
            string normalizedPartName,
            CancellationToken cancellationToken,
            int offset = 0,
            Action<int>? publish = null) {
#if NET8_0_OR_GREATER
            // CopyTo can consume an empty compressed tail without writing output, so
            // cancellable reads retain the input-progress checks in the bounded loop.
            if (!cancellationToken.CanBeCanceled && length - offset >= 1_048_576 && input is DeflateStream or DeclaredLengthInflateStream) {
                using var target = new ExactPartCopyTarget(output, offset, length, normalizedPartName, cancellationToken, publish);
                input.CopyTo(target, 128 * 1024);
                offset = target.Written;
            } else
#endif
            while (offset < length) {
                cancellationToken.ThrowIfCancellationRequested();
                int read = input.Read(output, offset, length - offset);
                if (read == 0) break;
                offset += read;
                publish?.Invoke(offset);
            }
            if (offset != length) {
                throw ExcelPackagePartLengthFailure.Create(
                    $"Package part '{FormatPartNameForDisplay(normalizedPartName)}' ended after {offset} of {length} declared bytes.");
            }
            cancellationToken.ThrowIfCancellationRequested();
            if (input.ReadByte() >= 0) {
                throw ExcelPackagePartLengthFailure.Create(
                    $"Package part '{FormatPartNameForDisplay(normalizedPartName)}' exceeds its declared decompressed length of {length} bytes.");
            }
        }

        internal IReadOnlyCollection<string> IndexedPartNames => _entries.Keys;

        private static string NormalizePartName(string partName) {
            ArgumentException.ThrowIfNullOrWhiteSpace(partName);
            if (partName.IndexOf('\\') >= 0) {
                throw new OpenXmlPackagePartIndexException($"Package part name '{partName}' contains a backslash.");
            }

            string normalized = partName.TrimStart('/');
            // Every package has this name, and the general encoding below is costly on first use.
            if (normalized == "[Content_Types].xml") return "%5BContent_Types%5D.xml";
            return OpenXmlPartName.IsCanonicalPath(normalized) ? normalized : EncodePartName(partName, normalized);
        }

        private static string EncodePartName(string partName, string normalized) {
            string[] encodedSegments = normalized.Split('/');
            var canonicalSegments = new string[encodedSegments.Length];
            for (int index = 0; index < encodedSegments.Length; index++) {
                string encodedSegment = encodedSegments[index];
                if (encodedSegment.Length == 0) {
                    throw new OpenXmlPackagePartIndexException($"Package part name '{partName}' contains an empty segment.");
                }

                for (int characterIndex = 0; characterIndex < encodedSegment.Length; characterIndex++) {
                    if (encodedSegment[characterIndex] != '%') continue;
                    if (characterIndex + 2 >= encodedSegment.Length
                        || !IsHexDigit(encodedSegment[characterIndex + 1])
                        || !IsHexDigit(encodedSegment[characterIndex + 2])) {
                        throw new OpenXmlPackagePartIndexException($"Package part name '{partName}' contains invalid percent encoding.");
                    }
                    characterIndex += 2;
                }

                string decodedSegment;
                try {
                    decodedSegment = Uri.UnescapeDataString(encodedSegment);
                } catch (UriFormatException exception) {
                    throw new OpenXmlPackagePartIndexException(
                        $"Package part name '{partName}' contains invalid percent encoding.",
                        exception);
                }
                if (decodedSegment.Length == 0
                    || decodedSegment == "."
                    || decodedSegment == ".."
                    || decodedSegment.IndexOf('/') >= 0
                    || decodedSegment.IndexOf('\\') >= 0
                    || decodedSegment.Any(char.IsControl)) {
                    throw new OpenXmlPackagePartIndexException($"Package part name '{partName}' is not safe.");
                }

                // OPC relationship targets are URI-encoded while ZIP writers differ on
                // whether FullName exposes the encoded or decoded spelling. Re-encode once
                // to an idempotent URI key so %20 and %2520 remain distinct.
                canonicalSegments[index] = Uri.EscapeDataString(decodedSegment);
            }

            return string.Join("/", canonicalSegments);
        }

        private static string FormatPartNameForDisplay(string canonicalPartName) {
            try {
                return Uri.UnescapeDataString(canonicalPartName);
            } catch (UriFormatException) {
                return canonicalPartName;
            }
        }

        private static bool IsHexDigit(char value) =>
            value is >= '0' and <= '9'
            || value is >= 'a' and <= 'f'
            || value is >= 'A' and <= 'F';

        public void Dispose() {
            if (_disposed) {
                return;
            }
            _disposed = true;
            ExcelBackgroundWork<PrefetchedPartBuffer?>? prefetchTask;
            CancellationTokenSource? prefetchCancellation;
            lock (_prefetchSync) {
                prefetchTask = _prefetchTask;
                prefetchCancellation = _prefetchCancellation;
                _prefetchTask = null;
                _prefetchCancellation = null;
                _prefetchPartName = null;
            }
            prefetchCancellation?.Cancel();
            try {
                prefetchTask?.Join()?.Dispose();
            } catch {
                // Disposal observes unconsumed canceled or faulted prefetch work.
            } finally {
                prefetchCancellation?.Dispose();
            }
            _archive?.Dispose();
            _stream.Dispose();
        }

        private sealed class PrefetchedPartBuffer : IDisposable {
            private byte[]? _buffer;

            internal PrefetchedPartBuffer(byte[] buffer, int length, bool validatedIndexedXml = false) {
                _buffer = buffer;
                Length = length;
                ValidatedIndexedXml = validatedIndexedXml;
            }

            internal int Length { get; }
            internal bool ValidatedIndexedXml { get; }

            internal bool AcceptsPrefix(Func<byte[], int, bool> predicate) =>
                predicate(_buffer ?? throw new ObjectDisposedException(nameof(PrefetchedPartBuffer)), Math.Min(Length, 256));

            internal void Detach(out byte[] buffer, out int length) {
                buffer = _buffer ?? throw new ObjectDisposedException(nameof(PrefetchedPartBuffer));
                _buffer = null;
                length = Length;
            }

            public void Dispose() {
                byte[]? buffer = _buffer;
                _buffer = null;
                OpenXmlPartBufferPool.Return(buffer);
            }
        }
    }

    /// <summary>Follows a part while it is inflated into its buffer, on the inflating thread.</summary>
    internal abstract class OpenXmlPartProgress {
        /// <summary>The first <paramref name="written"/> of <paramref name="total"/> bytes are final.</summary>
        internal abstract void Written(byte[] buffer, int written, int total);

        /// <summary>The part could not be read; the buffer must not be used after this returns.</summary>
        internal abstract void Stop();
    }

    internal sealed class OpenXmlPackagePartIndexException : IOException {
        internal OpenXmlPackagePartIndexException(string message) : base(message) { }

        internal OpenXmlPackagePartIndexException(string message, Exception innerException)
            : base(message, innerException) { }
    }
}
