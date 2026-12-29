using OfficeIMO.Core.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        /// <summary>
        /// A finished package, in the pooled chunks it was built in or as one array. A save writes the chunks straight to
        /// its destination, and the array is made only when the document reads or edits the package again.
        /// </summary>
        /// <remarks>
        /// The chunks go back to the pool once nothing can need them: the array exists or the package was released, and
        /// no save is still writing them.
        /// </remarks>
        internal sealed class ExcelFinishedPackage : IExcelPooledCells {
            private readonly object _gate = new();
            private LimitedMemoryStream? _chunks;
            private byte[]? _bytes;
            private int _holds;
            private bool _released;

            internal ExcelFinishedPackage(byte[] bytes) {
                _bytes = bytes;
                Length = bytes.Length;
            }

            /// <summary>Takes over <paramref name="chunks"/>, which the package disposes. The caller holds the new package.</summary>
            internal ExcelFinishedPackage(LimitedMemoryStream chunks) {
                _chunks = chunks;
                _holds = 1;
                Length = (int)chunks.Length;
            }

            /// <summary>A package over <paramref name="bytes"/> that the caller holds.</summary>
            internal static ExcelFinishedPackage Hold(byte[] bytes) => new(bytes) { _holds = 1 };

            internal int Length { get; }

            /// <summary>Whether <paramref name="bytes"/> is the array this package is kept in.</summary>
            internal bool IsHeldIn(byte[] bytes) => ReferenceEquals(Volatile.Read(ref _bytes), bytes);

            /// <summary>Returns the package as one array, the same one every time, or null once it was released.</summary>
            internal byte[]? TryGetBytes() {
                byte[]? bytes = Volatile.Read(ref _bytes);
                if (bytes != null) return bytes;
                lock (_gate) {
                    if (_bytes == null && _chunks != null) {
                        Volatile.Write(ref _bytes, _chunks.ToArray());
                        ReturnUnusedChunks();
                    }
                    return _bytes;
                }
            }

            /// <summary>The array of a package the caller holds.</summary>
            internal byte[] GetHeldBytes() => TryGetBytes() ?? throw new ObjectDisposedException(nameof(ExcelDocument));

            /// <summary>Keeps the content until <see cref="EndHold"/>; false when it was released before.</summary>
            internal bool TryHold() {
                lock (_gate) {
                    if (_bytes == null && _chunks == null) return false;
                    _holds++;
                    return true;
                }
            }

            internal void EndHold() {
                lock (_gate) {
                    _holds--;
                    ReturnUnusedChunks();
                }
            }

            /// <summary>Gives the chunks up, now or when the last holder is done. An array stays readable.</summary>
            public void Release() {
                lock (_gate) {
                    _released = true;
                    ReturnUnusedChunks();
                }
            }

            private void ReturnUnusedChunks() {
                if (_holds != 0 || !_released && _bytes == null) return;
                _chunks?.Dispose();
                _chunks = null;
            }

            /// <summary>Reads a package that was just built, before anything else can use it.</summary>
            internal T ReadHeld<T>(Func<Stream, T> read) {
                Stream source = (Stream?)_chunks ?? OpenSnapshot(GetHeldBytes());
                source.Position = 0;
                return read(source);
            }

            /// <summary>Reads from the chunks the package is still kept in; false when it is an array or was released.</summary>
            internal bool TryReadChunks<T>(Func<Stream, T> read, out T value) {
                // The chunks have one read position, so only one reader uses it at a time.
                lock (_gate) {
                    if (_bytes == null && _chunks is { } chunks) {
                        chunks.Position = 0;
                        value = read(chunks);
                        return true;
                    }
                }
                value = default!;
                return false;
            }

            /// <summary>Writes a held package at the destination's position.</summary>
            internal void CopyTo(Stream destination, CancellationToken cancellationToken) {
                if (!TryGetHeldChunks(destination, out LimitedMemoryStream chunks, out byte[] bytes)) {
                    OfficeStreamWriter.CopyBytes(destination, new ArraySegment<byte>(bytes), cancellationToken);
                    return;
                }
                for (int position = 0; position < Length;) {
                    ArraySegment<byte> part = chunks.PartAt(position);
                    OfficeStreamWriter.CopyBytes(destination, part, cancellationToken);
                    position += part.Count;
                }
            }

            /// <inheritdoc cref="CopyTo"/>
            internal async Task CopyToAsync(Stream destination, CancellationToken cancellationToken) {
                if (!TryGetHeldChunks(destination, out LimitedMemoryStream chunks, out byte[] bytes)) {
                    await destination.WriteAsync(bytes, 0, bytes.Length, cancellationToken).ConfigureAwait(false);
                    return;
                }
                for (int position = 0; position < Length;) {
                    ArraySegment<byte> part = chunks.PartAt(position);
                    await destination.WriteAsync(part.Array!, part.Offset, part.Count, cancellationToken).ConfigureAwait(false);
                    position += part.Count;
                }
            }

            private bool TryGetHeldChunks(Stream destination, out LimitedMemoryStream chunks, out byte[] bytes) {
                lock (_gate) {
                    // Nothing returns the chunks of a held package, so they can be read outside the gate.
                    chunks = _chunks!;
                    bytes = _bytes!;
                    if (_chunks == null) {
                        if (_bytes == null) throw new ObjectDisposedException(nameof(ExcelDocument));
                        return false;
                    }
                }
                // Several writes would otherwise grow a memory stream by doubling it.
                if (destination.GetType() == typeof(MemoryStream)) {
                    var memory = (MemoryStream)destination;
                    long needed = memory.Position + Length;
                    if (needed > memory.Capacity && needed <= int.MaxValue) memory.Capacity = (int)needed;
                }
                return true;
            }
        }

        /// <summary>Returns the array of the package a field holds, or null when it holds none.</summary>
        private static byte[]? ReadPackage(ref ExcelFinishedPackage? field) {
            ExcelFinishedPackage? package = Volatile.Read(ref field);
            while (package != null) {
                if (package.TryGetBytes() is { } bytes) return bytes;
                // Another save replaced and released the package in between; its own is in the field by then.
                ExcelFinishedPackage? current = Volatile.Read(ref field);
                if (ReferenceEquals(current, package)) return null;
                package = current;
            }
            return null;
        }

        /// <summary>Returns the package a field holds for writing it; the caller ends the hold.</summary>
        private static ExcelFinishedPackage? HoldPackage(ref ExcelFinishedPackage? field) {
            ExcelFinishedPackage? package = Volatile.Read(ref field);
            while (package != null && !package.TryHold()) {
                ExcelFinishedPackage? current = Volatile.Read(ref field);
                if (ReferenceEquals(current, package)) return null;
                package = current;
            }
            return package;
        }
    }
}
