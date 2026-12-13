namespace OfficeIMO.Core.Internal {
    /// <summary>
    /// Writes complete Office artifacts to caller-owned streams using one consistent overwrite contract.
    /// Canceling before a seekable stream changes leaves its old content untouched. From then on the write always finishes, because the
    /// old content can't be brought back. A stream that can't seek, such as a network response, stops after the current write instead.
    /// </summary>
    [System.ComponentModel.EditorBrowsable(System.ComponentModel.EditorBrowsableState.Never)]
    internal static class OfficeStreamWriter {
        private const int BoundedCopySize = 81920;

        /// <summary>
        /// Returns whether a stream can safely act as a document's associated destination. Associated destinations
        /// must support replacing the complete artifact on every parameterless save, not merely appending bytes at
        /// the stream's current position.
        /// </summary>
        public static bool CanReplaceContents(Stream destination) =>
            destination != null && destination.CanWrite && destination.CanSeek;

        /// <summary>Returns the token to use while finished content is written: none for a seekable stream, whose old content is already gone.</summary>
        internal static CancellationToken WhileWriting(Stream destination, CancellationToken cancellationToken) =>
            destination.CanSeek ? CancellationToken.None : cancellationToken;

        /// <summary>
        /// Copies an existing buffer to the destination's current position without seeking, truncating, flushing,
        /// or closing it. Cancellable copies check the token before and after each bounded write, including the
        /// final write. Cancellation may leave an emitted prefix; the caller owns publication and rollback.
        /// </summary>
        internal static void CopyBytes(Stream destination, byte[] bytes, CancellationToken cancellationToken) {
            ArgumentNullException.ThrowIfNull(destination);
            ArgumentNullException.ThrowIfNull(bytes);
            EnsureWritable(destination);
            cancellationToken.ThrowIfCancellationRequested();
            if (!cancellationToken.CanBeCanceled) {
                destination.Write(bytes, 0, bytes.Length);
                return;
            }

            for (int offset = 0; offset < bytes.Length;) {
                cancellationToken.ThrowIfCancellationRequested();
                int count = Math.Min(BoundedCopySize, bytes.Length - offset);
                destination.Write(bytes, offset, count);
                cancellationToken.ThrowIfCancellationRequested();
                offset += count;
            }
        }

        /// <summary>
        /// Writes a complete artifact without closing the destination. Seekable streams are truncated before
        /// writing and rewound after a successful write; non-seekable streams are written at their current position.
        /// </summary>
        public static void WriteAllBytes(Stream destination, byte[] bytes) {
            ArgumentNullException.ThrowIfNull(destination);
            ArgumentNullException.ThrowIfNull(bytes);
            WriteBuffer(destination, bytes, 0, bytes.Length);
        }

        /// <summary>Writes a complete artifact with cancellation, by the rule of this class.</summary>
        internal static void WriteAllBytesWithCancellation(Stream destination, byte[] bytes, CancellationToken cancellationToken) {
            ArgumentNullException.ThrowIfNull(destination);
            cancellationToken.ThrowIfCancellationRequested();
            if (!WhileWriting(destination, cancellationToken).CanBeCanceled) {
                WriteAllBytes(destination, bytes);
                return;
            }
            CopyBytes(destination, bytes, cancellationToken);
            destination.Flush();
            cancellationToken.ThrowIfCancellationRequested();
        }

        /// <summary>
        /// Writes a complete artifact from an existing buffer segment without copying it or closing the destination.
        /// Seekable streams are truncated before byte emission and rewound after success, so a destination that
        /// rejects resizing fails before its existing bytes are overwritten.
        /// </summary>
        public static void WriteAllBytes(Stream destination, ArraySegment<byte> bytes) {
            ArgumentNullException.ThrowIfNull(destination);
            byte[]? buffer = bytes.Array;
            if (buffer == null) throw new ArgumentException("The buffer segment must contain an array.", nameof(bytes));
            WriteBuffer(destination, buffer, bytes.Offset, bytes.Count);
        }

        private static void WriteBuffer(Stream destination, byte[] buffer, int offset, int count) {
            EnsureWritable(destination);
            PrepareDestination(destination);
            destination.Write(buffer, offset, count);
            destination.Flush();
            RewindDestination(destination);
        }

        /// <summary>Writes a finished artifact from its current source position and leaves both streams open.
        /// A seekable destination must accept truncation before the first byte is written.</summary>
        internal static void WriteAll(Stream destination, Stream source, CancellationToken cancellationToken = default) {
            ArgumentNullException.ThrowIfNull(destination);
            EnsureWritable(destination);
            cancellationToken.ThrowIfCancellationRequested();
            CancellationToken writing = WhileWriting(destination, cancellationToken);
            PrepareDestination(destination);
            var buffer = new byte[BoundedCopySize];
            for (int read; (read = source.Read(buffer, 0, buffer.Length)) > 0;) {
                destination.Write(buffer, 0, read);
                writing.ThrowIfCancellationRequested();
            }
            destination.Flush();
            RewindDestination(destination);
        }

        /// <inheritdoc cref="WriteAll(Stream, Stream, CancellationToken)"/>
        internal static async Task WriteAllAsync(Stream destination, Stream source, CancellationToken cancellationToken) {
            ArgumentNullException.ThrowIfNull(destination);
            EnsureWritable(destination);
            cancellationToken.ThrowIfCancellationRequested();
            CancellationToken writing = WhileWriting(destination, cancellationToken);
            PrepareDestination(destination);
            await source.CopyToAsync(destination, BoundedCopySize, writing).ConfigureAwait(false);
            await destination.FlushAsync(writing).ConfigureAwait(false);
            RewindDestination(destination);
        }

        /// <summary>
        /// Writes a complete artifact directly without closing the destination. Seekable streams are positioned
        /// at the beginning before production, then truncated to the completed artifact and rewound only after the
        /// producer succeeds. This preserves existing contents when validation fails before output begins.
        /// A producer that can be canceled writes a seekable stream's content aside first.
        /// </summary>
        public static void Write(Stream destination, Action<Stream> writer, CancellationToken cancellationToken = default) {
            ArgumentNullException.ThrowIfNull(destination);
            ArgumentNullException.ThrowIfNull(writer);
            EnsureWritable(destination);
            cancellationToken.ThrowIfCancellationRequested();
            using (Stream? staged = Stage(destination, cancellationToken)) {
                if (staged != null) {
                    writer(staged);
                    cancellationToken.ThrowIfCancellationRequested();
                    CompleteStage(staged);
                    WriteAll(destination, staged, CancellationToken.None);
                    return;
                }
            }
            long originalPosition = PositionForDirectWrite(destination);
            try {
                writer(destination);
                CompleteDirectWrite(destination);
                destination.Flush();
                RewindDestination(destination);
            } catch {
                RestorePositionAfterFailedDirectWrite(destination, originalPosition);
                throw;
            }
        }

        /// <summary>
        /// Asynchronously writes a complete artifact without closing the destination. Seekable streams are
        /// truncated before writing and rewound after a successful write.
        /// </summary>
        public static Task WriteAllBytesAsync(
            Stream destination,
            byte[] bytes,
            CancellationToken cancellationToken = default) =>
            WriteAllBytesAsync(destination, bytes, cancellationToken, beforeWrite: null);

        /// <summary>Runs the optional action after validation and cancellation checks, just before mutating the destination.</summary>
        internal static async Task WriteAllBytesAsync(
            Stream destination,
            byte[] bytes,
            CancellationToken cancellationToken,
            Action? beforeWrite) {
            ArgumentNullException.ThrowIfNull(destination);
            ArgumentNullException.ThrowIfNull(bytes);
            EnsureWritable(destination);
            CancellationToken writing = WhileWriting(destination, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            beforeWrite?.Invoke();
            PrepareDestination(destination);
            // Bounded writes let a destination that ignores the token still stop between them.
            int chunkSize = writing.CanBeCanceled ? BoundedCopySize : Math.Max(1, bytes.Length);
            for (int offset = 0; offset < bytes.Length; offset += chunkSize) {
                writing.ThrowIfCancellationRequested();
                int count = Math.Min(chunkSize, bytes.Length - offset);
#if NET6_0_OR_GREATER
                await destination.WriteAsync(bytes.AsMemory(offset, count), writing).ConfigureAwait(false);
#else
                await destination.WriteAsync(bytes, offset, count, writing).ConfigureAwait(false);
#endif
            }
            writing.ThrowIfCancellationRequested();
            await destination.FlushAsync(writing).ConfigureAwait(false);
            RewindDestination(destination);
        }

        /// <summary>
        /// Writes a complete artifact directly and asynchronously flushes it without closing the destination.
        /// The producer runs synchronously so format writers can preserve ordered offset accounting. Seekable
        /// streams are truncated only after the producer succeeds.
        /// </summary>
        public static async Task WriteAsync(
            Stream destination,
            Action<Stream> writer,
            CancellationToken cancellationToken = default,
            bool commitIsNonCancellable = false) {
            ArgumentNullException.ThrowIfNull(destination);
            ArgumentNullException.ThrowIfNull(writer);
            EnsureWritable(destination);
            cancellationToken.ThrowIfCancellationRequested();
            using (Stream? staged = Stage(destination, cancellationToken)) {
                if (staged != null) {
                    writer(staged);
                    if (!commitIsNonCancellable) cancellationToken.ThrowIfCancellationRequested();
                    CompleteStage(staged);
                    await WriteAllAsync(destination, staged, CancellationToken.None).ConfigureAwait(false);
                    return;
                }
            }
            long originalPosition = PositionForDirectWrite(destination);
            try {
                writer(destination);
                if (commitIsNonCancellable) {
                    CompleteDirectWrite(destination);
                    destination.Flush();
                    RewindDestination(destination);
                    return;
                }
                cancellationToken.ThrowIfCancellationRequested();
                CompleteDirectWrite(destination);
                await destination.FlushAsync(cancellationToken).ConfigureAwait(false);
                RewindDestination(destination);
            } catch {
                RestorePositionAfterFailedDirectWrite(destination, originalPosition);
                throw;
            }
        }

        /// <summary>
        /// Produces a complete artifact with asynchronous I/O without closing the destination. Seekable streams are
        /// truncated to the completed artifact and rewound after the producer succeeds.
        /// </summary>
        public static async Task WriteAsync(
            Stream destination,
            Func<Stream, CancellationToken, Task> writer,
            CancellationToken cancellationToken = default) {
            ArgumentNullException.ThrowIfNull(destination);
            ArgumentNullException.ThrowIfNull(writer);
            EnsureWritable(destination);
            cancellationToken.ThrowIfCancellationRequested();
            using (Stream? staged = Stage(destination, cancellationToken)) {
                if (staged != null) {
                    await writer(staged, cancellationToken).ConfigureAwait(false);
                    cancellationToken.ThrowIfCancellationRequested();
                    CompleteStage(staged);
                    await WriteAllAsync(destination, staged, CancellationToken.None).ConfigureAwait(false);
                    return;
                }
            }
            long originalPosition = PositionForDirectWrite(destination);
            try {
                await writer(destination, cancellationToken).ConfigureAwait(false);
                cancellationToken.ThrowIfCancellationRequested();
                CompleteDirectWrite(destination);
                await destination.FlushAsync(cancellationToken).ConfigureAwait(false);
                RewindDestination(destination);
            } catch {
                RestorePositionAfterFailedDirectWrite(destination, originalPosition);
                throw;
            }
        }

        /// <summary>Opens the place where cancelable output for a seekable stream is built; null when the stream can be written directly.</summary>
        private static Stream? Stage(Stream destination, CancellationToken cancellationToken) {
            if (!destination.CanSeek || !cancellationToken.CanBeCanceled) return null;
            // Content for a memory stream fits in memory anyway, so it never needs a disk.
            return destination is MemoryStream ? new MemoryStream() : OfficeTemporaryFile.Create("officeimo-save-", ".tmp", FileOptions.SequentialScan, out _);
        }

        private static void CompleteStage(Stream staged) {
            staged.SetLength(staged.Position);
            staged.Position = 0;
        }

        private static void EnsureWritable(Stream destination) {
            if (!destination.CanWrite) {
                throw new ArgumentException("Destination stream must be writable.", nameof(destination));
            }
        }

        private static void PrepareDestination(Stream destination) {
            if (!destination.CanSeek) return;
            destination.Position = 0;
            destination.SetLength(0);
        }

        private static long PositionForDirectWrite(Stream destination) {
            if (!destination.CanSeek) return 0L;
            long originalPosition = destination.Position;
            destination.Position = 0;
            return originalPosition;
        }

        private static void CompleteDirectWrite(Stream destination) {
            if (!destination.CanSeek) return;
            destination.SetLength(destination.Position);
        }

        private static void RestorePositionAfterFailedDirectWrite(Stream destination, long originalPosition) {
            if (!destination.CanSeek) return;
            destination.Position = Math.Min(originalPosition, destination.Length);
        }

        private static void RewindDestination(Stream destination) {
            if (destination.CanSeek) destination.Position = 0;
        }
    }
}
