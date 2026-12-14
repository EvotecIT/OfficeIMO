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
            CopyBytes(destination, new ArraySegment<byte>(bytes), cancellationToken);
        }

        internal static void CopyBytes(Stream destination, ArraySegment<byte> bytes, CancellationToken cancellationToken) {
            if (!cancellationToken.CanBeCanceled) {
                destination.Write(bytes.Array!, bytes.Offset, bytes.Count);
                return;
            }

            for (int written = 0; written < bytes.Count;) {
                cancellationToken.ThrowIfCancellationRequested();
                int count = Math.Min(BoundedCopySize, bytes.Count - written);
                destination.Write(bytes.Array!, bytes.Offset + written, count);
                cancellationToken.ThrowIfCancellationRequested();
                written += count;
            }
        }

        /// <summary>
        /// Writes a complete artifact without closing the destination, by the rule of this class. Seekable streams are truncated before
        /// byte emission, so a destination that rejects resizing fails before its existing bytes are overwritten, and rewound after success;
        /// non-seekable streams are written at their current position.
        /// </summary>
        public static void WriteAllBytes(Stream destination, byte[] bytes, CancellationToken cancellationToken = default) {
            ArgumentNullException.ThrowIfNull(bytes);
            WriteAllBytes(destination, new ArraySegment<byte>(bytes), cancellationToken);
        }

        /// <summary>Writes a complete artifact from an existing buffer segment without copying it.</summary>
        public static void WriteAllBytes(Stream destination, ArraySegment<byte> bytes, CancellationToken cancellationToken = default) {
            ArgumentNullException.ThrowIfNull(destination);
            byte[]? buffer = bytes.Array;
            if (buffer == null) throw new ArgumentException("The buffer segment must contain an array.", nameof(bytes));
            EnsureWritable(destination);
            cancellationToken.ThrowIfCancellationRequested();
            CancellationToken writing = WhileWriting(destination, cancellationToken);
            PrepareDestination(destination, bytes.Count);
            CopyBytes(destination, bytes, writing);
            destination.Flush();
            writing.ThrowIfCancellationRequested();
            RewindDestination(destination);
        }

        /// <summary>Writes a finished artifact from its current source position and leaves both streams open.
        /// A seekable destination must accept truncation before the first byte is written.</summary>
        internal static void WriteAll(Stream destination, Stream source, CancellationToken cancellationToken = default) {
            ArgumentNullException.ThrowIfNull(destination);
            EnsureWritable(destination);
            cancellationToken.ThrowIfCancellationRequested();
            CancellationToken writing = WhileWriting(destination, cancellationToken);
            PrepareDestination(destination, RemainingLength(source));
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
            PrepareDestination(destination, RemainingLength(source));
            await source.CopyToAsync(destination, BoundedCopySize, writing).ConfigureAwait(false);
            await destination.FlushAsync(writing).ConfigureAwait(false);
            RewindDestination(destination);
        }

        /// <summary>
        /// Writes a complete artifact without closing the destination. A seekable stream holds only the new artifact and is
        /// rewound afterwards. When the producer fails or is canceled, such a stream keeps its old content, or is empty again.
        /// </summary>
        public static void Write(Stream destination, Action<Stream> writer, CancellationToken cancellationToken = default) {
            ArgumentNullException.ThrowIfNull(destination);
            ArgumentNullException.ThrowIfNull(writer);
            EnsureWritable(destination);
            cancellationToken.ThrowIfCancellationRequested();
            using (Stream? staged = Stage(destination)) {
                if (staged != null) {
                    writer(staged);
                    cancellationToken.ThrowIfCancellationRequested();
                    CompleteStage(staged);
                    WriteAll(destination, staged, CancellationToken.None);
                    return;
                }
            }
            if (destination.CanSeek) destination.Position = 0;
            try {
                if (destination.CanSeek || !cancellationToken.CanBeCanceled) writer(destination);
                else {
                    using var stoppable = new OfficeLimitedWriteStream(destination, long.MaxValue, leaveOpen: true, cancellationToken: cancellationToken);
                    writer(stoppable);
                }
                CompleteDirectWrite(destination);
                destination.Flush();
                RewindDestination(destination);
            } catch {
                EmptyAfterFailedDirectWrite(destination);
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
            PrepareDestination(destination, bytes.Length);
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
        /// Writes a complete artifact and asynchronously flushes it without closing the destination, by the rule of
        /// <see cref="Write"/>. The producer runs synchronously so format writers can preserve ordered offset accounting.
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
            using (Stream? staged = Stage(destination)) {
                if (staged != null) {
                    writer(staged);
                    if (!commitIsNonCancellable) cancellationToken.ThrowIfCancellationRequested();
                    CompleteStage(staged);
                    await WriteAllAsync(destination, staged, CancellationToken.None).ConfigureAwait(false);
                    return;
                }
            }
            if (destination.CanSeek) destination.Position = 0;
            try {
                if (destination.CanSeek || commitIsNonCancellable || !cancellationToken.CanBeCanceled) writer(destination);
                else {
                    using var stoppable = new OfficeLimitedWriteStream(destination, long.MaxValue, leaveOpen: true, cancellationToken: cancellationToken);
                    writer(stoppable);
                }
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
                EmptyAfterFailedDirectWrite(destination);
                throw;
            }
        }

        /// <summary>
        /// Produces a complete artifact with asynchronous I/O without closing the destination, by the rule of <see cref="Write"/>.
        /// </summary>
        public static async Task WriteAsync(
            Stream destination,
            Func<Stream, CancellationToken, Task> writer,
            CancellationToken cancellationToken = default) {
            ArgumentNullException.ThrowIfNull(destination);
            ArgumentNullException.ThrowIfNull(writer);
            EnsureWritable(destination);
            cancellationToken.ThrowIfCancellationRequested();
            using (Stream? staged = Stage(destination)) {
                if (staged != null) {
                    await writer(staged, cancellationToken).ConfigureAwait(false);
                    cancellationToken.ThrowIfCancellationRequested();
                    CompleteStage(staged);
                    await WriteAllAsync(destination, staged, CancellationToken.None).ConfigureAwait(false);
                    return;
                }
            }
            if (destination.CanSeek) destination.Position = 0;
            try {
                await writer(destination, cancellationToken).ConfigureAwait(false);
                cancellationToken.ThrowIfCancellationRequested();
                CompleteDirectWrite(destination);
                await destination.FlushAsync(cancellationToken).ConfigureAwait(false);
                RewindDestination(destination);
            } catch {
                EmptyAfterFailedDirectWrite(destination);
                throw;
            }
        }

        /// <summary>
        /// Opens the place where output for a seekable stream with old content is built, so a canceled or failed producer leaves that
        /// content alone; null when the stream can be written directly.
        /// </summary>
        private static Stream? Stage(Stream destination) {
            if (!destination.CanSeek || destination.Length == 0) return null;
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

        // Sizing the stream to the new length first means a stream that can't hold it, such as a MemoryStream over a
        // fixed array, refuses before any old byte is lost. The new bytes then overwrite the whole content.
        private static void PrepareDestination(Stream destination, long? length = null) {
            if (!destination.CanSeek) return;
            destination.SetLength(length ?? 0);
            destination.Position = 0;
        }

        private static long? RemainingLength(Stream source) =>
            source.CanSeek ? Math.Max(0, source.Length - source.Position) : null;

        private static void CompleteDirectWrite(Stream destination) {
            if (!destination.CanSeek) return;
            destination.SetLength(destination.Position);
        }

        // A seekable stream is written directly only when it was empty, so emptying it undoes the write.
        private static void EmptyAfterFailedDirectWrite(Stream destination) => PrepareDestination(destination);

        private static void RewindDestination(Stream destination) {
            if (destination.CanSeek) destination.Position = 0;
        }
    }
}
