using System.Text;

namespace OfficeIMO.Core.Internal {
    /// <summary>Decodes bounded text artifacts while preserving caller-owned stream state.</summary>
    internal static class OfficeTextReader {
        private const int BufferSize = 4096;

        /// <summary>Reads from the beginning, detects Unicode BOMs when no encoding is supplied, and limits decoded UTF-16 characters.</summary>
        public static string ReadAllText(Stream source, int? maximumCharacters, Encoding? encoding = null, CancellationToken cancellationToken = default) {
            Validate(source, maximumCharacters);
            cancellationToken.ThrowIfCancellationRequested();
            long position = source.CanSeek ? source.Position : 0;
            try {
                if (source.CanSeek) source.Seek(0, SeekOrigin.Begin);
                using var reader = new StreamReader(new OfficeCancellationReadStream(source, cancellationToken), encoding ?? new UTF8Encoding(false), encoding == null, BufferSize, false);
                var output = new StringBuilder();
                var buffer = new char[BufferSize];
                while (true) {
                    cancellationToken.ThrowIfCancellationRequested();
                    int read = reader.Read(buffer, 0, NextReadLength(output.Length, maximumCharacters));
                    cancellationToken.ThrowIfCancellationRequested();
                    if (read == 0) return output.ToString();
                    Append(output, buffer, read, maximumCharacters);
                }
            } finally {
                if (source.CanSeek) source.Seek(position, SeekOrigin.Begin);
            }
        }

        /// <summary>Asynchronously decodes bounded text without closing or repositioning the caller's stream permanently.</summary>
        public static async Task<string> ReadAllTextAsync(Stream source, int? maximumCharacters, Encoding? encoding = null, CancellationToken cancellationToken = default) {
            Validate(source, maximumCharacters);
            cancellationToken.ThrowIfCancellationRequested();
            long position = source.CanSeek ? source.Position : 0;
            try {
                if (source.CanSeek) source.Seek(0, SeekOrigin.Begin);
                using var reader = new StreamReader(new OfficeCancellationReadStream(source, cancellationToken), encoding ?? new UTF8Encoding(false), encoding == null, BufferSize, false);
                var output = new StringBuilder();
                var buffer = new char[BufferSize];
                while (true) {
                    cancellationToken.ThrowIfCancellationRequested();
                    int count = NextReadLength(output.Length, maximumCharacters);
#if NET6_0_OR_GREATER
                    int read = await reader.ReadAsync(buffer.AsMemory(0, count), cancellationToken).ConfigureAwait(false);
#else
                    int read = await reader.ReadAsync(buffer, 0, count).ConfigureAwait(false);
#endif
                    cancellationToken.ThrowIfCancellationRequested();
                    if (read == 0) return output.ToString();
                    Append(output, buffer, read, maximumCharacters);
                }
            } finally {
                if (source.CanSeek) source.Seek(position, SeekOrigin.Begin);
            }
        }

        private static int NextReadLength(int length, int? maximum) =>
            maximum.HasValue ? (int)Math.Min(BufferSize, (long)maximum.Value - length + 1) : BufferSize;

        private static void Append(StringBuilder output, char[] buffer, int count, int? maximum) {
            if (maximum.HasValue && (long)output.Length + count > maximum.Value) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.Office, "MaxInputCharacters", maximum.Value, message: "Text input exceeds the configured " + maximum.Value + " character limit.");
            }
            output.Append(buffer, 0, count);
        }

        private static void Validate(Stream source, int? maximum) {
            ArgumentNullException.ThrowIfNull(source);
            if (!source.CanRead) throw new ArgumentException("The source stream must be readable.", nameof(source));
            if (maximum.HasValue && maximum.Value < 0) throw new ArgumentOutOfRangeException(nameof(maximum));
        }
    }
}
