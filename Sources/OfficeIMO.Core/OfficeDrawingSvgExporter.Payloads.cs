using System.Buffers.Text;
using System.Globalization;
using System.Text;

namespace OfficeIMO.Drawing;

internal static partial class OfficeDrawingSvgExporter {
    /// <summary>
    /// The pictures of one SVG. The markup names a large one by a token while it is built, and its Base64 text is written
    /// once, into the finished output, so the markup never holds or copies it.
    /// </summary>
    private sealed class SvgPayloads {
        // A token is shorter than the text it stands for, so markup with tokens never exceeds a limit that the output keeps.
        private const int MinimumDeferredBytes = 1024;
        // Unique to this export, so no text of a document can be taken for a token. The output never contains it.
        private readonly string _mark = Guid.NewGuid().ToString("N");
        private readonly List<byte[]> _payloads = new();
        // What the pictures add to the markup, which already holds their tokens.
        private long _characters;

        /// <summary>The characters that are left for <paramref name="builder"/>, with the pictures it only names.</summary>
        internal long GetRemainingCharacters(StringBuilder builder) => (long)builder.MaxCapacity - builder.Length - _characters;

        /// <summary>Returns the data URI to write into the markup.</summary>
        internal string CreateDataUri(StringBuilder builder, string contentType, byte[] bytes, CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            string prefix = "data:" + contentType + ";base64,";
            if (prefix.Length + GetBase64Length(bytes) > GetRemainingCharacters(builder))
                throw new ArgumentOutOfRangeException(nameof(bytes), "The encoded SVG exceeds its configured character ceiling.");
            return prefix + Defer(bytes);
        }

        private string Defer(byte[] bytes) {
            if (bytes.Length < MinimumDeferredBytes) return Convert.ToBase64String(bytes);
            _payloads.Add(bytes);
            _characters += GetBase64Length(bytes) - TokenLength;
            return _mark + (_payloads.Count - 1).ToString("D10", CultureInfo.InvariantCulture);
        }

        private static long GetBase64Length(byte[] bytes) => (bytes.LongLength + 2L) / 3L * 4L;

        private int TokenLength => _mark.Length + 10;

        /// <summary>Puts the pictures into finished markup.</summary>
        internal string Complete(string markup, CancellationToken cancellationToken) {
            if (_payloads.Count == 0) return markup;
            var parts = Locate(from => markup.IndexOf(_mark, from, StringComparison.Ordinal), at => markup[at], markup.Length, out long length);
            var builder = new StringBuilder(checked((int)length));
            int written = 0;
            foreach ((int offset, byte[] payload) in parts) {
                builder.Append(markup, written, offset - written);
                OfficeSvgImageRenderer.AppendBase64(builder, payload, cancellationToken);
                written = offset + TokenLength;
            }
            return builder.Append(markup, written, markup.Length - written).ToString();
        }

        /// <summary>Puts the pictures into finished UTF-8 markup.</summary>
        internal byte[] Complete(byte[] markup, long maximumBytes, CancellationToken cancellationToken) {
            if (_payloads.Count == 0) return markup;
            byte[] mark = Encoding.ASCII.GetBytes(_mark);
            var parts = Locate(from => {
                int found = markup.AsSpan(from).IndexOf(mark);
                return found < 0 ? -1 : from + found;
            }, at => (char)markup[at], markup.Length, out long length);
            if (length > maximumBytes) throw OfficeImageBatchLimit.Exceeded(nameof(OfficeImageExportOptions.MaxOutputBytes), length, maximumBytes);
            var output = new byte[checked((int)length)];
            int read = 0, position = 0;
            foreach ((int offset, byte[] payload) in parts) {
                markup.AsSpan(read, offset - read).CopyTo(output.AsSpan(position));
                position += offset - read;
                read = offset + TokenLength;
                const int ChunkBytes = 48 * 1024;
                for (int start = 0; start < payload.Length; start += ChunkBytes) {
                    cancellationToken.ThrowIfCancellationRequested();
                    Base64.EncodeToUtf8(payload.AsSpan(start, Math.Min(ChunkBytes, payload.Length - start)), output.AsSpan(position), out _, out int encoded);
                    position += encoded;
                }
            }
            markup.AsSpan(read).CopyTo(output.AsSpan(position));
            return output;
        }

        private List<(int Offset, byte[] Payload)> Locate(Func<int, int> find, Func<int, char> read, int markupLength, out long length) {
            var parts = new List<(int, byte[])>(_payloads.Count);
            length = markupLength;
            for (int offset = find(0); offset >= 0; offset = find(offset + TokenLength)) {
                int index = 0;
                for (int digit = offset + _mark.Length; digit < offset + TokenLength; digit++) index = index * 10 + (read(digit) - '0');
                parts.Add((offset, _payloads[index]));
                length += GetBase64Length(_payloads[index]) - TokenLength;
            }
            return parts;
        }
    }
}
