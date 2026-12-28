using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email;

internal static partial class MimeWriter {
    /// <summary>Text that contains the start of a generated boundary is encoded, so it cannot end the part it is in.</summary>
    private const string BoundaryPrefix = "=_OfficeIMO_";
    private const int MaximumQuotedPrintableLine = 73;

    private enum MimeTextEncoding { SevenBit, QuotedPrintable, Base64 }

    /// <summary>
    /// Writes the transfer encoding and the content of a text part. Text that mail carries unchanged stays readable. Any
    /// other is written in the shorter of the two encodings. Each of them gives back exactly the same bytes.
    /// </summary>
    private static void WriteTextPayload(Stream output, byte[] data, EmailSaveOptions options, bool endsOutput, Action writeIdentity) {
        MimeTextEncoding encoding = SelectTextEncoding(data, options, endsOutput);
        WriteLine(output, "Content-Transfer-Encoding: " + (encoding == MimeTextEncoding.SevenBit ? "7bit"
            : encoding == MimeTextEncoding.QuotedPrintable ? "quoted-printable" : "base64"));
        writeIdentity();
        WriteLine(output, string.Empty);
        if (encoding == MimeTextEncoding.Base64) {
            WriteBase64(output, data, options.Base64LineLength);
        } else if (encoding == MimeTextEncoding.QuotedPrintable) {
            WriteQuotedPrintable(output, data, endsOutput);
        } else {
            output.Write(data, 0, data.Length);
            // This line end belongs to the boundary that follows, not to the text.
            if (!endsOutput) WriteLine(output, string.Empty);
        }
    }

    private static MimeTextEncoding SelectTextEncoding(byte[] data, EmailSaveOptions options, bool endsOutput) {
        if (data.Length == 0) return MimeTextEncoding.SevenBit;
        // A message that ends without a line end would get one in transport or in a mailbox.
        bool sevenBit = !endsOutput || data[data.Length - 1] == '\n';
        long quotedPrintable = 0;
        int lineStart = 0, quotesEnd = 0;
        for (int index = 0; index < data.Length; index++) {
            byte value = data[index];
            if (EndsLine(data, index)) {
                if (options.EncodesLineEnds) return MimeTextEncoding.Base64;
                sevenBit &= index - lineStart <= MaximumLineLength && (index == lineStart || !IsBlank((char)data[index - 1]));
                quotedPrintable += 2;
                lineStart = ++index + 1;
                continue;
            }
            bool isPlain = value is >= 32 and < 127 or (byte)'\t';
            // Mailbox files change such a line, and a boundary would end the part.
            sevenBit &= isPlain && !(index == lineStart && (StartsFromLine(data, index, ref quotesEnd) || StartsWith(data, index, "--" + BoundaryPrefix)));
            quotedPrintable += isPlain && value != '=' ? 1 : 3;
        }
        int lastLine = data.Length - lineStart;
        sevenBit &= lastLine <= MaximumLineLength && (lastLine == 0 || !IsBlank((char)data[data.Length - 1]));
        if (sevenBit) return MimeTextEncoding.SevenBit;
        quotedPrintable += quotedPrintable / MaximumQuotedPrintableLine * 3;
        long base64 = (data.LongLength + 2) / 3 * 4;
        base64 += base64 / options.Base64LineLength * 2;
        return quotedPrintable <= base64 ? MimeTextEncoding.QuotedPrintable : MimeTextEncoding.Base64;
    }

    private static bool EndsLine(byte[] data, int index) =>
        data[index] == '\r' && index + 1 < data.Length && data[index + 1] == '\n';

    /// <param name="data">Text to look at.</param>
    /// <param name="index">Start of the line.</param>
    /// <param name="quotesEnd">End of the last run of quotation marks, so that each is read once although a run can span many lines.</param>
    private static bool StartsFromLine(byte[] data, int index, ref int quotesEnd) {
        if (quotesEnd < index) quotesEnd = index;
        while (quotesEnd < data.Length && data[quotesEnd] == '>') quotesEnd++;
        return StartsWith(data, quotesEnd, "From ");
    }

    private static bool StartsWith(byte[] data, int index, string value) {
        if (data.Length - index < value.Length) return false;
        for (int offset = 0; offset < value.Length; offset++) {
            if (data[index + offset] != value[offset]) return false;
        }
        return true;
    }

    private static void WriteQuotedPrintable(Stream output, byte[] data, bool endsOutput = false) {
        int lineLength = 0, quotesEnd = 0;
        const string hex = "0123456789ABCDEF";
        var token = new byte[3];
        for (int index = 0; index < data.Length; index++) {
            byte value = data[index];
            if (EndsLine(data, index)) {
                WriteLine(output, string.Empty);
                lineLength = 0;
                index++;
                continue;
            }
            // White space at the end of a line can be lost in transport.
            bool isPlain = value >= 33 && value <= 126 && value != '=' ||
                IsBlank((char)value) && index + 1 < data.Length && !EndsLine(data, index + 1);
            if (lineLength + (isPlain ? 1 : 3) > MaximumQuotedPrintableLine) {
                WriteLine(output, "=");
                lineLength = 0;
            }
            // Mailbox files change a line that starts like their separator.
            if (lineLength == 0 && (value == 'F' || value == '>') && StartsFromLine(data, index, ref quotesEnd)) isPlain = false;
            token[0] = isPlain ? value : (byte)'=';
            token[1] = (byte)hex[value >> 4];
            token[2] = (byte)hex[value & 15];
            int tokenLength = isPlain ? 1 : 3;
            output.Write(token, 0, tokenLength);
            lineLength += tokenLength;
        }
        // The last line end belongs to the boundary that follows. At the end of the output a soft one is no content.
        if (!endsOutput) WriteLine(output, string.Empty);
        else if (lineLength > 0) WriteLine(output, "=");
    }

    private static byte[] ReadBoundedBytes(Stream input, long maximumInputBytes) {
        using (var buffer = new MemoryStream()) {
            var chunk = new byte[81920];
            long total = 0;
            while (true) {
                int read = input.Read(chunk, 0, chunk.Length);
                if (read == 0) break;
                total = checked(total + read);
                if (total > maximumInputBytes) {
                    throw EmailLimit.Exceeded(nameof(EmailSaveOptions.MaxOutputBytes), total, maximumInputBytes);
                }
                buffer.Write(chunk, 0, read);
            }
            return buffer.ToArray();
        }
    }

    private static void WriteBase64(Stream output, byte[] data, int lineLength) {
        if (data.Length == 0) {
            WriteLine(output, string.Empty);
            return;
        }
        const int maximumBufferedInputBytes = 1024 * 1024;
        if (data.Length <= maximumBufferedInputBytes) {
            int characters = checked((data.Length + 2) / 3 * 4);
            int lines = checked((characters + lineLength - 1) / lineLength);
            int length = checked(characters + lines * 2);
#if NET8_0_OR_GREATER
            byte[] encoded = System.Buffers.ArrayPool<byte>.Shared.Rent(length);
#else
            byte[] encoded = new byte[length];
#endif
            try {
                OfficeBase64.EncodeToUtf8(data, 0, data.Length, encoded, 0);
                // Move backwards so the complete runtime SIMD encode can share storage with line folding.
                int sourceEnd = characters;
                int targetEnd = length;
                int take = characters - (lines - 1) * lineLength;
                while (sourceEnd > 0) {
                    encoded[--targetEnd] = (byte)'\n';
                    encoded[--targetEnd] = (byte)'\r';
                    sourceEnd -= take;
                    targetEnd -= take;
#if NET8_0_OR_GREATER
                    encoded.AsSpan(sourceEnd, take).CopyTo(encoded.AsSpan(targetEnd, take));
#else
                    Buffer.BlockCopy(encoded, sourceEnd, encoded, targetEnd, take);
#endif
                    take = lineLength;
                }
                output.Write(encoded, 0, length);
            } finally {
#if NET8_0_OR_GREATER
                System.Buffers.ArrayPool<byte>.Shared.Return(encoded);
#endif
            }
            return;
        }
        using (var input = new MemoryStream(data, writable: false)) {
            WriteBase64(output, input, lineLength, data.LongLength);
        }
    }

    internal static void WriteBase64(Stream output, Stream input, int lineLength, long maximumInputBytes,
        CancellationToken cancellationToken = default) {
        int bytesPerLine = checked(lineLength / 4 * 3);
        var buffer = new byte[bytesPerLine];
        var encodedLine = new byte[checked(lineLength + 2)];
        long total = 0;
        bool wrote = false;
        while (true) {
            cancellationToken.ThrowIfCancellationRequested();
            int count = 0;
            while (count < buffer.Length) {
                int read = input.Read(buffer, count, buffer.Length - count);
                if (read == 0) break;
                count += read;
                total = checked(total + read);
                if (total > maximumInputBytes) {
                    throw EmailLimit.Exceeded(nameof(EmailSaveOptions.MaxOutputBytes),
                        total, maximumInputBytes);
                }
            }
            if (count == 0) break;
            int characterCount = OfficeBase64.EncodeToUtf8(buffer, 0, count, encodedLine, 0);
            encodedLine[characterCount] = (byte)'\r';
            encodedLine[characterCount + 1] = (byte)'\n';
            output.Write(encodedLine, 0, characterCount + 2);
            wrote = true;
            if (count < buffer.Length) break;
        }
        if (!wrote) {
            WriteLine(output, string.Empty);
        }
    }

}
