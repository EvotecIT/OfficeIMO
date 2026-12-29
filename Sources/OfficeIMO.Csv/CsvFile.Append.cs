using OfficeIMO.Core.Internal;
using System.Text;

namespace OfficeIMO.Csv;

internal static partial class CsvFile
{
    // Inspect only the final encoded character, retaining the same file handle for
    // writing so a competing writer cannot change the boundary after inspection.
    internal static bool NeedsAppendRecordSeparator(Stream stream, Encoding encoding, out bool hasRecords)
    {
        long length = stream.Length;
        byte[] preamble = encoding.GetPreamble();
        hasRecords = false;
        if (length == 0) return false;
        byte[] carriageReturn = encoding.GetBytes("\r");
        byte[] lineFeed = encoding.GetBytes("\n");
        int tailLength = (int)Math.Min(length, Math.Max(preamble.Length, Math.Max(carriageReturn.Length, lineFeed.Length)));
        byte[] tail = new byte[tailLength];
        stream.Position = length - tailLength;
        int read = 0;
        while (read < tail.Length)
        {
            int count = stream.Read(tail, read, tail.Length - read);
            if (count == 0) throw new EndOfStreamException("CSV append boundary could not be read.");
            read += count;
        }
        stream.Position = length;
        if (length == preamble.Length && EndsWith(tail, preamble)) return false;
        hasRecords = true;
        return !EndsWith(tail, carriageReturn) && !EndsWith(tail, lineFeed);
    }

    // The output limit wraps the destination without forwarding its position, so the preamble rule StreamWriter applies to a
    // seekable stream (write it only at offset zero) is decided here, against the destination itself.
    internal static Encoding EncodingAt(Stream destination, Encoding encoding)
    {
        if (!destination.CanSeek || destination.Position == 0 || encoding.GetPreamble().Length == 0) return encoding;
        Encoding withoutPreamble = encoding switch
        {
            _ when IsExactly<UTF8Encoding>(encoding, Encoding.UTF8) => new UTF8Encoding(encoderShouldEmitUTF8Identifier: false),
            UnicodeEncoding when encoding.GetType() == typeof(UnicodeEncoding) => new UnicodeEncoding(bigEndian: encoding.CodePage == 1201, byteOrderMark: false),
            UTF32Encoding when encoding.GetType() == typeof(UTF32Encoding) => new UTF32Encoding(bigEndian: encoding.CodePage == 12001, byteOrderMark: false),
            _ => null!
        };
        if (withoutPreamble is null) return new NoPreambleEncoding(encoding);
        withoutPreamble = (Encoding)withoutPreamble.Clone();
        withoutPreamble.EncoderFallback = encoding.EncoderFallback;
        withoutPreamble.DecoderFallback = encoding.DecoderFallback;
        return withoutPreamble;
    }

    // Encoding.UTF8 is an internal subclass of UTF8Encoding on current .NET; a caller's own subclass may convert differently.
    internal static bool IsExactly<T>(Encoding encoding, Encoding shared) where T : Encoding =>
        encoding.GetType() == typeof(T) || encoding.GetType() == shared.GetType();

    // Any other encoding keeps its conversions and only drops the preamble.
    private sealed class NoPreambleEncoding : Encoding
    {
        private readonly Encoding _inner;
        internal NoPreambleEncoding(Encoding inner) : base(inner.CodePage, inner.EncoderFallback, inner.DecoderFallback) => _inner = inner;
        public override byte[] GetPreamble() => Array.Empty<byte>();
#if NET8_0_OR_GREATER
        public override ReadOnlySpan<byte> Preamble => default;
#endif
        public override string WebName => _inner.WebName;
        public override int GetByteCount(char[] chars, int index, int count) => _inner.GetByteCount(chars, index, count);
        public override int GetBytes(char[] chars, int charIndex, int charCount, byte[] bytes, int byteIndex) =>
            _inner.GetBytes(chars, charIndex, charCount, bytes, byteIndex);
        public override int GetCharCount(byte[] bytes, int index, int count) => _inner.GetCharCount(bytes, index, count);
        public override int GetChars(byte[] bytes, int byteIndex, int byteCount, char[] chars, int charIndex) =>
            _inner.GetChars(bytes, byteIndex, byteCount, chars, charIndex);
        public override int GetMaxByteCount(int charCount) => _inner.GetMaxByteCount(charCount);
        public override int GetMaxCharCount(int byteCount) => _inner.GetMaxCharCount(byteCount);
        public override Encoder GetEncoder() => _inner.GetEncoder();
        public override Decoder GetDecoder() => _inner.GetDecoder();
    }

    private static bool EndsWith(byte[] bytes, byte[] suffix)
    {
        if (suffix.Length == 0 || bytes.Length < suffix.Length) return false;
        int offset = bytes.Length - suffix.Length;
        for (int index = 0; index < suffix.Length; index++)
        {
            if (bytes[offset + index] != suffix[index]) return false;
        }
        return true;
    }

    internal static TextWriter CreateAppendTextWriter(string path, CsvSaveOptions options, int bufferSize, bool omitRepeatedHeader = false)
    {
        if (ResolveCompression(options.CompressionType, path) != CsvCompressionType.None)
            throw new NotSupportedException("Appending to compressed CSV files is not supported.");
        Encoding encoding = OutputEncoding(options);
        var stream = new FileStream(path, options.RefusesExistingFile ? FileMode.CreateNew : FileMode.OpenOrCreate,
            FileAccess.ReadWrite, FileShare.Read, bufferSize, FileOptions.SequentialScan);
        try
        {
            bool needsSeparator = NeedsAppendRecordSeparator(stream, encoding, out bool hasRecords);
            if (omitRepeatedHeader && hasRecords) options.IncludeHeaderRow = false;
            var writer = new StreamWriter(new OfficeLimitedWriteStream(stream, options.MaxOutputBytes, leaveOpen: false),
                EncodingAt(stream, encoding), bufferSize);
            return needsSeparator ? new AppendBoundaryWriter(writer, options.NewLine) : writer;
        }
        catch
        {
            stream.Dispose();
            throw;
        }
    }

    private sealed class AppendBoundaryWriter : TextWriter
    {
        private readonly TextWriter _inner;
        private string? _separator;

        internal AppendBoundaryWriter(TextWriter inner, string separator)
        {
            _inner = inner;
            _separator = separator;
        }

        public override Encoding Encoding => _inner.Encoding;

        private void BeginWrite()
        {
            if (_separator is null) return;
            _inner.Write(_separator);
            _separator = null;
        }

        public override void Write(char value) { BeginWrite(); _inner.Write(value); }
        public override void Write(string? value)
        {
            if (string.IsNullOrEmpty(value)) return;
            BeginWrite();
            _inner.Write(value);
        }
        public override void Write(char[] buffer, int index, int count)
        {
            if (count == 0) return;
            BeginWrite();
            _inner.Write(buffer, index, count);
        }
#if NET8_0_OR_GREATER
        public override void Write(ReadOnlySpan<char> buffer)
        {
            if (buffer.IsEmpty) return;
            BeginWrite();
            _inner.Write(buffer);
        }
#endif
        public override void Flush() => _inner.Flush();
        protected override void Dispose(bool disposing)
        {
            if (disposing) _inner.Dispose();
            base.Dispose(disposing);
        }
    }
}
