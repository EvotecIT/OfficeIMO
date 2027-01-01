namespace OfficeIMO.Reader;

/// <summary>Applies explicit decoding policy after detecting the Unicode BOM without buffering the document. Text without a BOM
/// that is not UTF-8 is read in the encoding that fits its first characters outside ASCII, when one clearly does.</summary>
internal sealed class ReaderTextDecoding {
    internal int InvalidSequences { get; private set; }

    /// <summary>Says which encoding was guessed, or null when the encoding was given, marked or UTF-8. It is known once the
    /// text before the first character outside ASCII was read.</summary>
    internal string? GuessWarning { get; private set; }

    internal TextReader Open(Stream stream, ReaderOptions options, CancellationToken cancellationToken) {
        bool guess = options.TextEncoding == null && !options.ThrowOnInvalidTextBytes;
        byte[] prefix = new byte[4];
        int count = 0;
        while (count < prefix.Length) {
            cancellationToken.ThrowIfCancellationRequested();
            int read = stream.Read(prefix, count, prefix.Length - count);
            if (read == 0) break;
            count += read;
        }
        Encoding encoding = options.TextEncoding ?? Encoding.UTF8;
        int skip = 0;
        if (count >= 4 && prefix[0] == 0 && prefix[1] == 0 && prefix[2] == 0xfe && prefix[3] == 0xff) {
            encoding = new UTF32Encoding(true, true); skip = 4;
        } else if (count >= 4 && prefix[0] == 0xff && prefix[1] == 0xfe && prefix[2] == 0 && prefix[3] == 0) {
            encoding = new UTF32Encoding(false, true); skip = 4;
        } else if (count >= 3 && prefix[0] == 0xef && prefix[1] == 0xbb && prefix[2] == 0xbf) {
            encoding = Encoding.UTF8; skip = 3;
        } else if (count >= 2 && prefix[0] == 0xfe && prefix[1] == 0xff) {
            encoding = Encoding.BigEndianUnicode; skip = 2;
        } else if (count >= 2 && prefix[0] == 0xff && prefix[1] == 0xfe) {
            encoding = Encoding.Unicode; skip = 2;
        }
        encoding = WithFallback(encoding, options);
        return new ReaderDecodedTextReader(new ReaderPrefixStream(stream, prefix, skip, count), encoding,
            guess && skip == 0 ? Resolve : null, cancellationToken);

        (Stream, Encoding) Resolve(Stream rest) {
            byte[] sample = new byte[ReaderTextEncodingGuess.ProbeBytes];
            int length = 0;
            for (int read = -1; read != 0 && length < sample.Length; length += read) {
                cancellationToken.ThrowIfCancellationRequested();
                read = rest.Read(sample, length, sample.Length - length);
            }
            Encoding? guessed = ReaderTextEncodingGuess.Guess(sample, length, complete: length < sample.Length);
            if (guessed != null) GuessWarning = ReaderTextEncodingGuess.Describe(guessed, "ReaderOptions.TextEncoding");
            return (new ReaderPrefixStream(rest, sample, 0, length), guessed == null ? encoding : WithFallback(guessed, options));
        }
    }

    private Encoding WithFallback(Encoding encoding, ReaderOptions options) {
        encoding = (Encoding)encoding.Clone();
        encoding.DecoderFallback = options.ThrowOnInvalidTextBytes
            ? DecoderFallback.ExceptionFallback
            : new DiagnosticFallback(this);
        return encoding;
    }

    /// <summary>Reads a whole text that is in memory.</summary>
    internal static string ReadToEnd(byte[] bytes, ReaderOptions options, CancellationToken cancellationToken, out string? warning) {
        var decoding = new ReaderTextDecoding();
        using var stream = new MemoryStream(bytes, writable: false);
        using TextReader reader = decoding.Open(stream, options, cancellationToken);
        string text = reader.ReadToEnd();
        warning = decoding.InvalidSequences == 0 ? decoding.GuessWarning
            : (decoding.GuessWarning is { } guess ? guess + " " : string.Empty) 
                + "The text contained invalid byte sequences; they were replaced with U+FFFD. Set ReaderOptions.TextEncoding for legacy code-page files.";
        return text;
    }

    private sealed class DiagnosticFallback : DecoderFallback {
        private readonly ReaderTextDecoding _owner;
        internal DiagnosticFallback(ReaderTextDecoding owner) { _owner = owner; }
        public override int MaxCharCount => 1;
        public override DecoderFallbackBuffer CreateFallbackBuffer() => new Buffer(_owner);
        private sealed class Buffer : DecoderFallbackBuffer {
            private readonly ReaderTextDecoding _owner;
            private bool _remaining;
            internal Buffer(ReaderTextDecoding owner) { _owner = owner; }
            public override bool Fallback(byte[] bytesUnknown, int index) {
                _owner.InvalidSequences++;
                _remaining = true;
                return true;
            }
            public override char GetNextChar() {
                if (!_remaining) return '\0';
                _remaining = false;
                return '\ufffd';
            }
            public override bool MovePrevious() { if (_remaining) return false; _remaining = true; return true; }
            public override int Remaining => _remaining ? 1 : 0;
            public override void Reset() { _remaining = false; base.Reset(); }
        }
    }

}
