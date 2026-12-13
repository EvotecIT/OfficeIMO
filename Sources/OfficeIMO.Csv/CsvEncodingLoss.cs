using System.Text;

namespace OfficeIMO.Csv;

/// <summary>Writes an encoding's own replacement for a character it can't represent, and remembers that it did.</summary>
internal sealed class CsvEncodingLoss : EncoderFallback
{
    private readonly EncoderFallback _inner;

    private CsvEncodingLoss(EncoderFallback inner) => _inner = inner;

    internal bool Occurred { get; private set; }

    public override int MaxCharCount => _inner.MaxCharCount;

    public override EncoderFallbackBuffer CreateFallbackBuffer() => new Buffer(this, _inner.CreateFallbackBuffer());

    /// <summary>Replaces the encoding the options write with one that records lost characters, or returns null when a loss is refused.</summary>
    internal static CsvEncodingLoss? Track(CsvSaveOptions options)
    {
        if (options.LossPolicy == OfficeLossPolicy.Fail) return null;
        var encoding = (Encoding)(options.Encoding ?? new UTF8Encoding(encoderShouldEmitUTF8Identifier: false)).Clone();
        var loss = new CsvEncodingLoss(encoding.EncoderFallback);
        encoding.EncoderFallback = loss;
        options.Encoding = encoding;
        return loss;
    }

    private sealed class Buffer : EncoderFallbackBuffer
    {
        private readonly CsvEncodingLoss _owner;
        private readonly EncoderFallbackBuffer _inner;

        internal Buffer(CsvEncodingLoss owner, EncoderFallbackBuffer inner)
        {
            _owner = owner;
            _inner = inner;
        }

        public override int Remaining => _inner.Remaining;

        public override bool Fallback(char charUnknown, int index)
        {
            _owner.Occurred = true;
            return _inner.Fallback(charUnknown, index);
        }

        public override bool Fallback(char charUnknownHigh, char charUnknownLow, int index)
        {
            _owner.Occurred = true;
            return _inner.Fallback(charUnknownHigh, charUnknownLow, index);
        }

        public override char GetNextChar() => _inner.GetNextChar();

        public override bool MovePrevious() => _inner.MovePrevious();

        public override void Reset() => _inner.Reset();
    }
}
