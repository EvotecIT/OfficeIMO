namespace OfficeIMO.Pdf;

public sealed partial class PdfTextSpan {
    /// <summary>
    /// Lets the finished pages of one read hold equal strings, glyph advances, glyph codes, text styles and reasons once. The
    /// tables have a fixed size: a new value replaces the one in its slot, so a lookup compares one entry however many
    /// values a document has, and a value that lost its slot is only stored again. They belong to one read and are used
    /// for one page at a time. Results never refer to them.
    /// </summary>
    internal sealed class SharedData {
        private const int StringSlots = 32768;
        private const int Slots = 32768;
        private const int SmallSlots = 256;

        private readonly string?[] _strings = new string?[StringSlots];
        private readonly double[]?[] _advances = new double[]?[Slots];
        private readonly IReadOnlyList<byte[]>?[] _codes = new IReadOnlyList<byte[]>?[Slots];
        private readonly PdfContentOrderKey?[] _orderKeys = new PdfContentOrderKey?[Slots];
        private readonly TextStyle?[] _styles = new TextStyle?[SmallSlots];
        private readonly PdfInference.SingleEvidenceSnapshot?[] _evidence = new PdfInference.SingleEvidenceSnapshot?[SmallSlots];

        /// <summary>Replaces what the page's runs, words, lines and regions store with equal values stored before.</summary>
        internal void Apply(PdfUnderstandingPageResult page, CancellationToken cancellationToken) {
            foreach (PdfTextSpan run in page.DecodedRuns) {
                cancellationToken.ThrowIfCancellationRequested();
                Apply(run);
            }
            cancellationToken.ThrowIfCancellationRequested();
            foreach (PdfUnderstandingWord word in page.Words) word.ShareText(this);
            foreach (PdfUnderstandingLine line in page.Lines) line.Share(this);
            foreach (PdfUnderstandingRegion region in page.Regions) region.Share(this);
        }

        private void Apply(PdfTextSpan run) {
            string text = run.Text;
            run.Text = Share(text);
            run.RestampText = ReferenceEquals(run.RestampText, text) ? run.Text : Share(run.RestampText);
            run._style = Share(run._style);
            bool sameAdvances = ReferenceEquals(run.GlyphPaintedAdvances, run.CharacterAdvances);
            run.CharacterAdvances = Share(run.CharacterAdvances);
            run.GlyphPaintedAdvances = sameAdvances ? run.CharacterAdvances : Share(run.GlyphPaintedAdvances);
            run.GlyphBytes = Share(run.GlyphBytes);
            // Most pages have their text at the same few places of their content, and keys are compared by value.
            run.ContentOrderKey = Share(run.ContentOrderKey);
            run.TextObjectOrderKey = Share(run.TextObjectOrderKey);
            run.SpacedPaintedGlyphCenters?.Share(this);
        }

        internal string Share(string value) {
            if (value.Length == 0) return value;
            ref string? slot = ref _strings[Slot(value.GetHashCode(), StringSlots)];
            if (slot is { } known && string.Equals(known, value, StringComparison.Ordinal)) return known;
            return slot = value;
        }

        /// <summary>Only for lines and regions: semantic elements count equal reasons separately.</summary>
        internal IReadOnlyList<PdfInferenceEvidence> Share(IReadOnlyList<PdfInferenceEvidence> evidence) {
            if (evidence is not PdfInference.SingleEvidenceSnapshot single) return evidence;
            ref PdfInference.SingleEvidenceSnapshot? slot = ref _evidence[Slot(single.Evidence.Message.GetHashCode(), SmallSlots)];
            if (slot is { } known && known.Matches(single.Evidence)) return known;
            return slot = single;
        }

        internal IReadOnlyList<double>? Share(IReadOnlyList<double>? values) {
            if (values is not double[] { Length: > 0 } array) return values;
            int hash = array.Length;
            foreach (double value in array) hash = Mix(hash, BitConverter.DoubleToInt64Bits(value));
            ref double[]? slot = ref _advances[Slot(hash, Slots)];
            if (slot is { } known && HaveSameValues(known, array)) return known;
            return slot = array;
        }

        private IReadOnlyList<byte[]>? Share(IReadOnlyList<byte[]>? codes) {
            if (codes is null || codes.Count == 0) return codes;
            int hash = codes.Count;
            if (codes is PdfGlyphCodes packed) hash = packed.GetContentHash();
            else {
                for (int index = 0; index < codes.Count; index++) {
                    foreach (byte value in codes[index]) hash = Mix(hash, value);
                }
            }
            ref IReadOnlyList<byte[]>? slot = ref _codes[Slot(hash, Slots)];
            if (slot is { } known && HaveSameCodes(known, codes)) return known;
            return slot = codes;
        }

        private PdfContentOrderKey? Share(PdfContentOrderKey? key) {
            if (key is null) return null;
            ref PdfContentOrderKey? slot = ref _orderKeys[Slot(key.GetHashCode(), Slots)];
            if (slot is { } known && known.Equals(key)) return known;
            return slot = key;
        }

        private TextStyle Share(TextStyle style) {
            ref TextStyle? slot = ref _styles[Slot(style.GetContentHash(), SmallSlots)];
            if (slot is { } known && known.HasSameContent(style)) return known;
            return slot = style;
        }

        private static bool HaveSameCodes(IReadOnlyList<byte[]> left, IReadOnlyList<byte[]> right) {
            if (left is PdfGlyphCodes packed) return right is PdfGlyphCodes other && packed.HasSameContent(other);
            if (right is PdfGlyphCodes || left.Count != right.Count) return false;
            for (int index = 0; index < left.Count; index++) {
                if (!ReferenceEquals(left[index], right[index]) && !left[index].AsSpan().SequenceEqual(right[index])) return false;
            }
            return true;
        }

        internal static int Mix(int hash, long value) => unchecked((hash ^ (int)value ^ (int)(value >> 32)) * 16777619);

        private static int Slot(int hash, int slots) => (hash ^ (hash >> 15)) & (slots - 1);
    }
}
