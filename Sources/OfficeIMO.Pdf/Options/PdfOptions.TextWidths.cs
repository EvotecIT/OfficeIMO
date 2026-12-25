using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

public sealed partial class PdfCreateOptions {
    private TextWidthMemo? _textWidths;
    private VerifiedGlyphRunMemo? _verifiedGlyphRuns;

    /// <summary>Returns whether a cached glyph run's text already passed this document's encoding check in <paramref name="font"/>.</summary>
    /// <remarks>
    /// Glyph runs are cached across documents and live long, so the record stays here, with the options, rather than on
    /// the run. A copy of the options keeps its own record.
    /// </remarks>
    internal bool IsVerifiedGlyphRun(PdfGlyphRun run, PdfStandardFont font) {
        VerifiedGlyphRunMemo? memo = _verifiedGlyphRuns;
        return memo != null && ReferenceEquals(memo.Owner, this) && memo.Runs.ContainsKey(new VerifiedGlyphRun(run, font));
    }

    internal void RememberVerifiedGlyphRun(PdfGlyphRun run, PdfStandardFont font) {
        VerifiedGlyphRunMemo? memo = _verifiedGlyphRuns;
        if (memo == null || !ReferenceEquals(memo.Owner, this) || memo.Runs.Count >= VerifiedGlyphRunMemo.Limit) {
            memo = new VerifiedGlyphRunMemo(this);
            _verifiedGlyphRuns = memo;
        }
        var key = new VerifiedGlyphRun(run, font);
        if (!memo.Runs.ContainsKey(key)) memo.Runs.Add(key, null);
    }

    /// <summary>Returns the command this document already built for a verified run in <paramref name="font"/>.</summary>
    /// <remarks>Nothing changes a command after it is built; adjustments copy it. A copy of the options keeps its own memo.</remarks>
    internal bool TryGetShowCommand(PdfGlyphRun run, PdfStandardFont font, double fontMetricScale, out PdfTextShowCommand? command) {
        VerifiedGlyphRunMemo? memo = _verifiedGlyphRuns;
        if (memo != null && ReferenceEquals(memo.Owner, this) && memo.Runs.TryGetValue(new VerifiedGlyphRun(run, font), out command) &&
            command != null && command.FontMetricScale.Equals(fontMetricScale)) return true;
        command = null;
        return false;
    }

    internal void RememberShowCommand(PdfGlyphRun run, PdfStandardFont font, PdfTextShowCommand command) {
        VerifiedGlyphRunMemo? memo = _verifiedGlyphRuns;
        if (memo != null && ReferenceEquals(memo.Owner, this)) memo.Runs[new VerifiedGlyphRun(run, font)] = command;
    }

    private sealed class VerifiedGlyphRunMemo {
        // Above the shared glyph-run cache's two generations, so a document's working set fits.
        internal const int Limit = 16384;
        internal VerifiedGlyphRunMemo(PdfCreateOptions owner) { Owner = owner; }
        internal PdfCreateOptions Owner { get; }
        // Each run with the command that shows it, once the run has been shown a second time.
        internal Dictionary<VerifiedGlyphRun, PdfTextShowCommand?> Runs { get; } = new();
    }

    private readonly struct VerifiedGlyphRun : IEquatable<VerifiedGlyphRun> {
        private readonly PdfGlyphRun _run;
        private readonly PdfStandardFont _font;
        internal VerifiedGlyphRun(PdfGlyphRun run, PdfStandardFont font) { _run = run; _font = font; }
        public bool Equals(VerifiedGlyphRun other) => ReferenceEquals(_run, other._run) && _font == other._font;
        public override bool Equals(object? obj) => obj is VerifiedGlyphRun other && Equals(other);
        public override int GetHashCode() => System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(_run) * 31 + (int)_font;
    }

    /// <summary>Returns the width an earlier measurement of the same text, standard font, size and feature request produced.</summary>
    /// <remarks>
    /// Layout measures the same words many times. Measuring with an embedded TrueType program is deterministic for these
    /// inputs while the fonts and shaping settings stay the same. With a diagnostics report, only text that was analysed
    /// and found clean is remembered, so a remembered width adds nothing to the report, as measuring it again would not.
    /// </remarks>
    internal bool TryGetRememberedTextWidth(string text, PdfStandardFont font, double fontSize, OfficeTextFeatureSettings? features, out double width) {
        TextWidthMemo? memo = Volatile.Read(ref _textWidths);
        if (memo != null && memo.Matches(this)) {
            var key = new TextWidthKey(text, font, fontSize, features);
            if (memo.Widths.TryGetValue(key, out width)) return true;
            if (memo.Previous == null || !memo.Previous.TryGetValue(key, out width)) return false;
            // A word still in use moves forward, so it survives the next turnover.
            RememberTextWidth(text, font, fontSize, features, width);
            return true;
        }
        width = 0D;
        return false;
    }

    internal void RememberTextWidth(string text, PdfStandardFont font, double fontSize, OfficeTextFeatureSettings? features, double width) {
        if (text.Length > TextWidthMemo.MaxTextLength || _textShapingProvider != null) return;
        TextWidthMemo? memo = Volatile.Read(ref _textWidths);
        if (memo == null || !memo.Matches(this) || memo.IsFull) {
            // A full memo stays as the previous generation, so the words a document keeps repeating are not measured again.
            memo = new TextWidthMemo(this, memo != null && memo.Matches(this) ? memo.Widths : null);
            Volatile.Write(ref _textWidths, memo);
        }
        memo.Add(new TextWidthKey(text, font, fontSize, features), width);
    }

    private readonly struct TextWidthKey : IEquatable<TextWidthKey> {
        private readonly string _text;
        private readonly PdfStandardFont _font;
        private readonly double _fontSize;
        private readonly OfficeTextFeatureSettings? _features;

        internal TextWidthKey(string text, PdfStandardFont font, double fontSize, OfficeTextFeatureSettings? features) {
            _text = text;
            _font = font;
            _fontSize = fontSize;
            _features = features;
        }

        public bool Equals(TextWidthKey other) =>
            _font == other._font && _fontSize.Equals(other._fontSize) &&
            string.Equals(_text, other._text, StringComparison.Ordinal) && Equals(_features, other._features);

        public override bool Equals(object? obj) => obj is TextWidthKey other && Equals(other);

        public override int GetHashCode() {
            unchecked {
                int hash = StringComparer.Ordinal.GetHashCode(_text);
                hash = hash * 31 + (int)_font;
                return hash * 31 + _fontSize.GetHashCode();
            }
        }
    }

    /// <summary>Remembered widths with the option values that decide every measurement they hold.</summary>
    private sealed class TextWidthMemo {
        internal const int MaxTextLength = 256;
        // Each generation is sized up front for this count, so its bucket array never regrows onto the large object
        // heap, which would cost full collections in every document that measures this many distinct words.
        private const int MaxEntries = 4096;

        private readonly long _fontConfigurationVersion;
        private readonly long _embeddedFontsStamp;
        private readonly object? _embeddedFontFallbacks;
        private readonly PdfTextShapingMode _shapingMode;
        private readonly string? _language;
        private readonly bool _fontUnitLayout;
        private readonly OfficeTextFeatureSettings _defaultFeatures;
        private readonly PdfConversionReport? _report;
        private int _count;

        internal TextWidthMemo(PdfCreateOptions options, System.Collections.Concurrent.ConcurrentDictionary<TextWidthKey, double>? previous = null) {
            Previous = previous;
            _fontConfigurationVersion = options._fontConfigurationAssignmentVersion;
            _embeddedFontsStamp = options._embeddedFonts?.Stamp ?? 0;
            _embeddedFontFallbacks = options._embeddedFontFallbacks;
            _shapingMode = options._textShapingMode;
            _language = options.EffectiveTextShapingLanguage;
            _fontUnitLayout = options.UseFontUnitTextLayout;
            _defaultFeatures = options.DefaultTextFeatureSettings;
            _report = options.DiagnosticsReport;
        }

        internal System.Collections.Concurrent.ConcurrentDictionary<TextWidthKey, double> Widths { get; } = new(Environment.ProcessorCount, MaxEntries);

        /// <summary>The full generation this memo replaced, read until the next turnover.</summary>
        internal System.Collections.Concurrent.ConcurrentDictionary<TextWidthKey, double>? Previous { get; }

        // ConcurrentDictionary.Count takes every lock, so the memo counts its own additions.
        internal bool IsFull => Volatile.Read(ref _count) >= MaxEntries;

        internal void Add(TextWidthKey key, double width) {
            if (Widths.TryAdd(key, width)) Interlocked.Increment(ref _count);
        }

        internal bool Matches(PdfCreateOptions options) =>
            _fontConfigurationVersion == options._fontConfigurationAssignmentVersion &&
            // Embedding, replacing or clearing a font face changes the map's stamp without a new assignment version.
            _embeddedFontsStamp == (options._embeddedFonts?.Stamp ?? 0) &&
            ReferenceEquals(_embeddedFontFallbacks, options._embeddedFontFallbacks) &&
            _shapingMode == options._textShapingMode &&
            options._textShapingProvider == null &&
            _fontUnitLayout == options.UseFontUnitTextLayout &&
            ReferenceEquals(_defaultFeatures, options.DefaultTextFeatureSettings) &&
            ReferenceEquals(_report, options.DiagnosticsReport) &&
            string.Equals(_language, options.EffectiveTextShapingLanguage, StringComparison.Ordinal);
    }
}
