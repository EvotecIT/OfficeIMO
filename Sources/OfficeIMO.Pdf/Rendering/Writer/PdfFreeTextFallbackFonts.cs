using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>
/// Fonts, embedded in the appearance itself, for the free text and rich form field characters the standard Helvetica
/// faces cannot show: the configured ones first, then installed ones. Characters none of them covers are left out and reported.
/// </summary>
internal sealed class PdfFreeTextFallbackFonts {
    private readonly string _source;
    private readonly string _sourceText;
    private readonly PdfEmbeddedFontFallbackSet? _fonts;
    private readonly Dictionary<(int Candidate, bool Bold, bool Italic, bool RegularFace), Face> _faces = new();
    private readonly Dictionary<(string Text, bool Bold, bool Italic), List<Piece>> _pieces = new();
    private readonly HashSet<string> _undrawn = new(StringComparer.Ordinal);

    private PdfFreeTextFallbackFonts(string sourceText, string source, IReadOnlyList<PdfEmbeddedFontFallbackCandidate> configured) {
        _sourceText = sourceText;
        _source = source;
        var needed = new StringBuilder();
        // Complex scripts need their neighbours to choose a font that can shape them, so whole words are kept.
        foreach (string word in sourceText.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)) {
            if (IsNeededFor(word)) needed.Append(word).Append(' ');
        }
        _fonts = new PdfCreateOptions().UseTextFallbacks(
            PdfTextFallbackFeatures.DocumentFont | PdfTextFallbackFeatures.MultilingualFonts | PdfTextFallbackFeatures.SymbolAndEmojiFonts,
            Array.Empty<PdfStandardFont>(),
            allowSystemFontEmbedding: true,
            requiredText: needed.ToString().TrimEnd(),
            keepDocumentFamily: true).EmbeddedFontFallbacksSnapshot;
        if (configured.Count == 0) return;
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var candidates = new List<PdfEmbeddedFontFallbackCandidate>();
        foreach (PdfEmbeddedFontFallbackCandidate candidate in configured) {
            // Configured candidates may share a name and still cover different characters.
            string name = candidate.FontName.Trim(), unique = name;
            for (int suffix = 2; !names.Add(unique); suffix++) unique = name + " " + suffix.ToString(CultureInfo.InvariantCulture);
            candidates.Add(unique == name ? candidate : candidate.WithRegisteredFamilyName(unique));
        }
        foreach (PdfEmbeddedFontFallbackCandidate installed in _fonts?.Candidates ?? Array.Empty<PdfEmbeddedFontFallbackCandidate>()) {
            if (names.Add(installed.FontName.Trim())) candidates.Add(installed);
        }
        _fonts = new PdfEmbeddedFontFallbackSet(candidates);
    }

    /// <summary>Returns the fonts for <paramref name="runs"/>, or null when the standard faces show all of it.</summary>
    internal static PdfFreeTextFallbackFonts? CreateIfNeeded(IReadOnlyList<PdfFreeTextRichTextRun> runs,
        string source = "free text annotation appearance", IReadOnlyList<PdfEmbeddedFontFallbackCandidate>? configured = null) =>
        runs.Any(static run => IsNeededFor(run.Text))
            ? new PdfFreeTextFallbackFonts(string.Concat(runs.Select(static run => run.IsLineBreak ? "\n" : run.Text)), source, configured ?? Array.Empty<PdfEmbeddedFontFallbackCandidate>())
            : null;

    internal static bool IsNeededFor(string text) {
        foreach (string part in text.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)) {
            if (!PdfWinAnsiEncoding.CanEncode(part, out _)) return true;
        }
        return false;
    }

    /// <summary>The characters left out of the appearance because no installed font can show them.</summary>
    internal IReadOnlyList<PdfTextEncodingDiagnostic> CreateDiagnostics() {
        var diagnostics = new List<PdfTextEncodingDiagnostic>(_undrawn.Count);
        if (_undrawn.Count == 0) return diagnostics;
        // Lines are laid out again when they are reordered, so occurrences are counted in the text itself.
        var occurrences = new Dictionary<string, int>(StringComparer.Ordinal);
        foreach (string element in OfficeTextElements.Enumerate(_sourceText)) {
            if (_undrawn.Contains(element)) occurrences[element] = occurrences.TryGetValue(element, out int count) ? count + 1 : 1;
        }
        foreach (string text in _undrawn) {
            int scalar = char.IsHighSurrogate(text[0]) && text.Length > 1 && char.IsLowSurrogate(text[1]) ? char.ConvertToUtf32(text[0], text[1]) : text[0];
            diagnostics.Add(new PdfTextEncodingDiagnostic(_source, Math.Max(0, _sourceText.IndexOf(text, StringComparison.Ordinal)),
                "U+" + scalar.ToString("X4", CultureInfo.InvariantCulture), text, isControlCharacter: false,
                "the installed fonts", "It was left out of the appearance. Install a font that covers it.") {
                OccurrenceCount = occurrences.TryGetValue(text, out int occurrenceCount) ? occurrenceCount : 1
            });
        }
        diagnostics.Sort(static (left, right) => left.Index.CompareTo(right.Index));
        return diagnostics;
    }

    internal double Measure(string text, bool bold, bool italic, double fontSize) =>
        GetPieces(text, bold, italic).Sum(piece => piece.Measure(fontSize));

    /// <summary>The parts of <paramref name="text"/>, each drawn with one font, in logical order.</summary>
    internal IReadOnlyList<Piece> Layout(string text, bool bold, bool italic) {
        List<Piece> pieces = GetPieces(text, bold, italic);
        foreach (Piece piece in pieces) {
            if (piece.IsUndrawn) _undrawn.Add(piece.Text);
        }
        return pieces;
    }

    /// <summary>
    /// Adds the embedded fonts to <paramref name="fonts"/>. Their streams and dictionaries become indirect objects
    /// through <paramref name="addObject"/>, or stay nested in the resources when nothing is written to a file.
    /// </summary>
    internal void AddTo(PdfDictionary fonts, Func<PdfObject, PdfObject>? addObject) {
        foreach (Face face in _faces.Values) {
            if (!face.IsUsed) continue;
            var parts = new Dictionary<int, PdfIndirectObject>();
            face.Program.Materialize(parts, 1, 2, 3, 4, 5);
            fonts.Items[face.ResourceName] = Attach(new PdfReference(5, 0));

            PdfObject Attach(PdfObject value) {
                switch (value) {
                    case PdfReference reference when parts.TryGetValue(reference.ObjectNumber, out PdfIndirectObject? part):
                        PdfObject attached = Attach(part.Value);
                        return addObject == null ? attached : addObject(attached);
                    case PdfDictionary dictionary:
                        foreach (string key in dictionary.Items.Keys.ToArray()) dictionary.Items[key] = Attach(dictionary.Items[key]);
                        return dictionary;
                    case PdfArray array:
                        for (int index = 0; index < array.Items.Count; index++) array.Items[index] = Attach(array.Items[index]);
                        return array;
                    case PdfStream stream when addObject != null && !stream.Dictionary.Items.ContainsKey("Filter"):
                        // A subset keeps the glyph numbers of the whole font, so its tables are mostly empty.
                        stream.Dictionary.Items["Filter"] = new PdfName("FlateDecode");
                        return new PdfStream(stream.Dictionary, PdfFlateEncoder.Compress(stream.Data));
                    default:
                        return value;
                }
            }
        }
    }

    private List<Piece> GetPieces(string text, bool bold, bool italic) {
        if (_pieces.TryGetValue((text, bold, italic), out List<Piece>? pieces)) return pieces;
        _pieces[(text, bold, italic)] = pieces = new List<Piece>();
        // Joined and right-to-left text keeps its order and joins best when one font shows the whole of it.
        if (OfficeUnicodeBidi.ContainsRightToLeft(text) && AddFallbackPieces(pieces, text, bold, italic, wholeOnly: true)) return pieces;

        var part = new StringBuilder();
        bool partIsStandard = true;
        foreach (string element in OfficeTextElements.Enumerate(text)) {
            if (element.Length == 1 && char.IsControl(element[0])) continue;
            // White space stays with the font before it.
            bool standard = part.Length > 0 && string.IsNullOrWhiteSpace(element) && !partIsStandard
                ? false
                : PdfWinAnsiEncoding.CanEncode(element, out _);
            if (part.Length > 0 && standard != partIsStandard) Flush();
            partIsStandard = standard;
            part.Append(element);
        }
        Flush();
        return pieces;

        void Flush() {
            if (part.Length == 0) return;
            string value = part.ToString();
            part.Clear();
            if (partIsStandard) pieces.Add(Piece.Standard(value, PdfAnnotationDictionaryBuilder.ResolveFreeTextFont(bold, italic)));
            else AddFallbackPieces(pieces, value, bold, italic, wholeOnly: false);
        }
    }

    private bool AddFallbackPieces(List<Piece> pieces, string text, bool bold, bool italic, bool wholeOnly) {
        if (_fonts == null) {
            if (!wholeOnly) AddUndrawn(pieces, text);
            return false;
        }

        PdfTextFallbackPlan plan = _fonts.PlanText(text, _source, PdfTextShapingMode.OpenTypeLigatures);
        if (wholeOnly && (!plan.IsFullyCovered || plan.Segments.Count != 1)) return false;
        int cursor = 0;
        foreach (PdfTextFallbackSegment segment in plan.Segments) {
            if (segment.StartIndex > cursor) AddUndrawn(pieces, text.Substring(cursor, segment.StartIndex - cursor));
            cursor = segment.StartIndex + segment.Length;
            PdfEmbeddedFontFallbackCandidate candidate = _fonts.Candidates[segment.FontIndex];
            IReadOnlyList<(string Text, bool RegularFace)> styled = candidate.SplitByStyledFaceCoverage(segment.Text, bold, italic)
                ?? new[] { (segment.Text, false) };
            foreach ((string value, bool regularFace) in styled) {
                Face face = GetFace(segment.FontIndex, candidate, bold, italic, regularFace);
                if (face.TryShape(value, out PdfTextShowCommand? command)) pieces.Add(Piece.Fallback(value, face, command!));
                else AddUndrawn(pieces, value);
            }
        }
        if (cursor < text.Length) AddUndrawn(pieces, text.Substring(cursor));
        return true;
    }

    private static void AddUndrawn(List<Piece> pieces, string text) {
        foreach (string element in OfficeTextElements.Enumerate(text)) {
            if (!string.IsNullOrWhiteSpace(element)) pieces.Add(Piece.Undrawn(element));
        }
    }

    private Face GetFace(int index, PdfEmbeddedFontFallbackCandidate candidate, bool bold, bool italic, bool regularFace) {
        if (_faces.TryGetValue((index, bold, italic, regularFace), out Face? face)) return face;
        (byte[] data, bool syntheticBold, bool syntheticOblique) =
            (regularFace ? candidate.RegularFaceCandidate : candidate).GetSlotFace(bold, italic);
        face = new Face("OfficeIMOFallback" + _faces.Count.ToString(CultureInfo.InvariantCulture),
            PdfFormFiller.FallbackAppearanceFontProgram.Parse(data, candidate.FontName), syntheticBold, syntheticOblique);
        _faces.Add((index, bold, italic, regularFace), face);
        return face;
    }

    internal sealed class Face {
        internal Face(string resourceName, PdfFormFiller.FallbackAppearanceFontProgram program, bool syntheticBold, bool syntheticOblique) {
            ResourceName = resourceName;
            Program = program;
            SyntheticBold = syntheticBold;
            SyntheticOblique = syntheticOblique;
        }

        internal string ResourceName { get; }
        internal PdfFormFiller.FallbackAppearanceFontProgram Program { get; }
        internal bool SyntheticBold { get; }
        internal bool SyntheticOblique { get; }
        internal bool IsUsed { get; set; }

        internal bool TryShape(string text, out PdfTextShowCommand? command) {
            try {
                return Program.TryShape(text, out command);
            } catch (Exception exception) when (exception is ArgumentException or NotSupportedException or InvalidOperationException) {
                command = null;
                return false;
            }
        }
    }

    internal sealed class Piece {
        private readonly PdfTextShowCommand? _command;
        private readonly Face? _face;
        private readonly PdfStandardFont _standardFont;

        private Piece(string text, PdfStandardFont standardFont, Face? face, PdfTextShowCommand? command, bool isUndrawn) {
            Text = text;
            _standardFont = standardFont;
            _face = face;
            _command = command;
            IsUndrawn = isUndrawn;
        }

        internal static Piece Standard(string text, PdfStandardFont font) => new(text, font, null, null, isUndrawn: false);
        internal static Piece Fallback(string text, Face face, PdfTextShowCommand command) => new(text, default, face, command, isUndrawn: false);
        internal static Piece Undrawn(string text) => new(text, default, null, null, isUndrawn: true);

        /// <summary>A standard piece of right-to-left text as it is seen: reversed, with brackets and other paired signs mirrored.</summary>
        internal Piece ToVisualRightToLeft() => Standard(
            string.Concat(OfficeTextElements.Enumerate(OfficeBidiTextResolver.MirrorText(Text)).Reverse()), _standardFont);

        internal string Text { get; }
        internal bool IsUndrawn { get; }
        internal bool IsStandard => !IsUndrawn && _face == null;

        internal double Measure(double fontSize) => IsUndrawn ? 0D
            : _command == null ? PdfWriter.EstimateSimpleTextWidth(Text, _standardFont, fontSize)
            : PdfWriter.MeasureEncodedRichTextWidth(_command, fontSize, horizontalTextScaling: 100D, characterSpacing: 0D);

        /// <summary>Writes a piece drawn with an embedded font as its own text object.</summary>
        internal void Append(StringBuilder content, double x, double y, double fontSize, OfficeColor color) {
            _face!.IsUsed = true;
            new ContentStreamBuilder(content)
                .FillColor(color)
                .BeginText()
                .Font(_face.ResourceName, fontSize, _face.SyntheticOblique, syntheticBold: _face.SyntheticBold)
                .TextMatrix(x, y)
                .ShowText(_command!, fontSize)
                .EndText();
        }
    }
}
