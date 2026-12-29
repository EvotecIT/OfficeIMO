using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    // Rich paragraph layout
    private sealed class RichSeg {
        public RichSeg(
            string text,
            bool bold,
            bool italic,
            bool underline,
            bool strike,
            global::OfficeIMO.OfficeColor? color,
            global::OfficeIMO.OfficeColor? backgroundColor,
            string? uri,
            string? destinationName,
            string? contents,
            PdfStandardFont font,
            double fontSize,
            OfficeTextBaseline baseline,
            double measuredWidth,
            bool leadingSpace = false,
            double leadingAdvance = 0,
            bool leadingSpaceIsExpandable = true,
            PdfTabLeaderStyle leadingTabLeader = PdfTabLeaderStyle.None,
            bool endsWithHardBreak = false,
            bool endsWithTextSeparator = false,
            PdfInlineElement? inlineElement = null,
            PdfNamedFontFace? namedFont = null,
            OfficeIMO.OfficeTextDecorationStyle underlineStyle = OfficeIMO.OfficeTextDecorationStyle.None,
            OfficeIMO.OfficeTextDecorationStyle strikethroughStyle = OfficeIMO.OfficeTextDecorationStyle.None,
            global::OfficeIMO.OfficeColor? decorationColor = null,
            OfficeTextFeatureSettings? featureSettings = null,
            OfficeTextDirection textDirection = OfficeTextDirection.Auto,
            PdfTabStop? leadingTabStop = null,
            OfficeIMO.OfficeTextDecorationStyle leadingUnderlineStyle = OfficeIMO.OfficeTextDecorationStyle.None,
            global::OfficeIMO.OfficeColor? leadingDecorationColor = null,
            double leadingDecorationFontSize = 0,
            double leadingDecorationTextRise = 0,
            OfficeIMO.OfficeTextDecorationStyle leadingStrikethroughStyle = OfficeIMO.OfficeTextDecorationStyle.None,
            bool leadingIsTab = false,
            PdfTabAlignment leadingTabAlignment = PdfTabAlignment.Left,
            double horizontalTextScaling = 100D,
            double characterSpacing = 0D, double fontMetricScale = 1D,
            int leadingSpaceCount = 1, double leadingSpaceRemainder = 0, double leadingSpaceUnitAdvance = 0,
            bool contributesLineBoxDescent = true, bool isLineBoxStrut = false,
            bool preservesPaintedGlyphs = false, PdfInlineFormField? formField = null, PdfFootnoteDefinition? footnoteReference = null,
            bool leadingIsOrdinarySpace = false, double baselineShift = 0D, string? layoutAnchor = null, PdfScriptLineBox scriptLineBox = default, string? sourceText = null) {
            Text = text;
            Bold = bold;
            Italic = italic;
            Underline = underline;
            Strike = strike;
            Color = color;
            if (backgroundColor.HasValue) Extras().BackgroundColor = backgroundColor;
            if (uri != null) Extras().Uri = uri;
            if (destinationName != null) Extras().DestinationName = destinationName;
            if (contents != null) Extras().Contents = contents;
            _font = (byte)font;
            FontSize = fontSize;
            _baseline = (byte)baseline;
            MeasuredWidth = measuredWidth;
            LeadingSpace = leadingSpace;
            LeadingIsOrdinarySpace = leadingIsOrdinarySpace;
            LeadingAdvance = leadingAdvance;
            if (leadingTabStop != null) Extras().LeadingTabStop = leadingTabStop;
            LeadingIsTab = leadingIsTab;
            _leadingTabAlignment = (byte)leadingTabAlignment;
            _leadingUnderlineStyle = (byte)leadingUnderlineStyle;
            LeadingDecorationColor = leadingDecorationColor;
            LeadingDecorationFontSize = leadingDecorationFontSize;
            LeadingDecorationTextRise = leadingDecorationTextRise;
            _leadingStrikethroughStyle = (byte)leadingStrikethroughStyle;
            LeadingSpaceIsExpandable = leadingSpaceIsExpandable;
            LeadingSpaceCount = Math.Max(0, leadingSpaceCount);
            LeadingSpaceRemainder = leadingSpaceRemainder;
            LeadingSpaceUnitAdvance = leadingSpaceUnitAdvance;
            _leadingTabLeader = (byte)leadingTabLeader;
            EndsWithHardBreak = endsWithHardBreak;
            EndsWithTextSeparator = endsWithTextSeparator;
            if (inlineElement != null) Extras().InlineElement = inlineElement;
            NamedFont = namedFont;
            _underlineStyle = (byte)(underlineStyle != OfficeIMO.OfficeTextDecorationStyle.None
                ? underlineStyle
                : underline ? OfficeIMO.OfficeTextDecorationStyle.Single : OfficeIMO.OfficeTextDecorationStyle.None);
            _strikethroughStyle = (byte)(strikethroughStyle != OfficeIMO.OfficeTextDecorationStyle.None
                ? strikethroughStyle
                : strike ? OfficeIMO.OfficeTextDecorationStyle.Single : OfficeIMO.OfficeTextDecorationStyle.None);
            if (decorationColor.HasValue) Extras().DecorationColor = decorationColor;
            FeatureSettings = featureSettings ?? OfficeTextFeatureSettings.Default;
            _textDirection = (byte)textDirection;
            HorizontalTextScaling = horizontalTextScaling;
            CharacterSpacing = characterSpacing;
            FontMetricScale = fontMetricScale;
            ContributesLineBoxDescent = contributesLineBoxDescent;
            IsLineBoxStrut = isLineBoxStrut;
            PreservesPaintedGlyphs = preservesPaintedGlyphs;
            FormField = formField;
            LayoutAnchor = layoutAnchor;
            SourceText = sourceText;
            FootnoteReference = footnoteReference;
            BaselineShift = baselineShift;
            ScriptLineBox = scriptLineBox;
            LineAlignmentRise = baselineShift;
        }

        // A document has one segment for each word, so the small values take a byte each.
        private readonly byte _font, _baseline, _underlineStyle, _strikethroughStyle, _leadingUnderlineStyle, _leadingStrikethroughStyle;
        private readonly byte _leadingTabAlignment, _leadingTabLeader, _textDirection;

        // Links, tab stops, inline objects, footnotes and the like are rare on a word, so they live apart and a
        // plain word carries one empty reference instead of their storage.
        private RichSegExtras? _extras;
        private RichSegExtras Extras() => _extras ??= new RichSegExtras();

        private sealed class RichSegExtras {
            internal global::OfficeIMO.OfficeColor? BackgroundColor;
            internal global::OfficeIMO.OfficeColor? DecorationColor;
            internal string? Uri;
            internal string? DestinationName;
            internal string? Contents;
            internal PdfTabStop? LeadingTabStop;
            internal PdfInlineElement? InlineElement;
            internal PdfInlineFormField? FormField;
            internal string? LayoutAnchor;
            internal string? SourceText;
            internal PdfFootnoteDefinition? FootnoteReference;
            internal RichSeg? FootnoteReferenceOrigin;
            internal PdfTextRun? SourceTabRun;
            internal RichLineJustificationPolicy? JustificationPolicy;
            internal WordCompressionPlan? CompressionPlan;
            internal RichSeg? TextSeparatorStyle;
            internal IReadOnlyList<RichSeg>? EndingSpaces;
            internal PdfRunEffects? Effects;
            internal PdfScriptLineBox ScriptLineBox;
            internal PdfTextShowCommand? KerningCommand;
            internal double KerningAdvance;
            internal double JustificationAdvance;
            internal double LeadingSpaceRemainder;
            internal double LeadingSpaceUnitAdvance;
        }

        public string Text { get; }

        public bool Bold { get; }

        public bool Italic { get; }

        public bool Underline { get; }

        public OfficeIMO.OfficeTextDecorationStyle UnderlineStyle => (OfficeIMO.OfficeTextDecorationStyle)_underlineStyle;

        public bool Strike { get; }

        public OfficeIMO.OfficeTextDecorationStyle StrikethroughStyle => (OfficeIMO.OfficeTextDecorationStyle)_strikethroughStyle;

        public global::OfficeIMO.OfficeColor? Color { get; }

        public global::OfficeIMO.OfficeColor? BackgroundColor => _extras?.BackgroundColor;

        public global::OfficeIMO.OfficeColor? DecorationColor => _extras?.DecorationColor;

        public string? Uri => _extras?.Uri;

        public string? DestinationName => _extras?.DestinationName;

        public string? Contents => _extras?.Contents;

        public PdfStandardFont Font => (PdfStandardFont)_font;

        public double FontSize { get; }

        public OfficeTextBaseline Baseline => (OfficeTextBaseline)_baseline;
        public double LineAlignmentRise { get; set; }
        /// <summary>The source run's own baseline offset, part of <see cref="LineAlignmentRise"/>.</summary>
        public double BaselineShift { get; private set; }

        public PdfScriptLineBox ScriptLineBox {
            get => _extras?.ScriptLineBox ?? default;
            private set { if (value != default || _extras != null) Extras().ScriptLineBox = value; }
        }

        /// <summary>The source run's automatic hyphenation, so text that continues in another frame is still hyphenated.</summary>
        internal PdfTextHyphenation? Hyphenation { get; set; }
        /// <summary>Whether this is the first segment of a source run.</summary>
        internal bool StartsRun { get; set; }
        /// <summary>
        /// Where in <see cref="Text"/> the next block of a long source run starts, which a device grid places anew. Further blocks follow
        /// at their fixed length, and a block that starts in the space before the text has a negative place.
        /// </summary>
        internal int? BlockStart { get; set; }
        /// <summary>Whether this segment has its own position on a line joined from positioned pieces.</summary>
        internal bool StartsPositionedPiece { get; set; }
        /// <summary>The source run's own rules for ending a line inside a word.</summary>
        internal PdfTextLineBreakRules? LineBreakRules { get; set; }
        /// <summary>The directions the source run states for itself and its paragraph.</summary>
        internal PdfTextEmbedding? Embedding { get; set; }
        /// <summary>Whether the source run is one the layout adds to the text of its paragraph.</summary>
        internal bool IsLabel { get; set; }
        /// <summary>Whether the last character is a hyphen this layout added, not one the document has.</summary>
        internal bool EndsWithAddedHyphen { get; set; }
        /// <summary>Whether this segment starts a line with the rest of a word that hyphenated text broke after <paramref name="previous"/>.</summary>
        internal bool ContinuesHyphenatedWord(RichSeg previous) =>
            (previous.EndsWithAddedHyphen || previous.Hyphenation != null) && ReferenceEquals(previous.Hyphenation, Hyphenation) && ReferenceEquals(previous.LineBreakRules, LineBreakRules) &&
            !previous.EndsWithHardBreak && !previous.EndsWithTextSeparator && !LeadingSpace && !LeadingIsTab &&
            IsPlainWord(previous) && IsPlainWord(this) &&
            previous.Font == Font && previous.NamedFont == NamedFont && previous.FontSize == FontSize && previous.Bold == Bold && previous.Italic == Italic &&
            previous.UnderlineStyle == UnderlineStyle && previous.StrikethroughStyle == StrikethroughStyle && previous.DecorationColor == DecorationColor &&
            previous.Color == Color && previous.BackgroundColor == BackgroundColor && Equals(previous.Effects, Effects) &&
            previous.Uri == Uri && previous.DestinationName == DestinationName && previous.Contents == Contents && previous.Embedding == Embedding &&
            // What an anchor marks at the end of one run or the start of the next would move with the joined text.
            previous.LayoutAnchor?.Contains('!') != true && LayoutAnchor?.Contains('^') != true &&
            PdfTextRun.KeepLayoutAnchorEdges(previous.LayoutAnchor, false, false) == PdfTextRun.KeepLayoutAnchorEdges(LayoutAnchor, false, false) &&
            previous.Baseline == Baseline && previous.BaselineShift == BaselineShift && previous.ScriptLineBox == ScriptLineBox &&
            previous.HorizontalTextScaling == HorizontalTextScaling && previous.CharacterSpacing == CharacterSpacing &&
            previous.TextDirection == TextDirection && previous.FeatureSettings.Equals(FeatureSettings) &&
            previous.ContributesLineBoxDescent == ContributesLineBoxDescent;

        private static bool IsPlainWord(RichSeg segment) => segment.Text.Length > 0 && segment.InlineElement == null && segment.FormField == null &&
            segment.FootnoteReference == null && segment.SourceText == null && !segment.IsLineBoxStrut && !segment.PreservesPaintedGlyphs;

        /// <summary>The document's own characters, without a hyphen this layout added.</summary>
        internal string AuthoredText => EndsWithAddedHyphen ? Text.Substring(0, Text.Length - 1) : Text;
        /// <summary>
        /// What readers extract where it differs from the painted glyphs; null when they are the same. An added hyphen reads as a soft
        /// hyphen, which PDF gives to division at a line end, so search and copied text put the word back together.
        /// </summary>
        internal string? ReplacementText => SourceText ?? (!EndsWithAddedHyphen ? null
            : AuthoredText.Length > 0 && AuthoredText[AuthoredText.Length - 1] == PdfTextLineBreakRules.OptionalHyphen ? AuthoredText : AuthoredText + PdfTextLineBreakRules.OptionalHyphen);

        public double MeasuredWidth { get; internal set; }

        public PdfTextShowCommand? KerningCommand {
            get => _extras?.KerningCommand;
            set { if (value != null || _extras != null) Extras().KerningCommand = value; }
        }
        public double KerningAdvance {
            get => _extras?.KerningAdvance ?? 0D;
            set { if (value != 0D || _extras != null) Extras().KerningAdvance = value; }
        }

        private RichSeg CopyLayoutMetadataFrom(RichSeg source) {
            KerningCommand = source.KerningCommand;
            KerningAdvance = source.KerningAdvance;
            ContributesLineBoxDescent = source.ContributesLineBoxDescent;
            IsLineBoxStrut = source.IsLineBoxStrut;
            LineAlignmentRise = source.LineAlignmentRise;
            BaselineShift = source.BaselineShift;
            ScriptLineBox = source.ScriptLineBox;
            Hyphenation = source.Hyphenation;
            StartsRun = source.StartsRun;
            BlockStart = source.BlockStart;
            StartsPositionedPiece = source.StartsPositionedPiece;
            LineBreakRules = source.LineBreakRules;
            Embedding = source.Embedding;
            IsLabel = source.IsLabel;
            Effects = source.Effects;
            EndsWithAddedHyphen = source.EndsWithAddedHyphen;
            PreservesPaintedGlyphs = source.PreservesPaintedGlyphs;
            FormField = source.FormField;
            LayoutAnchor = source.LayoutAnchor;
            SourceText = source.SourceText;
            FootnoteReference = source.FootnoteReference;
            FootnoteReferenceOrigin = source.FootnoteReferenceOrigin;
            SourceTabRun = source.SourceTabRun;
            JustificationAdvance = source.JustificationAdvance;
            JustificationPolicy = source.JustificationPolicy;
            LeadingIsOrdinarySpace = source.LeadingIsOrdinarySpace;
            CompressionPlan = source.CompressionPlan;
            TextSeparatorStyle = source.TextSeparatorStyle;
            EndingSpaces = source.EndingSpaces;
            return this;
        }

        public bool LeadingSpace { get; }

        /// <summary>True only for a preserved source U+0020 separator, independent of its painted advance.</summary>
        public bool LeadingIsOrdinarySpace { get; private set; }

        public double LeadingAdvance { get; }
        public PdfTabStop? LeadingTabStop => _extras?.LeadingTabStop;
        public bool LeadingIsTab { get; }
        public PdfTabAlignment LeadingTabAlignment => (PdfTabAlignment)_leadingTabAlignment;
        public OfficeIMO.OfficeTextDecorationStyle LeadingUnderlineStyle => (OfficeIMO.OfficeTextDecorationStyle)_leadingUnderlineStyle;
        public global::OfficeIMO.OfficeColor? LeadingDecorationColor { get; }
        public double LeadingDecorationFontSize { get; }
        public double LeadingDecorationTextRise { get; }
        public OfficeIMO.OfficeTextDecorationStyle LeadingStrikethroughStyle => (OfficeIMO.OfficeTextDecorationStyle)_leadingStrikethroughStyle;

        public bool LeadingSpaceIsExpandable { get; }

        public int LeadingSpaceCount { get; }

        public double LeadingSpaceRemainder {
            get => _extras?.LeadingSpaceRemainder ?? 0D;
            private set { if (value != 0D || _extras != null) Extras().LeadingSpaceRemainder = value; }
        }

        public double LeadingSpaceUnitAdvance {
            get => _extras?.LeadingSpaceUnitAdvance ?? 0D;
            private set { if (value != 0D || _extras != null) Extras().LeadingSpaceUnitAdvance = value; }
        }

        public PdfTabLeaderStyle LeadingTabLeader => (PdfTabLeaderStyle)_leadingTabLeader;

        public bool EndsWithHardBreak { get; }

        public bool EndsWithTextSeparator { get; private set; }

        /// <summary>Ends the line in a word space formatted like this segment, for a segment nothing else holds yet.</summary>
        internal void EndWithOwnTextSeparator() => EndsWithTextSeparator = true;

        public PdfInlineElement? InlineElement => _extras?.InlineElement;
        public PdfInlineFormField? FormField {
            get => _extras?.FormField;
            private set { if (value != null || _extras != null) Extras().FormField = value; }
        }
        /// <summary>Opaque marker whose laid-out rectangles the page records, such as a comment anchor.</summary>
        public string? LayoutAnchor {
            get => _extras?.LayoutAnchor;
            internal set { if (value != null || _extras != null) Extras().LayoutAnchor = value; }
        }
        /// <summary>What the document says where this segment paints a replacement; null when it paints the source text.</summary>
        public string? SourceText {
            get => _extras?.SourceText;
            private set { if (value != null || _extras != null) Extras().SourceText = value; }
        }
        public PdfFootnoteDefinition? FootnoteReference {
            get => _extras?.FootnoteReference;
            private set { if (value != null || _extras != null) Extras().FootnoteReference = value; }
        }
        public RichSeg? FootnoteReferenceOrigin {
            get => _extras?.FootnoteReferenceOrigin;
            private set { if (value != null || _extras != null) Extras().FootnoteReferenceOrigin = value; }
        }

        public RichSeg WithFootnoteReferenceOrigin(RichSeg source) {
            if (FootnoteReference != null) FootnoteReferenceOrigin = source.FootnoteReferenceOrigin ?? source;
            return this;
        }

        // A buffered authored separator can split across lines. Its association
        // transfers to the first emitted fragment, rather than every space slice.
        public PdfFootnoteDefinition? TakeFootnoteReference() {
            PdfFootnoteDefinition? reference = FootnoteReference;
            FootnoteReference = null;
            return reference;
        }

        // Keep source stop provenance separate from a stop selected in an old
        // exclusion frame. A continuation may select a different paragraph stop.
        internal PdfTextRun? SourceTabRun {
            get => _extras?.SourceTabRun;
            private set { if (value != null || _extras != null) Extras().SourceTabRun = value; }
        }
        /// <summary>The source run's box, outline and shadow, or null for plain text.</summary>
        internal PdfRunEffects? Effects {
            get => _extras?.Effects;
            set { if (value != null || _extras != null) Extras().Effects = value; }
        }
        internal RichSeg WithEffects(PdfRunEffects? effects) { Effects = effects; return this; }
        internal RichSeg WithSourceTabRun(PdfTextRun? source) { SourceTabRun = source; return this; }
        internal RichSeg WithTabPlacement(double advance, PdfTabStop? stop, PdfTabAlignment alignment, PdfTabLeaderStyle leader) =>
            new RichSeg(Text, Bold, Italic, Underline, Strike, Color, BackgroundColor, Uri, DestinationName, Contents,
                Font, FontSize, Baseline, MeasuredWidth, advance > 0D, advance, false, leader,
                EndsWithHardBreak, EndsWithTextSeparator, InlineElement, NamedFont, UnderlineStyle, StrikethroughStyle,
                DecorationColor, FeatureSettings, TextDirection, stop, LeadingUnderlineStyle, LeadingDecorationColor,
                LeadingDecorationFontSize, LeadingDecorationTextRise, LeadingStrikethroughStyle, true, alignment, HorizontalTextScaling,
                CharacterSpacing, FontMetricScale, LeadingSpaceCount, LeadingSpaceRemainder, LeadingSpaceUnitAdvance)
                .CopyLayoutMetadataFrom(this);
        public PdfNamedFontFace? NamedFont { get; }

        public OfficeTextFeatureSettings FeatureSettings { get; }

        public OfficeTextDirection TextDirection => (OfficeTextDirection)_textDirection;
        public bool PreservesPaintedGlyphs { get; private set; }
        public double FontMetricScale { get; }

        public double HorizontalTextScaling { get; }

        public double CharacterSpacing { get; }
        public double JustificationAdvance {
            get => _extras?.JustificationAdvance ?? 0D;
            private set { if (value != 0D || _extras != null) Extras().JustificationAdvance = value; }
        }
        public RichLineJustificationPolicy? JustificationPolicy {
            get => _extras?.JustificationPolicy;
            private set { if (value != null || _extras != null) Extras().JustificationPolicy = value; }
        }
        public WordCompressionPlan? CompressionPlan {
            get => _extras?.CompressionPlan;
            private set { if (value != null || _extras != null) Extras().CompressionPlan = value; }
        }
        public bool ContributesLineBoxDescent { get; private set; }
        public bool IsLineBoxStrut { get; private set; }

        public RichSeg WithEndsWithHardBreak() =>
            new RichSeg(Text, Bold, Italic, Underline, Strike, Color, BackgroundColor, Uri, DestinationName, Contents, Font, FontSize, Baseline, MeasuredWidth, LeadingSpace, LeadingAdvance, LeadingSpaceIsExpandable, LeadingTabLeader, true, true, InlineElement, NamedFont, UnderlineStyle, StrikethroughStyle, DecorationColor, FeatureSettings, TextDirection, LeadingTabStop, LeadingUnderlineStyle, LeadingDecorationColor, LeadingDecorationFontSize, LeadingDecorationTextRise, LeadingStrikethroughStyle, LeadingIsTab, LeadingTabAlignment, HorizontalTextScaling, CharacterSpacing, FontMetricScale, LeadingSpaceCount, LeadingSpaceRemainder, LeadingSpaceUnitAdvance).CopyLayoutMetadataFrom(this);

        /// <summary>The run a line-ending word space came from, when it is formatted unlike this segment.</summary>
        /// <summary>The underlined or struck spaces after the last text of a line, for a document that rules them.</summary>
        internal IReadOnlyList<RichSeg>? EndingSpaces {
            get => _extras?.EndingSpaces;
            set { if (value != null || _extras != null) Extras().EndingSpaces = value; }
        }
        internal RichSeg? TextSeparatorStyle {
            get => _extras?.TextSeparatorStyle;
            private set { if (value != null || _extras != null) Extras().TextSeparatorStyle = value; }
        }

        public RichSeg WithEndsWithTextSeparator(RichSeg? separatorStyle) {
            RichSeg marked = WithEndsWithTextSeparator();
            // Text keeps the space in its own run's formatting; an inline object keeps the established separator.
            marked.TextSeparatorStyle = InlineElement == null && separatorStyle != null && !SharesSeparatorFormatting(separatorStyle)
                ? separatorStyle : null;
            return marked;
        }

        private bool SharesSeparatorFormatting(RichSeg separator) =>
            separator.Font == Font && separator.NamedFont == NamedFont && separator.FontSize == FontSize &&
            separator.Baseline == Baseline && separator.BaselineShift == BaselineShift &&
            separator.FontMetricScale == FontMetricScale && separator.FeatureSettings.Equals(FeatureSettings) &&
            Equals(separator.Effects, Effects);

        public RichSeg WithEndsWithTextSeparator() =>
            new RichSeg(Text, Bold, Italic, Underline, Strike, Color, BackgroundColor, Uri, DestinationName, Contents, Font, FontSize, Baseline, MeasuredWidth, LeadingSpace, LeadingAdvance, LeadingSpaceIsExpandable, LeadingTabLeader, EndsWithHardBreak, true, InlineElement, NamedFont, UnderlineStyle, StrikethroughStyle, DecorationColor, FeatureSettings, TextDirection, LeadingTabStop, LeadingUnderlineStyle, LeadingDecorationColor, LeadingDecorationFontSize, LeadingDecorationTextRise, LeadingStrikethroughStyle, LeadingIsTab, LeadingTabAlignment, HorizontalTextScaling, CharacterSpacing, FontMetricScale, LeadingSpaceCount, LeadingSpaceRemainder, LeadingSpaceUnitAdvance).CopyLayoutMetadataFrom(this);

        public RichSeg WithoutLink() =>
            new RichSeg(Text, Bold, Italic, Underline, Strike, Color, BackgroundColor, null, null, null, Font, FontSize, Baseline, MeasuredWidth, LeadingSpace, LeadingAdvance, LeadingSpaceIsExpandable, LeadingTabLeader, EndsWithHardBreak, EndsWithTextSeparator, InlineElement, NamedFont, UnderlineStyle, StrikethroughStyle, DecorationColor, FeatureSettings, TextDirection, LeadingTabStop, LeadingUnderlineStyle, LeadingDecorationColor, LeadingDecorationFontSize, LeadingDecorationTextRise, LeadingStrikethroughStyle, LeadingIsTab, LeadingTabAlignment, HorizontalTextScaling, CharacterSpacing, FontMetricScale, LeadingSpaceCount, LeadingSpaceRemainder, LeadingSpaceUnitAdvance).CopyLayoutMetadataFrom(this);

        /// <summary>The single character before a space between East Asian and Latin text, without that space.</summary>
        internal RichSeg WithoutEndingGap(double gap) =>
            new RichSeg(Text, Bold, Italic, Underline, Strike, Color, BackgroundColor, Uri, DestinationName, Contents, Font, FontSize, Baseline, MeasuredWidth - gap, LeadingSpace, LeadingAdvance, LeadingSpaceIsExpandable, LeadingTabLeader, EndsWithHardBreak, EndsWithTextSeparator, InlineElement, NamedFont, UnderlineStyle, StrikethroughStyle, DecorationColor, FeatureSettings, TextDirection, LeadingTabStop, LeadingUnderlineStyle, LeadingDecorationColor, LeadingDecorationFontSize, LeadingDecorationTextRise, LeadingStrikethroughStyle, LeadingIsTab, LeadingTabAlignment, HorizontalTextScaling, CharacterSpacing - gap, FontMetricScale, LeadingSpaceCount, LeadingSpaceRemainder, LeadingSpaceUnitAdvance).CopyLayoutMetadataFrom(this);

        public RichSeg WithLeadingAdvance(double advance) =>
            new RichSeg(Text, Bold, Italic, Underline, Strike, Color, BackgroundColor, Uri, DestinationName, Contents, Font, FontSize, Baseline, MeasuredWidth, advance > 0, advance, LeadingSpaceIsExpandable, LeadingTabLeader, EndsWithHardBreak, EndsWithTextSeparator, InlineElement, NamedFont, UnderlineStyle, StrikethroughStyle, DecorationColor, FeatureSettings, TextDirection, LeadingTabStop, LeadingUnderlineStyle, LeadingDecorationColor, LeadingDecorationFontSize, LeadingDecorationTextRise, LeadingStrikethroughStyle, LeadingIsTab, LeadingTabAlignment, HorizontalTextScaling, CharacterSpacing, FontMetricScale, LeadingSpaceCount, LeadingSpaceRemainder, LeadingSpaceUnitAdvance).CopyLayoutMetadataFrom(this);

        internal RichSeg WithBidiPaintSlice(string text, int start, bool last, PdfCreateOptions options) {
            bool first = start == 0;
            double width = MeasureRichText(text, Font, NamedFont, FontSize, Baseline, options, FeatureSettings,
                HorizontalTextScaling, CharacterSpacing, TextDirection, FontMetricScale);
            var slice = new RichSeg(text, Bold, Italic, Underline, Strike, Color, BackgroundColor,
                Uri, DestinationName, Contents, Font, FontSize, Baseline, width, first && LeadingSpace,
                first ? LeadingAdvance : 0D, LeadingSpaceIsExpandable, first ? LeadingTabLeader : PdfTabLeaderStyle.None, endsWithHardBreak: last && EndsWithHardBreak,
                endsWithTextSeparator: last && EndsWithTextSeparator, namedFont: NamedFont, underlineStyle: UnderlineStyle,
                strikethroughStyle: StrikethroughStyle, decorationColor: DecorationColor, featureSettings: FeatureSettings,
                textDirection: TextDirection, leadingUnderlineStyle: LeadingUnderlineStyle, leadingDecorationColor: LeadingDecorationColor,
                leadingDecorationFontSize: LeadingDecorationFontSize, leadingDecorationTextRise: LeadingDecorationTextRise, leadingStrikethroughStyle: LeadingStrikethroughStyle,
                horizontalTextScaling: HorizontalTextScaling, characterSpacing: CharacterSpacing, fontMetricScale: FontMetricScale,
                leadingSpaceCount: first ? LeadingSpaceCount : 0, leadingSpaceRemainder: first ? LeadingSpaceRemainder : 0D,
                leadingSpaceUnitAdvance: first ? LeadingSpaceUnitAdvance : 0D, leadingTabStop: first ? LeadingTabStop : null,
                leadingIsTab: first && LeadingIsTab, leadingTabAlignment: LeadingTabAlignment)
                .CopyLayoutMetadataFrom(this);
            slice.KerningCommand = null;
            slice.KerningAdvance = 0D;
            slice.CompressionPlan = null;
            slice.TextSeparatorStyle = last ? TextSeparatorStyle : null;
            slice.EndingSpaces = last ? EndingSpaces : null;
            slice.StartsRun = first && StartsRun;
            int? block = BlockStart - start;
            while (!first && block < 0) block += PdfTextPlacement.RunBlockLength;
            slice.BlockStart = block < text.Length ? block : null;
            slice.EndsWithAddedHyphen = last && EndsWithAddedHyphen;
            slice.LeadingIsOrdinarySpace = first && LeadingIsOrdinarySpace;
            slice.FootnoteReference = first ? FootnoteReference : null;
            slice.FootnoteReferenceOrigin = first && FootnoteReference != null ? FootnoteReferenceOrigin ?? this : null;
            return slice;
        }

        /// <summary>Captures one line's distribution without changing authored runs or reusable wrapped lines.</summary>
        public RichSeg WithJustification(double extraAdvance, double leadingAdvance, PdfTextShowCommand? command) {
            RichSeg copy = new RichSeg(Text, Bold, Italic, Underline, Strike, Color, BackgroundColor, Uri, DestinationName, Contents, Font, FontSize, Baseline, MeasuredWidth + extraAdvance, LeadingSpace, leadingAdvance, LeadingSpaceIsExpandable, LeadingTabLeader, EndsWithHardBreak, EndsWithTextSeparator, InlineElement, NamedFont, UnderlineStyle, StrikethroughStyle, DecorationColor, FeatureSettings, TextDirection, LeadingTabStop, LeadingUnderlineStyle, LeadingDecorationColor, LeadingDecorationFontSize, LeadingDecorationTextRise, LeadingStrikethroughStyle, LeadingIsTab, LeadingTabAlignment, HorizontalTextScaling, CharacterSpacing, FontMetricScale, LeadingSpaceCount, LeadingSpaceRemainder, LeadingSpaceUnitAdvance).CopyLayoutMetadataFrom(this);
            copy.KerningCommand = command ?? KerningCommand;
            copy.JustificationAdvance += extraAdvance;
            return copy;
        }

        internal RichSeg WithPreparedGlyphs(PdfTextShowCommand command, double width) {
            RichSeg copy = WithJustification(0D, LeadingAdvance, command);
            copy.MeasuredWidth = width;
            copy.KerningAdvance = 0D;
            return copy;
        }

        public RichSeg WithJustificationPolicy(RichLineJustificationPolicy policy) {
            RichSeg copy = WithJustification(0D, LeadingAdvance, null);
            copy.JustificationPolicy = policy;
            return copy;
        }

        public RichSeg WithCompressionPlan(WordCompressionPlan? plan) {
            RichSeg copy = WithJustification(0D, LeadingAdvance, null);
            copy.CompressionPlan = plan;
            return copy;
        }
    }

}
