using System.Globalization;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {

    public static partial class WordPdfConverterExtensions {
        private readonly record struct NativeDocumentDefaults(string? FontFamily, string? Language, double FontSize, double ParagraphLineHeight, double ParagraphSpacingBefore, bool ParagraphSpacingBeforeDeclared, double ParagraphSpacingAfter, bool ParagraphSpacingAfterDeclared, bool ParagraphWidowControl, double? DefaultTabStopWidth) {
            public NativeNoteNumbering? NoteNumbering { get; init; }
            public NativeBookmarkTargets? BookmarkTargets { get; init; }
            public WordSection? NoteContentSection { get; init; }
            public string? NoteBodyLabel { get; init; }
            /// <summary>The number of the note in place of its label, where it depends on the page.</summary>
            public PdfCore.PdfPageNumberText? NoteBodyNumber { get; init; }
            /// <summary>Whether the text is the separator above the notes, which Word keeps off the document grid.</summary>
            public bool IsNoteSeparator { get; init; }
            /// <summary>The columns of tables that follow each other directly, by the first row of each, once one of them is laid out.</summary>
            public Dictionary<(OfficeXmlNode FirstRow, double? ContentWidth), NativeJoinedColumns?>? JoinedColumns { get; init; }
            /// <summary>The width of the column that holds the separator, or null where its line frame is the limit.</summary>
            public double? NoteSeparatorWidth { get; init; }
            /// <summary>The width a display equation may fill, or null where the layout does not know it.</summary>
            public double? EquationWidth { get; init; }
            public NativeRunFontFamilies FontFamilies { get; init; }
            public NativeComplexScriptDefaults ComplexScript { get; init; }
            public NativeTextSpacing TextSpacing { get; init; }
            /// <summary>Automatic hyphenation settings, or null when the document does not hyphenate.</summary>
            public NativeHyphenation? Hyphenation { get; init; }
            public NativeLineBreaks? LineBreaks { get; init; }
            public NativeCharacterStyleDefaults RunStyle { get; init; }
            public bool OpenTypeFeaturesEnabled { get; init; }
            /// <summary>
            /// Whether the document turns HTML paragraph spacing off: the space after a paragraph and the one before the next add up
            /// instead of sharing their larger part, and automatic spacing keeps the stated distances.
            /// </summary>
            public bool AddsParagraphSpacing { get; init; }
            public NativeLineSpacing LineSpacing { get; init; }
            public NativeParagraphSpacing ParagraphSpacing { get; init; }
            public OfficeIMO.Pdf.PdfRunningContentContext? RunningContentContext { get; init; }
            // An inherited story uses the selecting section's page and margin geometry.
            public WordSection? RunningContentSection { get; init; }
            // Computed once by the read operation with its effective body styles and fonts.
            // Immutable per-part visibility/permission inventory captured by this read operation.
            public IReadOnlyDictionary<OfficeXmlNode, NativeRunningTextBoxStoryPeers>? RunningTextBoxStoryPeers { get; init; }
            public bool RunningStoryHasDisallowedTextBoxPeers { get; init; }
            /// <summary>Whether the text sits in a shape group that is drawn with its shapes, so its colour shows on their fill.</summary>
            public bool ShapeGroupIsDrawn { get; init; }
            // A missing docDefaults element follows Word's 12pt application fallback.
            public static NativeDocumentDefaults WordDefault { get; } = new(null, null, 12D, NativeDefaultParagraphLineHeight, 0D, false, NativeDefaultParagraphSpacingAfter, false, true, null) { OpenTypeFeaturesEnabled = true };
        }

        // Indentation from the document's paragraph defaults, which any style, table style or numbering level replaces.
        /// <summary>A left or right indent in points. A negative one moves the text out past the margin.</summary>
        private static double? ReadNativeSideIndent(OfficeXmlNode indentation, string name, string logicalName) =>
            WordXml.ParseWholeTwips(indentation.WAttr(name) ?? indentation.WAttr(logicalName)) / 20D;

        private static (double? Left, double? Right, double? FirstLine) GetNativeDefaultParagraphIndentation(WordDocument document) {
            OfficeXmlNode indentation = WordStyleCatalog.For(document).DocumentDefaultsNode()
                .WChild("pPrDefault").WChild("pPr").WChild("ind");
            if (indentation.IsNone) return default;
            return (ReadNativeSideIndent(indentation, "left", "start"),
                ReadNativeSideIndent(indentation, "right", "end"),
                -ConvertNativeTwipsToPoints(indentation.WAttr("hanging")) ?? ConvertNativeTwipsToPoints(indentation.WAttr("firstLine")));
        }

        // The spacing of Word's own blank document, which a document without paragraph defaults takes.
        private const double NativeMissingParagraphDefaultLine = 278D;
        private const double NativeMissingParagraphDefaultAfter = 8D;

        // A document without docDefaults takes the font of Word's own blank document. Defaults that name no font leave
        // the font at Times New Roman, the value Word gives an unset font.
        private const string NativeMissingDefaultsFont = "Aptos";
        private const string NativeUnsetDefaultFont = "Times New Roman";

        // Word's own blank document kerns its text and, from Word 2013's layout on, joins its ligatures.
        private static NativeTextSpacing GetNativeMissingRunDefaultsSpacing(WordDocument? document) =>
            document == null || document.SourceFormat == WordFileFormat.Doc ? default
                : new NativeTextSpacing(null, null, 1D, UsesModernNativeWordLayout(document) ? "standardContextual" : null);

        private static NativeDocumentDefaults GetNativeDocumentDefaults(
            WordDocument? document,
            NativeFontMap? nativeFontMap = null) {
            OfficeXmlNode defaults = document == null ? default : WordStyleCatalog.For(document).DocumentDefaultsNode();
            double? defaultTabStopWidth = GetNativeDefaultTabStopWidth(document);
            if (defaults.IsNone) {
                bool wordDefaults = document != null && document.SourceFormat != WordFileFormat.Doc;
                string? missingFont = wordDefaults ? NativeMissingDefaultsFont : null;
                return new NativeDocumentDefaults(
                    missingFont,
                    GetNativeDocumentLanguage(document, default),
                    NativeDocumentDefaults.WordDefault.FontSize,
                    wordDefaults
                        ? Math.Max(0.01D, ResolveNativeWordSingleLineHeight(nativeFontMap, missingFont) * NativeMissingParagraphDefaultLine / 240D)
                        : NativeDocumentDefaults.WordDefault.ParagraphLineHeight,
                    NativeDocumentDefaults.WordDefault.ParagraphSpacingBefore,
                    NativeDocumentDefaults.WordDefault.ParagraphSpacingBeforeDeclared,
                    wordDefaults ? NativeMissingParagraphDefaultAfter : NativeDocumentDefaults.WordDefault.ParagraphSpacingAfter,
                    wordDefaults || NativeDocumentDefaults.WordDefault.ParagraphSpacingAfterDeclared,
                    NativeDocumentDefaults.WordDefault.ParagraphWidowControl,
                    defaultTabStopWidth) {
                    FontFamilies = new NativeRunFontFamilies(missingFont, missingFont),
                    LineSpacing = wordDefaults ? new NativeLineSpacing(NativeMissingParagraphDefaultLine, "auto") : default,
                    TextSpacing = GetNativeMissingRunDefaultsSpacing(document),
                    OpenTypeFeaturesEnabled = AreNativeOpenTypeFeaturesEnabled(document),
                    AddsParagraphSpacing = AddsNativeParagraphSpacing(document),
                    Hyphenation = NativeHyphenation.Create(document, GetNativeDocumentLanguage(document, default)),
                    LineBreaks = NativeLineBreaks.Create(document),
                    JoinedColumns = new Dictionary<(OfficeXmlNode, double?), NativeJoinedColumns?>()
                };
            }

            NativeRunFontFamilies fontFamilies = GetNativeRunFontFamilies(document, defaults.WChild("rPrDefault").WChild("rPr").WChild("rFonts"))
                .Inherit(new NativeRunFontFamilies(NativeUnsetDefaultFont, NativeUnsetDefaultFont));
            string? fontFamily = fontFamilies.Primary;
            string? language = GetNativeDocumentLanguage(document, defaults);
            // Word treats an existing docDefaults with no declared size as 10pt.
            // OfficeIMO-created documents explicitly declare 11pt and retain it.
            double fontSize = GetNativeDefaultFontSize(defaults) ?? 10D;
            OfficeXmlNode spacing = defaults.WChild("pPrDefault").WChild("pPr").WChild("spacing");

            // Without any paragraph defaults, Word uses its own application defaults
            // (1.16 lines, 8 pt after) rather than single spacing with no gap.
            bool missingParagraphDefaults = defaults.WChild("pPrDefault").IsNone && document != null && document.SourceFormat != WordFileFormat.Doc;
            double lineHeight = missingParagraphDefaults
                ? Math.Max(0.01D, ResolveNativeWordSingleLineHeight(nativeFontMap, fontFamily) * NativeMissingParagraphDefaultLine / 240D)
                : GetNativeDefaultParagraphLineHeight(spacing, fontFamily, nativeFontMap) ?? NativeDocumentDefaults.WordDefault.ParagraphLineHeight;
            bool spacingBeforeDeclared = IsNativeSpacingBeforeDeclared(spacing);
            bool spacingAfterDeclared = missingParagraphDefaults || IsNativeSpacingAfterDeclared(spacing);
            double spacingBefore = GetNativeSpacingBeforePoints(spacing, fontSize, lineHeight) ?? NativeDocumentDefaults.WordDefault.ParagraphSpacingBefore;
            double spacingAfter = missingParagraphDefaults ? NativeMissingParagraphDefaultAfter
                : GetNativeSpacingAfterPoints(spacing, fontSize, lineHeight) ?? NativeDocumentDefaults.WordDefault.ParagraphSpacingAfter;
            bool widowControl = ReadNativeOnOff(defaults.WChild("pPrDefault").WChild("pPr").WChild("widowControl")) ?? NativeDocumentDefaults.WordDefault.ParagraphWidowControl;
            OfficeXmlNode defaultRuns = defaults.WChild("rPrDefault").WChild("rPr");
            return new NativeDocumentDefaults(fontFamily, language, fontSize, lineHeight, spacingBefore, spacingBeforeDeclared, spacingAfter, spacingAfterDeclared, widowControl, defaultTabStopWidth) {
                FontFamilies = fontFamilies,
                ComplexScript = default(NativeComplexScriptDefaults).Merge(defaultRuns),
                TextSpacing = defaults.WChild("rPrDefault").IsNone ? GetNativeMissingRunDefaultsSpacing(document) : default(NativeTextSpacing).Merge(defaultRuns),
                RunStyle = new NativeCharacterStyleDefaults(null, null,
                    ReadNativeOnOff(defaultRuns.WChild("b")),
                    ReadNativeOnOff(defaultRuns.WChild("i")),
                    MapNativeUnderlineStyle(defaultRuns.WChild("u")),
                    MapNativeStrikeStyle(defaultRuns),
                    null,
                    ReadNativeOnOff(defaultRuns.WChild("caps")),
                    defaultRuns.WChild("vertAlign").WVal(),
                    WordConverterNodes.ResolveColorHex(defaultRuns.WChild("color"), document),
                    null) {
                    SmallCaps = ReadNativeOnOff(defaultRuns.WChild("smallCaps"))
                },
                Hyphenation = NativeHyphenation.Create(document, language),
                LineBreaks = NativeLineBreaks.Create(document),
                JoinedColumns = new Dictionary<(OfficeXmlNode, double?), NativeJoinedColumns?>(),
                OpenTypeFeaturesEnabled = AreNativeOpenTypeFeaturesEnabled(document),
                AddsParagraphSpacing = AddsNativeParagraphSpacing(document),
                LineSpacing = missingParagraphDefaults
                    ? new NativeLineSpacing(NativeMissingParagraphDefaultLine, "auto")
                    : ReadNativeLineSpacing(spacing, defaults.WChild("pPrDefault").WChild("pPr").WChild("textAlignment")),
                ParagraphSpacing = default(NativeParagraphSpacing).Merge(defaults.WChild("pPrDefault").WChild("pPr"))
            };
        }

        private static string? GetNativeDocumentLanguage(WordDocument? document, OfficeXmlNode defaults) {
            string? language = defaults.WChild("rPrDefault").WChild("rPr").WChild("lang").WVal();
            if (!string.IsNullOrWhiteSpace(language)) {
                return language;
            }

            return document.SettingsNode().WChild("themeFontLang").WVal();
        }

        private static global::OfficeIMO.OfficeColor? ResolveNativeInheritedRunColor(
            NativeCharacterStyleDefaults characterStyle,
            NativeParagraphStyleDefaults paragraphStyle,
            NativeTableRunStyleDefaults tableStyle,
            NativeDocumentDefaults documentDefaults) {
            // A declared automatic color stops inheritance just like an explicit RGB color.
            if (characterStyle.ColorHex != null) return ParseNativeColor(characterStyle.ColorHex);
            if (paragraphStyle.ColorHex != null) return ParseNativeColor(paragraphStyle.ColorHex);
            if (tableStyle.Color.HasValue) return tableStyle.Color;
            return ParseNativeColor(tableStyle.ColorHex ?? documentDefaults.RunStyle.ColorHex);
        }

        private static double? GetNativeDefaultTabStopWidth(WordDocument? document) {
            int defaultTabStopTwips = (int)(document?.Settings?.DefaultTabStop?.ToTwips() ?? 0L);
            if (defaultTabStopTwips <= 0 || defaultTabStopTwips == 720) {
                return null;
            }

            return ConvertNativeTwipsToPoints(defaultTabStopTwips);
        }

        private static double? GetNativeDefaultFontSize(OfficeXmlNode defaults) {
            OfficeXmlNode runProperties = defaults.WChild("rPrDefault").WChild("rPr");
            return ParseNativeDefaultFontSize(runProperties.WChild("sz").WVal());
        }

        private static double? ParseNativeDefaultFontSize(string? value) {
            if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out double halfPoints) ||
                halfPoints <= 0D ||
                double.IsNaN(halfPoints) ||
                double.IsInfinity(halfPoints)) {
                return null;
            }

            return halfPoints / 2D;
        }

        private static double? GetNativeDefaultParagraphLineHeight(
            OfficeXmlNode spacing,
            string? fontFamily,
            NativeFontMap? nativeFontMap = null) {
            if (ReadNativeWordLineSpacing(spacing)?.MultipleValue is not double multiple || multiple <= 0D) return null;
            return Math.Max(0.01D, ResolveNativeWordSingleLineHeight(nativeFontMap, fontFamily) * multiple);
        }

        private static bool IsNativeSpacingBeforeDeclared(OfficeXmlNode spacing) =>
            spacing.WAttr("before") != null || spacing.WAttr("beforeLines") != null || spacing.WAttr("beforeAutospacing") != null;

        private static bool IsNativeSpacingAfterDeclared(OfficeXmlNode spacing) =>
            spacing.WAttr("after") != null || spacing.WAttr("afterLines") != null || spacing.WAttr("afterAutospacing") != null;

        private static double? GetNativeSpacingBeforePoints(OfficeXmlNode spacing, double fontSize, double lineHeight) {
            if (spacing.IsNone || IsNativeOnOffTrue(spacing.WAttr("beforeAutospacing"))) {
                return null;
            }

            return ConvertNativeLineHundredthsToPoints(spacing.WAttr("beforeLines"), fontSize, lineHeight) ??
                ConvertNativeTwipsToPoints(spacing.WAttr("before"));
        }

        private static double? GetNativeSpacingAfterPoints(OfficeXmlNode spacing, double fontSize, double lineHeight) {
            if (spacing.IsNone || IsNativeOnOffTrue(spacing.WAttr("afterAutospacing"))) {
                return null;
            }

            return ConvertNativeLineHundredthsToPoints(spacing.WAttr("afterLines"), fontSize, lineHeight) ??
                ConvertNativeTwipsToPoints(spacing.WAttr("after"));
        }

        private static double? ConvertNativeLineHundredthsToPoints(string? value, double fontSize, double lineHeight) {
            if (value == null ||
                !int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int lineHundredths) ||
                // Zero line units leave the point value in charge.
                lineHundredths <= 0 ||
                fontSize <= 0D ||
                lineHeight <= 0D ||
                double.IsNaN(fontSize) ||
                double.IsInfinity(fontSize) ||
                double.IsNaN(lineHeight) ||
                double.IsInfinity(lineHeight)) {
                return null;
            }

            return (lineHundredths / 100D) * fontSize * lineHeight;
        }


        private static bool IsNativeOnOffTrue(string? value) =>
            WordXml.ParseOnOff(value) == true;
    }
}
