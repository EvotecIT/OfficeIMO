using System.Globalization;

namespace OfficeIMO.Word.Pdf;


public static partial class WordPdfConverterExtensions {
    private static bool AreNativeOpenTypeFeaturesEnabled(WordDocument? document) =>
        IsNativeWordSettingEnabled(document, "enableOpenTypeFeatures");

    /// <summary>A setting of Word 2010 and later. Documents that leave it out have it on from the layout of Word 2013.</summary>
    private static bool IsNativeWordSettingEnabled(WordDocument? document, string name) {
        OfficeXmlNode settings = document.SettingsNode();
        string? value = settings.WChild("compat").WElements("compatSetting")
            .LastOrDefault(setting => setting.WAttr("name") == name &&
                setting.WAttr("uri") == "http://schemas.microsoft.com/office/word").WAttr("val");
        if (value == "0" || value == "false" || value == "off") return false;
        if (value == "1" || value == "true" || value == "on") return true;
        return document != null && UsesModernNativeWordLayout(document);
    }

    // Word 2013 and later drop the space before a paragraph that starts a page through
    // page-break-before. Earlier compatibility modes keep it, reduced by the space after
    // the paragraph that ended the previous page. Word ignores page-break-before inside
    // footnotes and endnotes, so a note paragraph stays with the rest of its note.
    private static void RenderNativePageBreakBefore(INativePdfFlow pdf, WordParagraph paragraph, NativeDocumentDefaults nativeDefaults) {
        if (nativeDefaults.NoteContentSection != null) return;
        if (!UsesModernNativeWordLayout(paragraph._document) && pdf is NativeSpacingCollapseFlow collapseFlow) {
            collapseFlow.PageBreakPreservingSpacingBefore();
            return;
        }

        pdf.PageBreak();
    }

    /// <summary>
    /// Word 2010 and earlier compatibility modes with "Suppress extra line spacing at top of page
    /// (WordPerfect)" set every automatic line to the font size plus two points of leading, or
    /// the font size alone for a fixed-pitch font, instead of the font's own line metrics.
    /// Word 2013 mode ignores the option.
    /// </summary>
    private static bool UsesNativeWordPerfectLineHeight(WordDocument? document) =>
        document != null && !UsesModernNativeWordLayout(document) &&
        document.SettingsNode().WChild("compat").WChild("suppressTopSpacingWP") is { Exists: true } option &&
        option.IsOn();

    private const double NativeWordPerfectLeading = 2D;

    private static double ResolveNativeWordPerfectLineHeight(WordParagraph paragraph, NativeDocumentDefaults defaults,
        NativeParagraphStyleDefaults styleDefaults, NativeTableRunStyleDefaults tableRunStyleDefaults, NativeFontMap? fontMap) {
        double fontSize = ResolveNativeParagraphEffectiveFontSize(paragraph, defaults, styleDefaults, tableRunStyleDefaults);
        if (fontSize <= 0D) return NativeDefaultParagraphLineHeight;
        string? family = EnumerateNativeStyleFontFamilies(default, styleDefaults, tableRunStyleDefaults, defaults, true).FirstOrDefault();
        foreach (WordParagraph run in GetNativeRuns(paragraph)) {
            if (!IsNativeParagraphMetricBearingRun(run, paragraph, defaults.NoteContentSection != null)) continue;
            family = EnumerateNativeParagraphOwnFontFamilies(run).FirstOrDefault() ?? family;
            break;
        }
        return (fontSize + (IsNativeFixedPitchFamily(family, fontMap) ? 0D : NativeWordPerfectLeading)) / fontSize;
    }

    private static bool IsNativeFixedPitchFamily(string? family, NativeFontMap? fontMap) {
        if (string.IsNullOrWhiteSpace(family)) return false;
        if (fontMap?.TryGetFontSlot(family, out OfficeIMO.Pdf.PdfStandardFont slot) == true &&
            OfficeIMO.Pdf.PdfStandardFontMapper.GetFontFamily(slot) == OfficeIMO.Pdf.PdfStandardFont.Courier) return true;
        string name = family!.ToLowerInvariant();
        return name.Contains("courier") || name.Contains("consolas") || name.Contains("lucida console") ||
            name.Contains(" mono") || name.EndsWith("mono", StringComparison.Ordinal);
    }

    /// <summary>Resolves the effective Word layout mode while retaining stored compatibility flags.</summary>
    private static bool UsesModernNativeWordLayout(WordDocument document) =>
        document.SourceFormat != WordFileFormat.Doc && GetNativeCompatibilityMode(document) is int mode && mode >= 15;

    /// <summary>Word lays out a document that names no compatibility mode as Word 2007 (mode 12) does.</summary>
    private static bool UsesNativeWord2007Layout(WordDocument document) =>
        document.SourceFormat != WordFileFormat.Doc && (GetNativeCompatibilityMode(document) ?? 12) <= 12;

    /// <summary>
    /// Whether the space after a paragraph and the space before the next one add up. Word otherwise shows the larger one, as web pages do.
    /// </summary>
    private static bool AddsNativeParagraphSpacing(WordDocument document) =>
        document.SettingsNode().WChild("compat").WChild("doNotUseHTMLParagraphAutoSpacing").IsOn();

    private static int? GetNativeCompatibilityMode(WordDocument document) {
        // Word also accepts the setting directly under settings, where some generators write it.
        OfficeXmlNode settings = document.SettingsNode();
        string? modeText = settings.WElements("compatSetting").Concat(settings.WChild("compat").WElements("compatSetting"))
            .LastOrDefault(setting => setting.WAttr("name") == "compatibilityMode").WAttr("val");
        return int.TryParse(modeText, NumberStyles.Integer, CultureInfo.InvariantCulture, out int mode) ? mode : null;
    }
}
