namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    // Sizes that Word reads as not chosen by the author: that of a new Normal style, and the one of text without any size.
    private const double NativeNewNormalFontSize = 12D, NativeUnsetFontSize = 10D;

    /// <summary>
    /// The values a paragraph takes from the default paragraph style that a table style overrides: a size of 12 points and left
    /// alignment, which Word reads as not chosen by the author. All others win over the table style.
    /// </summary>
    private readonly record struct NativeNormalStyleValues(bool FontSize, bool ComplexScriptFontSize, bool LeftAlignment) {
        internal NativeNormalStyleValues Merge(OfficeXmlNode style, string? defaultStyleId) {
            bool isDefault = defaultStyleId != null && style.WAttr("styleId") == defaultStyleId;
            OfficeXmlNode runs = style.WChild("rPr");
            return new(
                GetNativeStyleFontSize(runs) is { } size ? isDefault && size == NativeNewNormalFontSize : FontSize,
                ParseNativeDefaultFontSize(runs.WChild("szCs").WVal()) is { } complexSize
                    ? isDefault && complexSize == NativeNewNormalFontSize : ComplexScriptFontSize,
                style.WChild("pPr").WChild("jc").WVal() is { } alignment ? isDefault && alignment is "left" or "start" : LeftAlignment);
        }
    }

    /// <summary>The style values of a paragraph in a table cell, without the font sizes that the cell's table style overrides.</summary>
    private static NativeParagraphStyleDefaults GetNativeParagraphStyleDefaults(WordParagraph paragraph, NativeTableRunStyleDefaults table) {
        NativeParagraphStyleDefaults defaults = GetNativeParagraphStyleDefaults(paragraph);
        if (table.NormalStyleReplacement is not { } replacement) return defaults;
        if (defaults.NormalStyle.FontSize && (table.FontSize ?? replacement.Text) != NativeUnsetFontSize)
            defaults = defaults with { FontSize = null };
        if (defaults.NormalStyle.ComplexScriptFontSize && (table.ComplexScript.FontSize ?? replacement.ComplexScript) != NativeUnsetFontSize)
            defaults = defaults with { ComplexScript = defaults.ComplexScript with { FontSize = null } };
        return defaults;
    }

    /// <summary>
    /// The font sizes of the document defaults when a table style overrides values of the Normal style, otherwise null.
    /// Any text formatting in the style is enough, also in a region that the table does not use.
    /// </summary>
    private static (double Text, double ComplexScript)? GetNativeNormalStyleReplacement(WordDocument document,
        IReadOnlyList<OfficeXmlNode> styleChain, NativeDocumentDefaults defaults) =>
        styleChain.Any(style => style.WChild("pPr").HasChildren() || style.WChild("rPr").HasChildren() || style.WChild("tblStylePr").Exists) &&
        !IsNativeWordSettingEnabled(document, "overrideTableStyleFontSizeAndJustification")
            ? (defaults.FontSize, defaults.ComplexScript.FontSize ?? NativeUnsetFontSize) : null;

    private static string? ResolveNativeTableAlignment(NativeParagraphStyleDefaults paragraph, NativeTableStyleDefaults table) {
        bool overridden = paragraph.NormalStyle.LeftAlignment && table.RunStyle.NormalStyleReplacement.HasValue;
        return (overridden ? null : paragraph.StyleAlignment) ?? table.ParagraphAlignment ?? paragraph.DocumentAlignment;
    }
}
