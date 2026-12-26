namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    /// <summary>
    /// Gives the snapshot the Normal style that Word shows for a document that updates its styles when opened
    /// ("Automatically update document styles") and names no template. Word then reads its own Normal template,
    /// which defines 12 pt text in the theme's body font with 8 pt after and 1.16 lines, and replaces the whole
    /// style with it. Styles the template lacks keep the document's definition, and so does every style when the
    /// document names a template, which is rarely where the converter runs.
    /// </summary>
    private static void ApplyNativeTemplateStyles(WordDocument snapshot) {
        if (!snapshot.Settings.LinkStyles || snapshot.Settings.AttachedTemplate != null) return;
        OfficeXmlNode normal = WordStyleCatalog.For(snapshot).Definitions
            .FirstOrDefault(style => IsNativeStyleType(style, "paragraph") &&
                string.Equals(style.Node.WChild("name").WVal(), "Normal", StringComparison.OrdinalIgnoreCase))?.Node ?? default;
        if (normal.IsNone) return;

        normal.RemoveChildren(WordXml.W, "basedOn");
        normal.RemoveChildren(WordXml.W, "pPr");
        normal.RemoveChildren(WordXml.W, "rPr");
        OfficeXmlNode spacing = Add(Add(normal, "pPr"), "spacing");
        spacing.SetAttribute(WordXml.W, "after", "160");
        spacing.SetAttribute(WordXml.W, "line", "278");
        spacing.SetAttribute(WordXml.W, "lineRule", "auto");
        OfficeXmlNode run = Add(normal, "rPr");
        OfficeXmlNode fonts = Add(run, "rFonts");
        fonts.SetAttribute(WordXml.W, "asciiTheme", "minorHAnsi");
        fonts.SetAttribute(WordXml.W, "eastAsiaTheme", "minorHAnsi");
        fonts.SetAttribute(WordXml.W, "hAnsiTheme", "minorHAnsi");
        fonts.SetAttribute(WordXml.W, "cstheme", "minorBidi");
        Add(run, "kern").SetAttribute(WordXml.W, "val", "2");
        // Word stores no size that repeats the document defaults, which leaves it to a table style.
        OfficeXmlNode defaults = WordStyleCatalog.For(snapshot).DocumentDefaultsNode().WChild("rPrDefault").WChild("rPr");
        foreach (string size in new[] { "sz", "szCs" })
            if (defaults.WChild(size).WVal() != "24") Add(run, size).SetAttribute(WordXml.W, "val", "24");

        static OfficeXmlNode Add(OfficeXmlNode parent, string name) => parent.Append(parent.CreateElement(WordXml.W, name));
    }
}
