using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word.OpenDocument;

public static partial class WordOdtConverterExtensions {
    /// <summary>Finds what the styles of an ODT state, nearest style first.</summary>
    private sealed class OdtStyleReader(OdtDocument document) {
        private readonly Dictionary<(OdfStyleFamily Family, string Part, string Name), XElement[]> _properties = new();
        private bool? _tabsFromIndent;

        /// <summary>The value of the first of some attributes that the nearest style with any of them states.</summary>
        internal string? Read(XElement element, OdfStyleFamily family, params XName[] names) {
            foreach (XElement properties in PropertiesOf(element, family))
                foreach (XName name in names) if ((string?)properties.Attribute(name) is { } value) return value;
            return null;
        }

        internal XElement[] PropertiesOf(XElement element, OdfStyleFamily family) =>
            PropertiesOf((string?)element.Attribute(StyleAttribute(family)), family, document.GetPartPath(element));

        private XElement[] PropertiesOf(string? name, OdfStyleFamily family, string part) {
            var key = (family, part, name ?? string.Empty);
            if (_properties.TryGetValue(key, out XElement[]? known)) return known;
            OdfStyle? style = string.IsNullOrEmpty(name) ? null : document.Styles.FindInPart(family, name!, part);
            XName properties = OdfNamespaces.Style + (OdfStyleRepository.FamilyToken(family) + "-properties");
            known = document.Styles.ResolveWithDefault(style, family).Select(candidate => candidate.Element.Element(properties))
                .Where(found => found != null).Select(found => found!).ToArray();
            _properties.Add(key, known);
            return known;
        }

        private static XName StyleAttribute(OdfStyleFamily family) => family switch {
            OdfStyleFamily.Paragraph or OdfStyleFamily.Text => OdfNamespaces.Text + "style-name",
            OdfStyleFamily.Graphic => OdfNamespaces.Draw + "style-name",
            _ => OdfNamespaces.Table + "style-name"
        };

        /// <summary>The style of a paragraph itself, without those it is based on.</summary>
        internal OdfStyle? StyleOf(OdtParagraph paragraph) =>
            paragraph.StyleName is { Length: > 0 } name ? document.Styles.FindInPart(OdfStyleFamily.Paragraph, name, document.GetPartPath(paragraph.Element)) : null;

        /// <summary>The style with a name for people that a paragraph uses or that its own formatting is based on.</summary>
        internal OdfStyle? NamedStyleOf(OdtParagraph paragraph) {
            OdfStyle? style = StyleOf(paragraph);
            return style == null ? null : document.Styles.Resolve(style).FirstOrDefault(candidate => candidate.Element.Parent?.Name == OdfNamespaces.Office + "styles");
        }

        /// <summary>The style that the document itself has for headings of a level.</summary>
        internal OdfStyle? HeadingStyle(int level) =>
            document.Styles.FindInPart(OdfStyleFamily.Paragraph, "Heading_20_" + level.ToString(CultureInfo.InvariantCulture), "styles.xml");

        /// <summary>Whether the spaces between two paragraphs add up. Only the larger one counts otherwise.</summary>
        internal bool AddsParagraphSpacing => ReadSetting("AddParaTableSpacing") != "false";

        private string? ReadSetting(string name) => document.GetExistingXml("settings.xml")?.Descendants(OdfNamespaces.Config + "config-item")
            .FirstOrDefault(item => (string?)item.Attribute(OdfNamespaces.Config + "name") == name)?.Value;

        /// <summary>Whether tab stops count from the paragraph's indent. Programs that follow Word store that they do not.</summary>
        internal bool TabsFromIndent => _tabsFromIndent ??= ReadSetting("TabsRelativeToIndent") != "false";
    }

    /// <summary>A link that states no style looks the way programs show links; another one looks as it states.</summary>
    private static WordHyperlinkOptions LinkOptions(OdtHyperlink link, OdtImportContext context) =>
        new() { ApplyStyle = link.Element.DescendantsAndSelf().All(element => element.Attribute(OdfNamespaces.Text + "style-name") is not { } name ||
            context.Document.Styles.FindInPart(OdfStyleFamily.Text, name.Value, context.Document.GetPartPath(link.Element)) == null) };

    /// <summary>Points of a stated absolute length, or null for a missing, relative or unreasonable one.</summary>
    private static double? ReadPoints(string? value) =>
        OdfLength.ReadPoints(value) is double points && Math.Abs(points) <= 15840D ? points : null;

    private static string Twips(double points) => ((int)Math.Round(points * 20D)).ToString(CultureInfo.InvariantCulture);

    /// <summary>
    /// Replaces the look that a new Word document starts with by what the ODT states for all its text, so that nothing
    /// appears that the ODT does not have.
    /// </summary>
    private static void ApplyOdtDefaults(OdtImportContext context, WordDocument target) {
        OfficeXmlNode styles = WordRunFormatting.GetStylesRoot(target);
        OfficeXmlNode defaults = styles.WChild("docDefaults");
        WordXmlEdits.RemoveChild(defaults.WChild("pPrDefault").WChild("pPr"), "spacing");
        OfficeXmlNode run = defaults.WChild("rPrDefault").WChild("rPr");
        WordXmlEdits.RemoveChild(run, "color");
        DescribeFonts(context.Document, target);
        // ODF programs add up the space below a paragraph and that above the next one unless the file says otherwise.
        if (context.Styles.AddsParagraphSpacing) WordSettingsXml.EnsureChild(
            WordSettingsXml.EnsureChild(target.GetSettingsRoot(), "compat", WordSettingsXml.SettingsOrder), "doNotUseHTMLParagraphAutoSpacing", WordSettingsXml.CompatibilityOrder);
        OdfStyle? stated = context.Document.Styles.FindDefault(OdfStyleFamily.Paragraph);
        if (run.IsNone) return;
        int lists = 0, malformed = 0;
        // Without a stated font, ODF programs take a serif one and not that of new Word documents.
        if ((SelectOdfFontFamily(stated?.FontFamily, ref lists, ref malformed) ?? "Times New Roman") is { } family) {
            OfficeXmlNode fonts = WordXmlEdits.ReplaceChild(run, "rFonts", WRPrView.Order);
            foreach (string script in new[] { "ascii", "hAnsi", "eastAsia", "cs" }) fonts.SetAttribute(WordXml.W, script, family);
        }
        XElement? text = stated?.Element.Element(OdfNamespaces.Style + "text-properties");
        double? size = ReadPoints((string?)text?.Attribute(OdfNamespaces.Fo + "font-size")) ?? 12D;
        double? complex = ReadPoints((string?)text?.Attribute(OdfNamespaces.Style + "font-size-complex")) ?? size;
        if (size > 0D) WordXmlEdits.ReplaceChild(run, "sz", WRPrView.Order, Math.Round(size.Value * 2D).ToString(CultureInfo.InvariantCulture));
        if (complex > 0D) WordXmlEdits.ReplaceChild(run, "szCs", WRPrView.Order, Math.Round(complex.Value * 2D).ToString(CultureInfo.InvariantCulture));
        double? tab = ReadPoints((string?)stated?.Element.Element(OdfNamespaces.Style + "paragraph-properties")?.Attribute(OdfNamespaces.Style + "tab-stop-distance"));
        if (tab > 0D) target.Settings.DefaultTabStop = OfficeLength.Points(tab.Value);
    }

    // The fonts that ODF programs bring along have the letter widths of these. A generic name stands for any font of its kind.
    private static readonly Dictionary<string, (string Alternate, string Family)> SimilarFonts = new(StringComparer.OrdinalIgnoreCase) {
        ["Liberation Serif"] = ("Times New Roman", "roman"), ["Liberation Sans"] = ("Arial", "swiss"), ["Liberation Mono"] = ("Courier New", "modern"),
        ["Liberation Sans Narrow"] = ("Arial Narrow", "swiss"), ["Carlito"] = ("Calibri", "swiss"), ["Caladea"] = ("Cambria", "roman"),
        ["Nimbus Roman No9 L"] = ("Times New Roman", "roman"), ["Nimbus Sans L"] = ("Arial", "swiss"), ["Thorndale"] = ("Times New Roman", "roman"), ["Albany"] = ("Arial", "swiss"),
        ["serif"] = ("Times New Roman", "roman"), ["sans-serif"] = ("Arial", "swiss"), ["monospace"] = ("Courier New", "modern")
    };

    /// <summary>Describes the fonts of the ODT in Word's font table. Word draws an unknown font it knows nothing about with any other.</summary>
    private static void DescribeFonts(OdtDocument source, WordDocument target) {
        foreach (string part in new[] { "content.xml", "styles.xml" }) {
            foreach (XElement face in source.GetExistingXml(part)?.Root?.Element(OdfNamespaces.Office + "font-face-decls")?.Elements(OdfNamespaces.Style + "font-face").Take(1024)
                ?? Enumerable.Empty<XElement>()) {
                if ((string?)face.Attribute(OdfNamespaces.Style + "font-charset") == "x-symbol" ||
                    !OdfFontFamilySyntax.TryParse((string?)face.Attribute(OdfNamespaces.Svg + "font-family"), out OdfFontFamilySyntax? names)) continue;
                string? family = (string?)face.Attribute(OdfNamespaces.Style + "font-family-generic") switch {
                    "roman" => "roman", "swiss" or "system" => "swiss", "modern" => "modern", "script" => "script", "decorative" => "decorative", _ => null
                };
                bool known = SimilarFonts.TryGetValue(names!.PrimaryFamily, out (string Alternate, string Family) similar);
                target.DescribeFont(names.PrimaryFamily, known ? similar.Alternate : null, known ? similar.Family : family,
                    (string?)face.Attribute(OdfNamespaces.Style + "font-pitch") switch { "fixed" => "fixed", "variable" => "variable", _ => null });
            }
        }
        // Styles may name these without declaring them.
        foreach (KeyValuePair<string, (string Alternate, string Family)> font in SimilarFonts.Where(static font => font.Key.StartsWith("Liberation ", StringComparison.Ordinal)))
            if (source.Styles.Named.Concat(source.Styles.Automatic).Any(style => OdfFontFamilySyntax.TryParse(style.FontFamily, out OdfFontFamilySyntax? used) &&
                string.Equals(used!.PrimaryFamily, font.Key, StringComparison.OrdinalIgnoreCase))) target.DescribeFont(font.Key, font.Value.Alternate, font.Value.Family, null);
    }

    /// <summary>
    /// Gives a paragraph the Word style of the same name as its ODT style, which then looks like the ODT style. A heading
    /// takes the heading style of its level.
    /// </summary>
    private static void ApplyNamedStyle(OdtParagraph source, WordParagraph target, bool listItem, OdtImportContext context) {
        OdfStyle? named = context.Styles.NamedStyleOf(source);
        if (named == null && source.IsHeading && context.Styles.StyleOf(source) == null) {
            string id = target.StyleId!;
            int level = WordBuiltInStyleNames.GetHeadingLevel(id);
            named = context.Styles.HeadingStyle(level);
            if (named == null) {
                if (!context.WordStyles.ContainsValue(id)) {
                    context.WordStyles.Add("\nheading " + id, id);
                    OfficeXmlNode heading = FindWordStyle(context, id, null);
                    FillStyle(heading, null, context);
                    if (!context.HasSeveralHeadingStyles(level)) WriteDefaultHeading(heading, level);
                }
                if (!context.HasSeveralHeadingStyles(level)) return;
                // Other headings of the level have a style of their own and must not take on this look.
                string key = "\nplain " + id;
                if (!context.WordStyles.TryGetValue(key, out string? plain)) {
                    string name = "Heading " + level.ToString(CultureInfo.InvariantCulture) + " Default";
                    context.WordStyles.Add(key, plain = UniqueStyleId(name, context));
                    OfficeXmlNode style = FindWordStyle(context, plain, name);
                    style.SetAttribute(WordXml.W, "customStyle", "1");
                    WordXmlEdits.ReplaceChild(style, "basedOn", WStyleView.Order, id);
                    WriteDefaultHeading(style, level);
                }
                SetStyleId(target, plain);
                return;
            }
        }
        if (named == null) {
            // Text without a style looks like the document's defaults and not like Word's list style.
            if (listItem && context.Styles.StyleOf(source) != null) SetStyleId(target, null);
            return;
        }
        string display = (string?)named.Element.Attribute(OdfNamespaces.Style + "display-name") ?? named.Name;
        if (source.IsHeading) {
            string id = target.StyleId!;
            if (!context.WordStyles.ContainsValue(id)) {
                context.WordStyles.Add("\nheading " + id, id);
                int level = WordBuiltInStyleNames.GetHeadingLevel(id);
                bool own = WordBuiltInStyleNames.GetHeadingLevel(WordBuiltInStyleNames.GetId(display)) == level;
                FillStyle(FindWordStyle(context, id, null), own && !context.HasSeveralHeadingStyles(level) ? named : null, context);
            }
            return;
        }
        if (display.Equals("Standard", StringComparison.OrdinalIgnoreCase) || display.Equals("Default Paragraph Style", StringComparison.OrdinalIgnoreCase) ||
            display.Equals("Normal", StringComparison.OrdinalIgnoreCase)) {
            // Word's Normal is under all other text and styles, so the look of these goes to the paragraphs that use them.
            if (listItem) SetStyleId(target, null);
            return;
        }
        if (!context.WordStyles.TryGetValue(display, out string? styleId)) {
            string? builtIn = WordBuiltInStyleNames.GetId(display);
            // A paragraph that is no heading must not look like one in Word's outline, and Word uses some names for tables
            // or for text.
            if (WordBuiltInStyleNames.GetHeadingLevel(builtIn) > 0 || builtIn != null && WordBuiltInStyleNames.GetStyleType(builtIn) != "paragraph") {
                builtIn = null;
                display += " Text";
            }
            styleId = builtIn ?? UniqueStyleId(display, context);
            string? name = builtIn != null && WordBuiltInStyleNames.TryGetName(builtIn, out string known) ? known : display;
            OfficeXmlNode style = FindWordStyle(context, styleId, name);
            if (builtIn == null) style.SetAttribute(WordXml.W, "customStyle", "1");
            FillStyle(style, named, context);
            context.WordStyles.Add((string?)named.Element.Attribute(OdfNamespaces.Style + "display-name") ?? named.Name, styleId);
        }
        SetStyleId(target, styleId);
    }

    /// <summary>A heading that has no style, in a document without styles for headings, looks as LibreOffice draws it.</summary>
    private static void WriteDefaultHeading(OfficeXmlNode style, int level) {
        (double size, double before, double after) = level switch { 1 => (18D, 12D, 6D), 2 => (16D, 10D, 6D), 3 => (14D, 7D, 6D), 4 => (13.5D, 6D, 6D), 5 => (12D, 6D, 3D), _ => (12D, 3D, 3D) };
        OfficeXmlNode paragraph = style.GetOrAddChild(WordXml.W, "pPr", WStyleView.Order), run = style.GetOrAddChild(WordXml.W, "rPr", WStyleView.Order);
        WordXmlEdits.ReplaceChild(paragraph, "keepNext", WPPrView.Order);
        OfficeXmlNode spacing = WordXmlEdits.ReplaceChild(paragraph, "spacing", WPPrView.Order);
        spacing.SetAttribute(WordXml.W, "before", Twips(before));
        spacing.SetAttribute(WordXml.W, "after", Twips(after));
        OfficeXmlNode fonts = WordXmlEdits.ReplaceChild(run, "rFonts", WRPrView.Order);
        foreach (string script in new[] { "ascii", "hAnsi", "eastAsia", "cs" }) fonts.SetAttribute(WordXml.W, script, "Arial");
        WordXmlEdits.ReplaceChild(run, "b", WRPrView.Order);
        if (level is 4 or 6) WordXmlEdits.ReplaceChild(run, "i", WRPrView.Order);
        WordXmlEdits.ReplaceChild(run, "sz", WRPrView.Order, ((int)(size * 2D)).ToString(CultureInfo.InvariantCulture));
    }

    private static string UniqueStyleId(string display, OdtImportContext context) {
        string id = new(display.Where(character => character is >= 'a' and <= 'z' or >= 'A' and <= 'Z' or >= '0' and <= '9').ToArray());
        if (id.Length == 0) id = "Style";
        string unique = id;
        for (int number = 2; context.WordStyles.ContainsValue(unique) || WordBuiltInStyleNames.IsBuiltInId(unique) || FindStyleNode(context.Target, unique).Exists; number++)
            unique = id + number.ToString(CultureInfo.InvariantCulture);
        return unique;
    }

    private static void SetStyleId(WordParagraph target, string? id) {
        OfficeXmlNode properties = target.ParagraphNode.GetOrPrependChild(WordXml.W, "pPr");
        if (id == null) WordXmlEdits.RemoveChild(properties, "pStyle");
        else WordXmlEdits.ReplaceChild(properties, "pStyle", WPPrView.Order, id);
    }

    private static OfficeXmlNode FindStyleNode(WordDocument target, string id) {
        foreach (OfficeXmlNode style in WordRunFormatting.GetStylesRoot(target).Children(WordXml.W, "style"))
            if (style.WAttr("styleId") == id) return style;
        return default;
    }

    private static OfficeXmlNode FindWordStyle(OdtImportContext context, string id, string? name) {
        OfficeXmlNode style = FindStyleNode(context.Target, id);
        if (style.Exists) return style;
        OfficeXmlNode styles = WordRunFormatting.GetStylesRoot(context.Target);
        style = styles.Append(styles.CreateElement(WordXml.W, "style"));
        style.SetAttribute(WordXml.W, "type", "paragraph");
        style.SetAttribute(WordXml.W, "styleId", id);
        WordXmlEdits.ReplaceChild(style, "name", WStyleView.Order, name ?? id);
        WordXmlEdits.ReplaceChild(style, "basedOn", WStyleView.Order, "Normal");
        WordXmlEdits.ReplaceChild(style, "qFormat", WStyleView.Order);
        return style;
    }

    /// <summary>Makes a Word style look like an ODT style, or plain when there is none.</summary>
    private static void FillStyle(OfficeXmlNode style, OdfStyle? source, OdtImportContext context) {
        string? outline = style.WChild("pPr").WChild("outlineLvl").WVal();
        context.ForgetStyle(style.WAttr("styleId"));
        WordXmlEdits.RemoveChild(style, "pPr");
        WordXmlEdits.RemoveChild(style, "rPr");
        if (source != null) {
            // The same steps that format a paragraph directly format one that is only here to be read.
            var sample = new XElement(OdfNamespaces.Text + "p", new XAttribute(OdfNamespaces.Text + "style-name", source.Name));
            var paragraph = new OdtParagraph(context.Document, sample, "styles.xml");
            WordParagraph written = context.Target.AddParagraph();
            try {
                WordParagraph text = written.AddText("x");
                int lists = 0, malformed = 0;
                ApplyOdtParagraphTextFormatting(paragraph, text, ref lists, ref malformed);
                ApplyOdtParagraphFormatting(paragraph, written, context);
                Move(written.ParagraphNode.WChild("pPr"), "pPr", WPPrView.Order);
                Move(text.RunNode().WChild("rPr"), "rPr", WRPrView.Order);
            } finally {
                written.ParagraphNode.Remove();
            }
        }
        if (outline != null) WordXmlEdits.ReplaceChild(style.GetOrAddChild(WordXml.W, "pPr", WStyleView.Order), "outlineLvl", WPPrView.Order, outline);

        void Move(OfficeXmlNode properties, string name, OfficeXmlChildOrder order) {
            if (properties.IsNone) return;
            OfficeXmlNode target = style.GetOrAddChild(WordXml.W, name, WStyleView.Order);
            foreach (OfficeXmlNode child in properties.Children().ToList()) {
                if (child.LocalName is "pStyle" or "rPr" or "numPr" or "sectPr") continue;
                target.InsertOrdered(child.Clone(), order);
            }
        }
    }
}
