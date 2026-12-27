using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.OpenDocument;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word.OpenDocument;

public static partial class WordOdtConverterExtensions {
    /// <summary>Numbers the headings of an ODT whose outline shows numbers, which its text does not hold.</summary>
    private sealed class OdtOutlineNumbering {
        private readonly OdtImportContext _context;
        private readonly Dictionary<int, XElement> _levels;
        private WordList? _list;

        private OdtOutlineNumbering(OdtImportContext context, Dictionary<int, XElement> levels) {
            _context = context;
            _levels = levels;
        }

        internal static OdtOutlineNumbering? Read(OdtImportContext context) {
            XElement? outline = context.Document.GetExistingXml("styles.xml")?.Root?.Element(OdfNamespaces.Office + "styles")?.Element(OdfNamespaces.Text + "outline-style");
            if (outline == null) return null;
            var levels = new Dictionary<int, XElement>();
            foreach (XElement level in outline.Elements(OdfNamespaces.Text + "outline-level-style"))
                if (int.TryParse((string?)level.Attribute(OdfNamespaces.Text + "level"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int number) &&
                    number is >= 1 and <= 9 && !levels.ContainsKey(number)) levels.Add(number, level);
            return levels.Values.Any(level => !string.IsNullOrEmpty((string?)level.Attribute(OdfNamespaces.Style + "num-format"))) ? new(context, levels) : null;
        }

        /// <summary>The Word paragraph for a numbered heading, or null for text without a number.</summary>
        internal WordParagraph? AddHeading(OdtParagraph source, OdtWordTarget target) {
            if (!source.IsHeading || source.HeadingLevel is not int level || !_levels.TryGetValue(level, out XElement? definition)) return null;
            if (string.IsNullOrEmpty((string?)definition.Attribute(OdfNamespaces.Style + "num-format")) ||
                (string?)source.Element.Attribute(OdfNamespaces.Text + "is-list-header") == "true" ||
                _context.Styles.StyleOf(source)?.Element.Attribute(OdfNamespaces.Style + "list-style-name") is { Value.Length: 0 }) return null;
            _list ??= CreateList(target);
            if ((string?)source.Element.Attribute(OdfNamespaces.Text + "restart-numbering") is "true" or "1")
                _context.Report.Add("list-numbering", OdfConversionMappingStatus.Approximated, 1, "A heading that restarts its number continues the numbers of the headings before it.");
            WordParagraph heading = _list.AddItem(null, level - 1);
            target.AppendItem(heading);
            return heading;
        }

        private WordList CreateList(OdtWordTarget target) {
            WordList list = target.AddList(WordListStyle.Numbered);
            foreach (WordListLevel level in list.Numbering.Levels) {
                if (!_levels.TryGetValue(level.LevelIndex + 1, out XElement? definition)) continue;
                level.NumberFormat = MapNumberFormat((string?)definition.Attribute(OdfNamespaces.Style + "num-format"));
                level.LevelText = (string?)definition.Attribute(OdfNamespaces.Style + "num-prefix") + string.Join(".", CountersOf(level.LevelIndex + 1, definition)) +
                    (string?)definition.Attribute(OdfNamespaces.Style + "num-suffix");
                if (int.TryParse((string?)definition.Attribute(OdfNamespaces.Text + "start-value"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int start) && start >= 0) level.StartNumberingValue = start;
                ApplyLevelLayout(definition, level);
            }
            return list;
        }

        // A level shows its own number after those of outer levels, without the levels that have none.
        private IEnumerable<string> CountersOf(int level, XElement definition) {
            if (!int.TryParse((string?)definition.Attribute(OdfNamespaces.Text + "display-levels"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int shown) || shown < 1) shown = 1;
            for (int outer = Math.Max(1, level - shown + 1); outer <= level; outer++)
                if (_levels.TryGetValue(outer, out XElement? other) && !string.IsNullOrEmpty((string?)other.Attribute(OdfNamespaces.Style + "num-format")))
                    yield return "%" + outer.ToString(CultureInfo.InvariantCulture);
        }

        private static WordNumberFormat MapNumberFormat(string? format) => format switch {
            "A" => WordNumberFormat.UpperLetter,
            "a" => WordNumberFormat.LowerLetter,
            "I" => WordNumberFormat.UpperRoman,
            "i" => WordNumberFormat.LowerRoman,
            null or "" => WordNumberFormat.None,
            _ => WordNumberFormat.Decimal
        };
    }

    /// <summary>Places the label and text of a Word list level where the ODT level has them.</summary>
    private static void ApplyLevelLayout(XElement source, WordListLevel target) {
        XNamespace text = OdfNamespaces.Text, fo = OdfNamespaces.Fo;
        XElement? properties = source.Element(OdfNamespaces.Style + "list-level-properties");
        if (properties == null) return;
        double left, first;
        XElement? alignment = properties.Element(OdfNamespaces.Style + "list-level-label-alignment");
        if (alignment != null) {
            left = ReadPoints((string?)alignment.Attribute(fo + "margin-left")) ?? 0D;
            first = ReadPoints((string?)alignment.Attribute(fo + "text-indent")) ?? 0D;
            target.LevelSuffix = (string?)alignment.Attribute(text + "label-followed-by") switch {
                "space" => WordListLevelSuffix.Space,
                "nothing" => WordListLevelSuffix.Nothing,
                _ => WordListLevelSuffix.Tab
            };
        } else {
            double? width = ReadPoints((string?)properties.Attribute(text + "min-label-width")), before = ReadPoints((string?)properties.Attribute(text + "space-before"));
            if (width == null && before == null) return;
            left = (before ?? 0D) + (width ?? 0D);
            first = -(width ?? 0D);
        }
        target.IndentStart = OfficeLength.Points(left);
        target.HangingIndent = OfficeLength.Points(Math.Max(0D, -first));
        if (first > 0D) {
            OfficeXmlNode indent = target.Node.WChild("pPr").WChild("ind");
            indent.RemoveAttribute(WordXml.W, "hanging");
            indent.SetAttribute(WordXml.W, "firstLine", Twips(first));
        }
    }

    /// <summary>Shows the bullet of an ODT list level in the font that has it.</summary>
    private static void ApplyBullet(XElement source, WordListLevel target, OdtDocument document) {
        string? bullet = (string?)source.Attribute(OdfNamespaces.Text + "bullet-char");
        if (string.IsNullOrEmpty(bullet)) return;
        XElement? properties = source.Element(OdfNamespaces.Style + "text-properties");
        string? face = (string?)properties?.Attribute(OdfNamespaces.Style + "font-name");
        // The name refers to a declaration, which has the name of the font itself.
        string? font = document.Styles.ResolveFontFaceFamily(face, document.GetPartPath(source)) ?? face ?? (string?)properties?.Attribute(OdfNamespaces.Fo + "font-family");
        // The usual bullet, the way Word writes it.
        // LibreOffice and older programs keep a round bullet at U+F095 of their symbol font.
        if (bullet is "\u2022" or "\uF095" || bullet == "\uF0B7" && font?.IndexOf("dings", StringComparison.OrdinalIgnoreCase) is not >= 0) {
            bullet = "\uF0B7";
            font = "Symbol";
        }
        // The square bullet of that font has a code that no other font knows.
        if (bullet == "\uE00A") bullet = "\u25A0";
        bool symbol = bullet![0] is >= '\uE000' and <= '\uF8FF';
        if (symbol && string.IsNullOrEmpty(font)) return;
        target.LevelText = bullet;
        OfficeXmlNode run = target.Node.GetOrAddChild(WordXml.W, "rPr", WLvlView.Order);
        WordXmlEdits.RemoveChild(run, "rFonts");
        // Another character is in most fonts, while Word's own bullet font shows it as a different sign.
        string family = symbol ? font!.Trim('\'', '"') : "Arial";
        OfficeXmlNode fonts = WordXmlEdits.ReplaceChild(run, "rFonts", WRPrView.Order);
        foreach (string script in new[] { "ascii", "hAnsi", "cs" }) fonts.SetAttribute(WordXml.W, script, family);
        fonts.SetAttribute(WordXml.W, "hint", "default");
    }
}
