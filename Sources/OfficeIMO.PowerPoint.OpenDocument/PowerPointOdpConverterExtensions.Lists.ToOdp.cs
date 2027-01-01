using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.PowerPoint;

namespace OfficeIMO.PowerPoint.OpenDocument;

public static partial class PowerPointOdpConverterExtensions {
    /// <summary>The label of a list paragraph, as a list style describes it.</summary>
    private sealed record OdpListLabel(int Level, string? Format, string? Prefix, string? Suffix, string? Character,
        string? FontFamily, int SizePercent, OfficeColor? Color, double Width, OdpListPicture? Picture = null);

    /// <summary>Puts the list paragraphs of one text into lists. A PowerPoint paragraph only knows its level and label.</summary>
    private sealed class OdpListWriter {
        private readonly OdpDocument _document;
        private readonly Dictionary<(string Part, OdpListLabel Label, int Start), string> _styles;
        private readonly List<(XElement List, OdpListLabel? Label, int Number)> _open = new();

        internal OdpListWriter(OdpDocument document, Dictionary<(string, OdpListLabel, int), string> styles) {
            _document = document;
            _styles = styles;
        }

        internal void End() => _open.Clear();

        internal void Add(XElement paragraph, OdpListLabel label, int number) {
            while (_open.Count > label.Level) _open.RemoveAt(_open.Count - 1);
            if (_open.Count == label.Level) {
                (XElement list, OdpListLabel? last, int lastNumber) = _open[_open.Count - 1];
                if (label == last && (label.Format == null || number == lastNumber + 1)) {
                    paragraph.Remove();
                    list.Add(new XElement(OdfNamespaces.Text + "list-item", paragraph));
                    _open[_open.Count - 1] = (list, label, number);
                    return;
                }
                _open.RemoveAt(_open.Count - 1);
            }
            string style = GetStyle(_document.GetPartPath(paragraph), label, label.Format == null ? 1 : number);
            while (_open.Count < label.Level) {
                var list = new XElement(OdfNamespaces.Text + "list", new XAttribute(OdfNamespaces.Text + "style-name", style));
                if (_open.Count == 0) paragraph.AddBeforeSelf(list);
                else {
                    XElement parent = _open[_open.Count - 1].List;
                    if (parent.LastNode is not XElement item) parent.Add(item = new XElement(OdfNamespaces.Text + "list-item"));
                    item.Add(list);
                }
                _open.Add((list, null, 0));
            }
            paragraph.Remove();
            XElement target = _open[_open.Count - 1].List;
            target.Add(new XElement(OdfNamespaces.Text + "list-item", paragraph));
            _open[_open.Count - 1] = (target, label, number);
        }

        private string GetStyle(string part, OdpListLabel label, int start) {
            if (_styles.TryGetValue((part, label, start), out string? name)) return name;
            return _styles[(part, label, start)] = OdfListStyleStore.Add(_document, part,
                Enumerable.Range(1, label.Level).Select(level => CreateLevel(label, level, start)).ToArray());
        }

        private static XElement CreateLevel(OdpListLabel label, int level, int start) {
            if (label.Picture is { } picture) return CreateOdpPictureLevel(picture, level, label.Width);
            var result = new XElement(OdfNamespaces.Text + (label.Format == null ? "list-level-style-bullet" : "list-level-style-number"),
                new XAttribute(OdfNamespaces.Text + "level", level));
            if (label.Format == null) result.Add(new XAttribute(OdfNamespaces.Text + "bullet-char", label.Character!));
            else {
                result.Add(new XAttribute(OdfNamespaces.Style + "num-format", label.Format));
                if (label.Prefix != null) result.Add(new XAttribute(OdfNamespaces.Style + "num-prefix", label.Prefix));
                if (label.Suffix != null) result.Add(new XAttribute(OdfNamespaces.Style + "num-suffix", label.Suffix));
                // PowerPoint counts letters a to z, then aa, bb, cc.
                if (label.Format is "a" or "A") result.Add(new XAttribute(OdfNamespaces.Style + "num-letter-sync", "true"));
                if (start != 1) result.Add(new XAttribute(OdfNamespaces.Text + "start-value", start));
            }
            // The margin and indent of the paragraph say where the label and the text start. A space before the label would be added to them.
            result.Add(new XElement(OdfNamespaces.Style + "list-level-properties",
                new XAttribute(OdfNamespaces.Text + "space-before", "0pt"),
                new XAttribute(OdfNamespaces.Text + "min-label-width", OdfLength.From(OfficeLength.Points(label.Width)).ToString()!)));
            var text = new XElement(OdfNamespaces.Style + "text-properties",
                new XAttribute(OdfNamespaces.Fo + "font-size", label.SizePercent.ToString(CultureInfo.InvariantCulture) + "%"));
            if (label.FontFamily != null) text.Add(new XAttribute(OdfNamespaces.Fo + "font-family", label.FontFamily));
            if (label.Color is { } color) text.Add(new XAttribute(OdfNamespaces.Fo + "color", OdfColor.Format(color)!));
            result.Add(text);
            return result;
        }
    }

    /// <summary>Writes the margins, indent and spacing that the slide shows, wherever the presentation states them.</summary>
    private static void ApplyPowerPointParagraphSpacing(PowerPointEffectiveParagraphStyle source, double fontSize, OdpParagraph target, bool placeholder) {
        double left = source.LeftMarginPoints, first = source.FirstLineIndentPoints;
        double before = source.SpacingBeforePoints(fontSize, static points => points), after = source.SpacingAfterPoints(fontSize, static points => points);
        // A placeholder that says nothing takes the values of the program's own outline styles.
        if (placeholder || left != 0D) target.EnsureStyle().IndentStart = OfficeLength.Points(left);
        if (placeholder || first != 0D) target.EnsureStyle().FirstLineIndent = OfficeLength.Points(first);
        if (placeholder || source.RightMarginPoints != 0D) target.EnsureStyle().IndentEnd = OfficeLength.Points(source.RightMarginPoints);
        if (placeholder || before != 0D) target.EnsureStyle().SpacingBefore = OfficeLength.Points(before);
        if (placeholder || after != 0D) target.EnsureStyle().SpacingAfter = OfficeLength.Points(after);
    }

    private static OdpListLabel CreateOdpListLabel(PowerPointEffectiveParagraphStyle style, double fontSize, string? family, OfficeColor? color, out bool approximated) {
        int level = Math.Min(9, Math.Max(1, style.Level + 1));
        int percent = (int)Math.Round(style.BulletFontSize(fontSize) / fontSize * 100D);
        double width = Math.Max(0D, -style.FirstLineIndentPoints);
        approximated = false;
        if (!style.IsNumbered) return new OdpListLabel(level, null, null, null, style.BulletCharacter ?? "•", family, percent, color, width);
        string format = "1";
        string? prefix = null, suffix = ".";
        switch (style.NumberingScheme) {
            case PowerPointNumberingScheme.AlphaLowerCharacterParenBoth: format = "a"; prefix = "("; suffix = ")"; break;
            case PowerPointNumberingScheme.AlphaLowerCharacterParenR: format = "a"; suffix = ")"; break;
            case PowerPointNumberingScheme.AlphaLowerCharacterPeriod: format = "a"; break;
            case PowerPointNumberingScheme.AlphaUpperCharacterParenBoth: format = "A"; prefix = "("; suffix = ")"; break;
            case PowerPointNumberingScheme.AlphaUpperCharacterParenR: format = "A"; suffix = ")"; break;
            case PowerPointNumberingScheme.AlphaUpperCharacterPeriod: format = "A"; break;
            case PowerPointNumberingScheme.RomanLowerCharacterParenBoth: format = "i"; prefix = "("; suffix = ")"; break;
            case PowerPointNumberingScheme.RomanLowerCharacterParenR: format = "i"; suffix = ")"; break;
            case PowerPointNumberingScheme.RomanLowerCharacterPeriod: format = "i"; break;
            case PowerPointNumberingScheme.RomanUpperCharacterParenBoth: format = "I"; prefix = "("; suffix = ")"; break;
            case PowerPointNumberingScheme.RomanUpperCharacterParenR: format = "I"; suffix = ")"; break;
            case PowerPointNumberingScheme.RomanUpperCharacterPeriod: format = "I"; break;
            case PowerPointNumberingScheme.ArabicParenBoth: prefix = "("; suffix = ")"; break;
            case PowerPointNumberingScheme.ArabicParenR: suffix = ")"; break;
            case PowerPointNumberingScheme.ArabicPlain: suffix = null; break;
            case null or PowerPointNumberingScheme.ArabicPeriod: break;
            default: approximated = true; break;
        }
        return new OdpListLabel(level, format, prefix, suffix, null, family, percent, color, width);
    }

    /// <summary>The size of the first words, which a label follows, and the largest one, which the spacing follows.</summary>
    private static (double First, double Largest) ReadFontSizes(PowerPointParagraph paragraph, PowerPointTextBox? textBox) {
        PowerPointTextRun[] runs = paragraph.ShownInlineNodes.Where(static node => node.Run != null).Select(static node => node.Run!).ToArray();
        double[] sizes = runs.Select(run => run.FontSize?.ToPoints() ?? (textBox == null ? PowerPointEffectiveRunStyleResolver.Resolve(run, paragraph)
            : PowerPointEffectiveRunStyleResolver.Resolve(run, paragraph, PowerPointEffectiveRunStyleResolver.TextBoxListStyle(textBox),
                PowerPointEffectiveRunStyleResolver.TextBoxMasterStyle(textBox))).FontSizePoints ?? PowerPointTextDefaults.DefaultFontSizePoints)
            .Where(static size => size > 0D).DefaultIfEmpty(PowerPointTextDefaults.DefaultFontSizePoints).ToArray();
        return (sizes[0], sizes.Max());
    }

    /// <summary>The color that the label has of its own, or null when it has the one of the text.</summary>
    private static OfficeColor? ReadBulletColor(PowerPointParagraph paragraph, PowerPointTextBox? textBox) {
        if (textBox == null) return paragraph.PropertiesElement.Child(Drawing, "buClr").Child(Drawing, "srgbClr").Attribute("val") is { } value &&
            OfficeColor.TryParse("#" + value, out OfficeColor direct) ? direct : null;
        OfficeColor color = PowerPointEffectiveRunStyleResolver.ResolveBulletColorForExport(paragraph, textBox, OfficeColor.Transparent);
        return color.A == 0 ? null : color;
    }

    /// <summary>A list label has the size and color of its paragraph, not those of the words after it.</summary>
    private static void MatchLabelToText(OdpParagraph paragraph, OfficeColor? textColor) {
        OdpInlineNode[] words = paragraph.InlineNodes.Where(static node => node.Run != null || node.Hyperlink != null).ToArray();
        if (words.Length == 0) return;
        OfficeLength?[] sizes = words.Select(static node => node.Run != null ? node.Run.FontSize : node.Hyperlink!.FontSize).ToArray();
        if (sizes[0] is { } size && sizes.All(static item => item != null)) paragraph.FontSize = size;
        // The label of a link keeps the color of ordinary text.
        if (textColor is { } color && words.All(static node => (node.Run != null ? node.Run.Color : node.Hyperlink!.Color) != null)) paragraph.Color = ParseColor(color.ToRgbHex());
    }
}
