using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using OfficeIMO.OpenDocument;
using OfficeIMO.Word;

namespace OfficeIMO.Word.OpenDocument;

public static partial class WordOdtConverterExtensions {
    private static int ApplyOdtParagraphFormatting(OdtParagraph source, WordParagraph target, OdtImportContext context) {
        int unsupported = 0;
        OdtStyleReader styles = context.Styles;
        switch (source.Alignment) {
            case OfficeAlignment.Start: target.Alignment = OfficeAlignment.Start; break;
            // Word turns left and right around in right-to-left paragraphs.
            case OfficeAlignment.Left: target.Alignment = source.RightToLeft == true ? OfficeAlignment.Right : OfficeAlignment.Left; break;
            case OfficeAlignment.Center: target.Alignment = OfficeAlignment.Center; break;
            case OfficeAlignment.Right: target.Alignment = source.RightToLeft == true ? OfficeAlignment.Left : OfficeAlignment.Right; break;
            case OfficeAlignment.End: target.Alignment = OfficeAlignment.End; break;
            case OfficeAlignment.Justify: target.Alignment = OfficeAlignment.Justify; break;
            case OfficeAlignment.Distribute: target.Alignment = OfficeAlignment.Distribute; break;
        }
        target.RightToLeft = source.RightToLeft;
        // The indent of a list item comes from the list unless the paragraph's own style states another.
        XElement? own = styles.StyleOf(source)?.Element.Element(OdfNamespaces.Style + "paragraph-properties");
        bool listItem = target.IsListItem;
        if (source.IndentStartValue.HasValue && (!listItem || own?.Attribute(OdfNamespaces.Fo + "margin-left") != null)) {
            if (source.IndentStartValue.Value.TryToPoints(out double points)) target.IndentStart = global::OfficeIMO.OfficeLength.Points(points); else unsupported++;
        }
        if (source.IndentEndValue.HasValue) {
            if (source.IndentEndValue.Value.TryToPoints(out double points)) target.IndentEnd = global::OfficeIMO.OfficeLength.Points(points); else unsupported++;
        }
        if (source.FirstLineIndentValue.HasValue && (!listItem || own?.Attribute(OdfNamespaces.Fo + "text-indent") != null)) {
            if (!source.FirstLineIndentValue.Value.TryToPoints(out double points)) unsupported++;
            // Word keeps a first line that starts left of the others as a hanging indent.
            else if (points < 0D) target.HangingIndent = OfficeLength.Points(-points);
            else target.FirstLineIndent = OfficeLength.Points(points);
        }
        if (source.SpacingBeforeValue.HasValue) {
            if (source.SpacingBeforeValue.Value.TryToPoints(out double points)) target.SpacingBefore = global::OfficeIMO.OfficeLength.Points(points); else unsupported++;
        }
        if (source.SpacingAfterValue.HasValue) {
            if (source.SpacingAfterValue.Value.TryToPoints(out double points)) target.SpacingAfter = global::OfficeIMO.OfficeLength.Points(points); else unsupported++;
        }
        unsupported += ApplyOdtLineSpacing(source.LineSpacing, target);
        if (source.BackgroundColor.HasValue) target.ShadingFillValue = source.BackgroundColor.Value.ToString();
        else if (context.PropertiesOfStyle(target.StyleId).WChild("shd").Exists)
            WordXmlEdits.ReplaceChild(target.ParagraphNode.GetOrPrependChild(WordXml.W, "pPr"), "shd", WPPrView.Order, "clear").SetAttribute(WordXml.W, "fill", "auto");
        ApplyPagination(source, target, styles);
        ApplyParagraphBorders(source, target, context);
        ApplyTabStops(source, target, context);
        return unsupported;
    }

    private static void ApplyPagination(OdtParagraph source, WordParagraph target, OdtStyleReader styles) {
        XNamespace fo = OdfNamespaces.Fo;
        if (Read(fo + "keep-with-next") is { } next) target.KeepWithNext = next == "always";
        if (Read(fo + "keep-together") is { } together) target.KeepLinesTogether = together == "always";
        string? widows = Read(fo + "widows"), orphans = Read(fo + "orphans");
        if (widows != null || orphans != null) target.AvoidWidowAndOrphan = widows is not (null or "0" or "1") || orphans is not (null or "0" or "1");
        if (Read(OdfNamespaces.Style + "contextual-spacing") is { } contextual) target.ContextualSpacing = contextual == "true";

        string? Read(XName name) => styles.Read(source.Element, OdfStyleFamily.Paragraph, name);
    }

    private static void ApplyParagraphBorders(OdtParagraph source, WordParagraph target, OdtImportContext context) {
        OdtStyleReader styles = context.Styles;
        XNamespace fo = OdfNamespaces.Fo;
        OfficeXmlNode borders = default;
        foreach (string side in new[] { "top", "left", "bottom", "right" }) {
            if (OdfBorder.Parse(styles.Read(source.Element, OdfStyleFamily.Paragraph, fo + ("border-" + side), fo + "border")) is not { } border) continue;
            // A side without a line only needs to be stated when the paragraph's Word style has one.
            bool hidden = border.Width.ToPoints() <= 0D;
            if (hidden && !context.PropertiesOfStyle(target.StyleId).WChild("pBdr").WChild(side).Exists) continue;
            if (borders.IsNone) borders = WordXmlEdits.ReplaceChild(target.ParagraphNode.GetOrPrependChild(WordXml.W, "pPr"), "pBdr", WPPrView.Order);
            OfficeXmlNode line = borders.Append(borders.CreateElement(WordXml.W, side));
            if (hidden) line.SetAttribute(WordXml.W, "val", "nil");
            else WriteWordBorder(line, border,
                ReadPoints(styles.Read(source.Element, OdfStyleFamily.Paragraph, fo + ("padding-" + side), fo + "padding")) ?? 0D);
        }
    }

    private static void ApplyTabStops(OdtParagraph source, WordParagraph target, OdtImportContext context) {
        OdtStyleReader styles = context.Styles;
        XNamespace style = OdfNamespaces.Style;
        XElement? stops = styles.PropertiesOf(source.Element, OdfStyleFamily.Paragraph).Select(properties => properties.Element(style + "tab-stops")).FirstOrDefault(found => found != null);
        if (stops == null) return;
        // An ODT style replaces the stops of the style it is based on, while Word adds them up.
        var inherited = new HashSet<int>(context.PropertiesOfStyle(target.StyleId).WChild("tabs").WElements("tab").Where(tab => tab.WVal() != "clear")
            .Select(tab => tab.WInt32("pos")).Where(position => position.HasValue).Select(position => position!.Value));
        double indent = styles.TabsFromIndent && source.IndentStartValue?.TryToPoints(out double left) == true ? left : 0D;
        foreach (XElement stop in stops.Elements(style + "tab-stop").Take(64)) {
            if (ReadPoints((string?)stop.Attribute(style + "position")) is not double position) continue;
            int twips = (int)Math.Round((position + indent) * 20D);
            inherited.Remove(twips);
            string? leader = (string?)stop.Attribute(style + "leader-text");
            string? line = (string?)stop.Attribute(style + "leader-style");
            target.AddTabStop(OfficeLength.Points(twips / 20D), (string?)stop.Attribute(style + "type") switch {
                "center" => WordTabAlignment.Center,
                "right" => WordTabAlignment.Right,
                "char" => WordTabAlignment.Decimal,
                _ => WordTabAlignment.Left
            }, line is null or "none" ? null : leader switch {
                "-" => WordTabLeader.Hyphen,
                "_" => WordTabLeader.Underscore,
                "\u00B7" => WordTabLeader.MiddleDot,
                _ => line == "solid" ? WordTabLeader.Underscore : WordTabLeader.Dot
            });
        }
        foreach (int position in inherited) target.AddTabStop(OfficeLength.Points(position / 20D), WordTabAlignment.Clear);
    }

    private static int ApplyOdtLineSpacing(OfficeLineSpacing? lineSpacing, WordParagraph target) {
        if (lineSpacing is not OfficeLineSpacing spacing) return 0;
        switch (spacing.Rule) {
            case OfficeLineSpacingRule.Multiple:
                double multiple = spacing.MultipleValue!.Value;
                if (multiple <= 0D || multiple > int.MaxValue / 240D) return 1;
                target.LineSpacing = OfficeLineSpacing.Multiple(multiple);
                return 0;
            case var _ when !TryPoints(spacing.Height!.Value, out _):
                return 1;
            case OfficeLineSpacingRule.Exact:
                target.LineSpacing = OfficeLineSpacing.Exact(spacing.Height!.Value);
                return 0;
            default:
                target.LineSpacing = OfficeLineSpacing.AtLeast(spacing.Height!.Value);
                return 0;
        }
    }

}
