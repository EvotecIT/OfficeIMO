using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word.OpenDocument;

public static partial class WordOdtConverterExtensions {
    /// <summary>Keeps the place of a floating Word picture and how text flows around it.</summary>
    private static void WriteImageLayout(WordImage source, OdtImage target, OdtExportContext context) {
        if (source.WrapText is not { } wrapping || wrapping == WordTextWrapping.InLineWithText) return;
        XNamespace style = OdfNamespaces.Style, svg = OdfNamespaces.Svg;
        OfficeXmlNode horizontal = source.PositionNode(horizontal: true, required: false), vertical = source.PositionNode(horizontal: false, required: false);
        OfficeXmlNode anchor = horizontal.Parent;
        string? side = anchor.Child(WordXml.Wp, "wrapSquare").Attribute("wrapText") ?? anchor.Child(WordXml.Wp, "wrapTight").Attribute("wrapText") ??
            anchor.Child(WordXml.Wp, "wrapThrough").Attribute("wrapText");
        string wrap = wrapping switch {
            WordTextWrapping.TopAndBottom => "none",
            WordTextWrapping.BehindText or WordTextWrapping.InFrontOfText => "run-through",
            _ => side switch { "left" => "left", "right" => "right", "largest" => "biggest", _ => "parallel" }
        };
        double? left = source.HorizontalPositionOffset?.ToPoints(), top = source.VerticalPositionOffset?.ToPoints();
        string x = horizontal.ChildText(WordXml.Wp, "align") switch {
            "left" => "left", "center" => "center", "right" => "right", "inside" => "inside", "outside" => "outside", _ => "from-left"
        };
        string y = vertical.ChildText(WordXml.Wp, "align") switch { "top" => "top", "center" => "middle", "bottom" => "bottom", _ => "from-top" };
        if (x == "from-left") target.Element.SetAttributeValue(svg + "x", Points(left ?? 0D));
        if (y == "from-top") target.Element.SetAttributeValue(svg + "y", Points(top ?? 0D));
        context.SetStyle(target.Element, OdfStyleFamily.Graphic, "ofFrame",
            new XAttribute(style + "wrap", wrap),
            wrap == "run-through" ? new XAttribute(style + "run-through", wrapping == WordTextWrapping.BehindText ? "background" : "foreground") : null,
            new XAttribute(style + "horizontal-pos", x),
            new XAttribute(style + "horizontal-rel", horizontal.Attribute("relativeFrom") switch {
                "page" => "page", "margin" => "page-content", "leftMargin" => "page-start-margin", "rightMargin" => "page-end-margin", "character" => "char", _ => "paragraph"
            }),
            new XAttribute(style + "vertical-pos", y),
            new XAttribute(style + "vertical-rel", vertical.Attribute("relativeFrom") switch { "page" or "topMargin" => "page", "margin" => "page-content", _ => "paragraph" }),
            Gap("left", "distL"), Gap("right", "distR"), Gap("top", "distT"), Gap("bottom", "distB"));

        XAttribute? Gap(string name, string distance) => anchor.Int64Attribute(distance) is long emus and > 0 and < 20_000_000
            ? new XAttribute(OdfNamespaces.Fo + ("margin-" + name), Points(emus / 12700D)) : null;
    }

    /// <summary>The parts of a Word picture or text box that say where it is.</summary>
    private sealed record OdtFrameTarget(Action<WordTextWrapping> Wrap, Action<WordHorizontalRelativePosition> HorizontalFrom, Action<WordVerticalRelativePosition> VerticalFrom,
        Action<OfficeLength> Left, Action<OfficeLength> Top, Func<bool, OfficeXmlNode> Position);

    private static void ApplyImageLayout(OdtImage source, WordImage target, OdtImportContext context) =>
        ApplyFrameLayout(source.Element, new OdtFrameTarget(value => target.WrapText = value, value => target.HorizontalPositionRelativeFrom = value,
            value => target.VerticalPositionRelativeFrom = value, value => target.HorizontalPositionOffset = value, value => target.VerticalPositionOffset = value,
            horizontal => target.PositionNode(horizontal, required: true)), context);

    /// <summary>Lets a Word picture or text box float where the ODT frame floats. A frame that states no position stays in the line.</summary>
    private static void ApplyFrameLayout(XElement frame, OdtFrameTarget target, OdtImportContext context) {
        XNamespace style = OdfNamespaces.Style, svg = OdfNamespaces.Svg;
        string? kind = (string?)frame.Attribute(OdfNamespaces.Text + "anchor-type");
        string? x = Read("horizontal-pos"), y = Read("vertical-pos");
        if (kind is null or "as-char" || frame.Parent?.Name.Namespace == OdfNamespaces.Draw || x == null && y == null && frame.Attribute(svg + "x") == null) return;
        string? wrap = Read("wrap");
        target.Wrap(wrap switch {
            "run-through" => Read("run-through") == "background" ? WordTextWrapping.BehindText : WordTextWrapping.InFrontOfText,
            null or "none" => WordTextWrapping.TopAndBottom,
            _ => WordTextWrapping.Square
        });
        target.HorizontalFrom(Read("horizontal-rel") switch {
            _ when kind == "page" => WordHorizontalRelativePosition.Page,
            "page" => WordHorizontalRelativePosition.Page,
            "page-content" => WordHorizontalRelativePosition.Margin,
            "page-start-margin" => WordHorizontalRelativePosition.LeftMargin,
            "page-end-margin" => WordHorizontalRelativePosition.RightMargin,
            "char" => WordHorizontalRelativePosition.Character,
            _ => WordHorizontalRelativePosition.Column
        });
        WordVerticalRelativePosition verticalFrom = Read("vertical-rel") switch {
            _ when kind == "page" => WordVerticalRelativePosition.Page,
            "page" => WordVerticalRelativePosition.Page,
            "page-content" => WordVerticalRelativePosition.Margin,
            "line" => WordVerticalRelativePosition.Line,
            _ => WordVerticalRelativePosition.Paragraph
        };
        target.VerticalFrom(verticalFrom);
        Place(horizontal: true, x switch { "left" or "center" or "right" or "inside" or "outside" => x, _ => null }, svg + "x");
        // Word knows no top, middle or end of a paragraph; no distance is its top.
        bool page = verticalFrom is WordVerticalRelativePosition.Page or WordVerticalRelativePosition.Margin;
        Place(horizontal: false, y switch { "top" when page => "top", "middle" when page => "center", "bottom" when page => "bottom", _ => null }, svg + "y");
        OfficeXmlNode anchor = target.Position(true).Parent;
        // The picture keeps its own size and not a share of the page.
        foreach (OfficeXmlNode child in anchor.Children().ToList()) if (child.LocalName is "sizeRelH" or "sizeRelV") child.Remove();
        foreach ((string side, string distance) in new[] { ("left", "distL"), ("right", "distR"), ("top", "distT"), ("bottom", "distB") }) {
            double gap = ReadPoints(context.Styles.Read(frame, OdfStyleFamily.Graphic, OdfNamespaces.Fo + ("margin-" + side), OdfNamespaces.Fo + "margin")) ?? 0D;
            anchor.SetAttribute(distance, ((long)Math.Round(Math.Max(0D, Math.Min(gap, 1440D)) * 12700D)).ToString(CultureInfo.InvariantCulture));
        }

        string? Read(string name) => context.Styles.Read(frame, OdfStyleFamily.Graphic, style + name);

        void Place(bool horizontal, string? alignment, XName offset) {
            bool stated = horizontal || y is null or "from-top" or "middle" or "bottom" or "below";
            OfficeLength distance = OfficeLength.Points((stated ? ReadPoints((string?)frame.Attribute(offset)) : null) ?? 0D);
            if (horizontal) target.Left(distance); else target.Top(distance);
            if (alignment == null) return;
            OfficeXmlNode position = target.Position(horizontal);
            position.RemoveChildren(WordXml.Wp, "posOffset");
            position.Append(position.CreateElement(WordXml.Wp, "align")).SetInnerText(alignment);
        }
    }
}
