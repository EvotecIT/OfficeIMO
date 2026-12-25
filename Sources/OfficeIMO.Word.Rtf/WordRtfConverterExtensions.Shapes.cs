using System.Globalization;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word.Rtf;

public static partial class WordRtfConverterExtensions {
    /// <summary>Whether a shape shows words, which Word keeps in a text box.</summary>
    private static bool HasWordText(RtfShape shape) => ShapeNumber(shape, "fHidden") != 1 &&
        shape.TextBoxParagraphs.Any(paragraph => paragraph.Inlines.Any(inline => inline is not RtfRun run || run.Text.Length > 0));

    private static void AppendShape(WordParagraph paragraph, RtfShape shape, RtfDocument? rtfDocument, RtfWordNumberingPlan numbering) {
        if (!HasWordText(shape)) return;
        // Word allows no text box inside a note, a comment, a field result or another text box.
        List<OfficeXmlNode> ancestors = paragraph.Node().Ancestors().ToList();
        if (ancestors.Any(ancestor => ancestor.IsW("txbxContent")) ||
            !ancestors.Any(ancestor => ancestor.IsW("body") || ancestor.IsW("hdr") || ancestor.IsW("ftr"))) {
            AppendShapeLines(paragraph, shape, rtfDocument, numbering);
            return;
        }

        WordTextBox box = paragraph.AddTextBox(string.Empty, new WordTextBoxOptions { Wrapping = ToWordWrapping(shape) });
        OfficeXmlNode content = box.BoxContentNode;
        foreach (OfficeXmlNode child in content.Elements().ToList()) child.Remove();
        foreach (RtfParagraph source in shape.TextBoxParagraphs) {
            // Added before it is filled, so that a picture is stored with the header or body that holds the box.
            WordParagraph line = paragraph._document.ParagraphView(content.Append(content.CreateElement(WordXml.W, "p")));
            if (rtfDocument != null) ApplyParagraphFormatting(line, source, rtfDocument, numbering);
            AppendRuns(line, source, rtfDocument, numbering);
        }
        ApplyShapeFrame(shape, box);
    }

    private static void AppendShapeLines(WordParagraph paragraph, RtfShape shape, RtfDocument? rtfDocument, RtfWordNumberingPlan numbering) {
        bool startsLine = !paragraph.Node().Elements().Any(child => !child.IsW("pPr"));
        foreach (RtfParagraph source in shape.TextBoxParagraphs) {
            if (!startsLine) paragraph.AddBreak();
            startsLine = false;
            if (numbering.GetMarkerText(source) is { } marker) paragraph.AddText(marker);
            AppendRuns(paragraph, source, rtfDocument, numbering);
        }
        paragraph.AddBreak();
    }

    private static void ApplyShapeFrame(RtfShape shape, WordTextBox box) {
        int? left = ShapeInstruction(shape, "shpleft"), top = ShapeInstruction(shape, "shptop");
        long width = (long)(ShapeInstruction(shape, "shpright") ?? 0) - (left ?? 0), height = (long)(ShapeInstruction(shape, "shpbottom") ?? 0) - (top ?? 0);
        // Word pages are at most 22 inches, or 31680 twips, on a side.
        // A new text box is sized relative to the page, which would override the stated size.
        if (width is > 0 and <= 31680) {
            box.Width = OfficeLength.Points(width / 20D);
            box.RelativeWidthPercentage = 0;
        }
        if (height is > 0 and <= 31680) {
            box.Height = OfficeLength.Points(height / 20D);
            box.RelativeHeightPercentage = 0;
            if (ShapeNumber(shape, "fFitShapeToText") != 1) box.AutoFit = WordTextBoxAutoFitType.NoAutoFit;
        }
        if (left is >= -31680 and <= 31680) {
            box.HorizontalPositionRelativeFrom = ShapeNumber(shape, "posrelh") switch {
                0 => WordHorizontalRelativePosition.Margin,
                1 => WordHorizontalRelativePosition.Page,
                2 or 3 => WordHorizontalRelativePosition.Column,
                _ => HasShapeInstruction(shape, "shpbxpage") ? WordHorizontalRelativePosition.Page
                    : HasShapeInstruction(shape, "shpbxmargin") ? WordHorizontalRelativePosition.Margin : WordHorizontalRelativePosition.Column
            };
            box.HorizontalPositionOffset = OfficeLength.Points(left.Value / 20D);
        }
        if (top is >= -31680 and <= 31680) {
            box.VerticalPositionRelativeFrom = ShapeNumber(shape, "posrelv") switch {
                0 => WordVerticalRelativePosition.Margin,
                1 => WordVerticalRelativePosition.Page,
                2 or 3 => WordVerticalRelativePosition.Paragraph,
                _ => HasShapeInstruction(shape, "shpbypage") ? WordVerticalRelativePosition.Page
                    : HasShapeInstruction(shape, "shpbymargin") ? WordVerticalRelativePosition.Margin : WordVerticalRelativePosition.Paragraph
            };
            box.VerticalPositionOffset = OfficeLength.Points(top.Value / 20D);
        }
        // Colors are stored as blue, green and red from the highest byte down.
        if (ShapeNumber(shape, "fillColor") is { } color && ShapeNumber(shape, "fFilled") != 0)
            box.FillColor = OfficeColor.FromRgb((byte)color, (byte)(color >> 8), (byte)(color >> 16));
    }

    private static WordTextWrapping ToWordWrapping(RtfShape shape) => ShapeInstruction(shape, "shpwr") switch {
        1 => WordTextWrapping.TopAndBottom,
        3 => ShapeInstruction(shape, "shpfblwtxt") == 1 ? WordTextWrapping.BehindText : WordTextWrapping.InFrontOfText,
        4 => WordTextWrapping.Tight,
        5 => WordTextWrapping.Through,
        _ => WordTextWrapping.Square
    };

    private static bool HasShapeInstruction(RtfShape shape, string name) => shape.Instructions.Any(instruction => instruction.Name == name);

    private static int? ShapeInstruction(RtfShape shape, string name) => shape.Instructions.LastOrDefault(instruction => instruction.Name == name)?.Parameter;

    private static int? ShapeNumber(RtfShape shape, string name) =>
        int.TryParse(shape.Properties.LastOrDefault(property => property.Name == name)?.Value, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out int value) ? value : null;
}
