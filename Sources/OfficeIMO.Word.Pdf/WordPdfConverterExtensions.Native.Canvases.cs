using OfficeIMO.Drawing;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word.Pdf;

/// <summary>
/// A drawing canvas is drawn as the shape group it amounts to: its content keeps its place, size and order in one frame.
/// The paragraph's own readers offer a canvas as a single shape or text box, so the export reads through these instead.
/// </summary>
public static partial class WordPdfConverterExtensions {
    /// <summary>Whether an element is what a drawing's graphic data holds for a group (<c>wpg:wgp</c>) or a canvas (<c>wpc:wpc</c>).</summary>
    private static bool IsNativeShapeGroupElement(OfficeXmlNode node) =>
        node.LocalName == "wgp" && node.Is(WordXml.Wpg, "wgp") || node.LocalName == "wpc" && node.Is(WordXml.Wpc, "wpc");

    private static bool IsNativeCanvasDrawing(OfficeXmlNode drawing) =>
        drawing.Exists && GetNativeDrawingShapeGroup(drawing) is { Exists: true, LocalName: "wpc" };

    /// <summary>The shapes of a run that stand on their own.</summary>
    private static IEnumerable<WordShape> NativeShapes(this WordParagraph run) =>
        run.EnumerateShapes().Where(shape => !IsNativeCanvasDrawing(shape.DrawingNode()));

    private static WordShape? NativeShape(this WordParagraph run) => run.NativeShapes().FirstOrDefault();

    /// <summary>The text boxes of a run that stand on their own.</summary>
    private static IEnumerable<WordTextBox> NativeTextBoxes(this WordParagraph run) =>
        run.GetTextBoxes().Where(box => !IsNativeCanvasDrawing(box.DrawingNode()));

    private static WordTextBox? NativeTextBox(this WordParagraph run) => run.NativeTextBoxes().FirstOrDefault();

    /// <summary>The text boxes of a run that belong to a group or a canvas.</summary>
    private static IEnumerable<WordTextBox> NativeGroupTextBoxes(this WordParagraph run) =>
        run.GetGroupTextBoxes().Concat(run.GetTextBoxes().Where(box => IsNativeCanvasDrawing(box.DrawingNode())));

    private static bool HasNativeCanvas(WordParagraph run) =>
        run.EffectiveRunContentNodes().Any(child => child.IsW("drawing") && IsNativeCanvasDrawing(child));

    /// <summary>Whether a canvas draws its text itself, instead of leaving it to the run.</summary>
    private static bool DrawsNativeCanvasText(WordParagraph run, OfficeXmlNode drawing) =>
        drawing.Child(WordXml.Wp, "inline").IsNone || drawing.Ancestor(WordXml.W, "hdr").Exists || drawing.Ancestor(WordXml.W, "ftr").Exists ||
        IsNativePlainBodyParagraph(run) && run.GetBodySection() is { } section && !HasNativeMultipleColumns(section);

    /// <summary>
    /// Takes the text of a canvas out of a copy of run content, since the canvas draws it and the text of the run must not.
    /// A canvas in the line of text of a table cell or of several columns is drawn without its text, which then follows it.
    /// </summary>
    private static OfficeXmlNode WithoutNativeCanvasText(WordParagraph run, OfficeXmlNode content, OfficeXmlNode copy) {
        if (copy.IsW("drawing") && IsNativeCanvasDrawing(copy) && DrawsNativeCanvasText(run, content)) {
            foreach (OfficeXmlNode box in copy.DescendantElements(WordXml.Wps, "txbx").ToList()) box.Remove();
        }
        return copy;
    }

    /// <summary>
    /// The background and outline of a canvas as the rectangle that they amount to, which the canvas does not hold.
    /// A canvas with neither has a rectangle without paint, so that it still takes its room.
    /// </summary>
    private static OfficeXmlNode CreateNativeCanvasFrame(OfficeXmlNode canvas) {
        OfficeXmlNode background = canvas.Child(WordXml.Wpc, "bg"), whole = canvas.Child(WordXml.Wpc, "whole");
        OfficeXmlNode shape = canvas.CreateElement(WordXml.Wps, "wsp", "wps");
        shape.Append(shape.CreateElement(WordXml.Wps, "cNvSpPr", "wps"));
        OfficeXmlNode properties = shape.Append(shape.CreateElement(WordXml.Wps, "spPr", "wps"));
        properties.Append(properties.CreateElement(WordXml.A, "prstGeom")).SetAttribute("prst", "rect");
        OfficeXmlNode fill = background.Elements().FirstOrDefault(child => child.LocalName.EndsWith("Fill", StringComparison.Ordinal));
        properties.Append(fill.Exists ? fill.Clone() : properties.CreateElement(WordXml.A, "noFill"));
        OfficeXmlNode outline = whole.Child(WordXml.A, "ln");
        if (outline.Exists) properties.Append(outline.Clone());
        else properties.Append(properties.CreateElement(WordXml.A, "ln")).Append(properties.CreateElement(WordXml.A, "noFill"));
        return shape;
    }
}
