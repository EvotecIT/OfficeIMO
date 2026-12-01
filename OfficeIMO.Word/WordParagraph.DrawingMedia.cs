using DocumentFormat.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using DocumentFormat.OpenXml.Drawing;
using DocumentFormat.OpenXml.Wordprocessing;
using WordDrawing = DocumentFormat.OpenXml.Wordprocessing.Drawing;
using System.Text;
using Break = DocumentFormat.OpenXml.Wordprocessing.Break;
using Hyperlink = DocumentFormat.OpenXml.Wordprocessing.Hyperlink;
using OfficeMath = DocumentFormat.OpenXml.Math.OfficeMath;
using Ovml = DocumentFormat.OpenXml.Vml.Office;
using Paragraph = DocumentFormat.OpenXml.Wordprocessing.Paragraph;
using ParagraphProperties = DocumentFormat.OpenXml.Wordprocessing.ParagraphProperties;
using Run = DocumentFormat.OpenXml.Wordprocessing.Run;
using RunProperties = DocumentFormat.OpenXml.Wordprocessing.RunProperties;
using SdtContentPicture = DocumentFormat.OpenXml.Wordprocessing.SdtContentPicture;
using TabStop = DocumentFormat.OpenXml.Wordprocessing.TabStop;
using Text = DocumentFormat.OpenXml.Wordprocessing.Text;
using V = DocumentFormat.OpenXml.Vml;
using W15 = DocumentFormat.OpenXml.Office2013.Word;
using Wps = DocumentFormat.OpenXml.Office2010.Word.DrawingShape;
using Wpg = DocumentFormat.OpenXml.Office2010.Word.DrawingGroup;

namespace OfficeIMO.Word {
    public partial class WordParagraph {
        /// <summary>
        /// Gets the first independent image associated with this run, if any. Group-owned images remain part of their group.
        /// </summary>
        public WordImage? Image {
            get => EnumerateImages().FirstOrDefault();
        }

        /// <summary>Enumerates independent DrawingML or VML images represented by this run.</summary>
        internal IEnumerable<WordImage> EnumerateImages() {
            OfficeXmlNode run = InlineRunNode;
            if (run.IsNone) yield break;
            OfficeXmlNode[] content = GraphicContent(run).ToArray();
            foreach (OfficeXmlNode drawing in content) {
                if (!drawing.Is(WordXml.W, "drawing") || drawing.Ancestor(WordXml.W, "r") != run || !WordImage.ContainsPicture(drawing)) continue;
                yield return new WordImage(this, drawing);
            }
            foreach (OfficeXmlNode shape in content) {
                if (!shape.Is(WordXml.V, "shape") || shape.Ancestor(WordXml.W, "r") != run || shape.Child(WordXml.V, "imagedata").IsNone ||
                    !shape.AncestorOrSelf(WordXml.V, "group").IsNone) continue;
                yield return new WordImage(this, shape);
            }
        }

        private IEnumerable<OfficeXmlNode> GraphicContent(OfficeXmlNode run) {
            IEnumerable<OfficeXmlNode> children = VisibleRunSourceChildren ?? run.Elements();
            foreach (OfficeXmlNode child in children) {
                if (child.LocalName == "extLst" || !WordXml.IsWordStoryMarkup(child)) continue;
                if (!child.Is(WordXml.Mc, "AlternateContent")) yield return child;
                foreach (OfficeXmlNode nested in WordStoryContent.Descendants(child)) yield return nested;
            }
        }

        /// <summary>
        /// Enumerates direct run content while selecting the active markup-compatibility branch.
        /// </summary>
        internal IEnumerable<DocumentFormat.OpenXml.OpenXmlElement> EnumerateEffectiveRunContent() {
            foreach (OpenXmlElement child in VisibleSourceRunChildren()) {
                if (child is not AlternateContent alternateContent) {
                    yield return child;
                    continue;
                }

                DocumentFormat.OpenXml.OpenXmlCompositeElement? branch =
                    WordAlternateContentResolver.SelectBranch(alternateContent);
                if (branch == null) continue;
                foreach (DocumentFormat.OpenXml.OpenXmlElement branchChild in branch.ChildElements) {
                    yield return branchChild;
                }
            }
        }

        // Images, text boxes and shapes all come from a DrawingML drawing or a VML shape, text box or primitive
        // under the run's visible children, so a run without any of them has none in any markup-compatibility
        // branch. Most runs hold only text, and this answers for them without enumerating their content.
        private bool HasGraphicCandidate() {
            foreach (OpenXmlElement child in VisibleSourceRunChildren()) {
                if (WordElementWalker.SubtreeContains(child, static element => element is WordDrawing
                        or V.Shape or V.TextBox or V.Rectangle or V.RoundRectangle or V.Oval or V.Line or V.PolyLine)) return true;
            }
            return false;
        }

        private IEnumerable<OpenXmlElement> VisibleSourceRunChildren() =>
            VisibleRunSourceChildren == null ? (IEnumerable<OpenXmlElement>?)_run?.ChildElements ?? Array.Empty<OpenXmlElement>()
                : VisibleRunSourceChildren.Select(node => node.SdkElement).OfType<OpenXmlElement>();

        private IEnumerable<T> VisibleSourceRunDescendants<T>() where T : OpenXmlElement =>
            VisibleSourceRunChildren().SelectMany(child =>
                child is T direct ? new[] { direct } : child.Descendants<T>());

        /// <summary>
        /// Gets the embedded object associated with this run, if any.
        /// </summary>
        public WordEmbeddedObject? EmbeddedObject {
            get {
                if (_run != null) {
                    var ole = VisibleSourceRunDescendants<Ovml.OleObject>().FirstOrDefault();
                    if (ole != null) {
                        return new WordEmbeddedObject(_document, _run);
                    }
                }
                return null;
            }
        }

        /// <summary>
        /// Gets the chart contained in this paragraph, if present.
        /// </summary>
        public WordChart? Chart => EnumerateCharts().FirstOrDefault();

        /// <summary>Yields a chart for every chart drawing in this run, in document order.</summary>
        /// <remarks>An inline content control, hyperlink or field yields the charts inside it.</remarks>
        internal IEnumerable<WordChart> EnumerateCharts() {
            if (_run is null) {
                OpenXmlElement? wrapper = (OpenXmlElement?)_stdRun ?? (OpenXmlElement?)_hyperlink ?? _simpleField;
                IEnumerable<OpenXmlElement>? content = wrapper?.ChildElements ?? (IEnumerable<OpenXmlElement>?)_runs;
                if (content != null) {
                    foreach (WordChart chart in _document.CollectCharts(content)) yield return chart;
                }
                yield break;
            }
            if (!HasGraphicCandidate()) yield break;
            foreach (WordDrawing drawing in EnumerateEffectiveRunContent().OfType<WordDrawing>()) {
                if (DrawingOwnsChart(drawing)) {
                    yield return new WordChart(_document, this, drawing);
                }
            }
        }

        internal static bool DrawingOwnsChart(WordDrawing drawing) =>
            drawing.Descendants<DocumentFormat.OpenXml.Drawing.Charts.ChartReference>().Any(reference =>
                ReferenceEquals(reference.Ancestors<WordDrawing>().FirstOrDefault(), drawing));

        internal bool HasSmartArtDrawing() {
            OfficeXmlNode run = InlineRunNode;
            if (run.IsNone) return false;
            OfficeXmlNode drawing = DirectGraphicContent(run).FirstOrDefault(child => child.IsW("drawing"));
            OfficeXmlNode data = drawing.DescendantElements(WordXml.A, "graphicData").FirstOrDefault();
            return data.Attribute("uri") == WordSmartArt.DiagramGraphicDataUri;
        }

        /// <summary>
        /// Gets the SmartArt diagram contained in this paragraph, if present.
        /// </summary>
        public WordSmartArt? SmartArt {
            get {
                if (_run is not null) {
                    var drawing = VisibleSourceRunChildren().OfType<WordDrawing>().FirstOrDefault();
                    if (drawing is not null) {
                        var data = drawing.Descendants<GraphicData>().FirstOrDefault();
                        if (data is not null && data.Uri == "http://schemas.openxmlformats.org/drawingml/2006/diagram") {
                            return new WordSmartArt(_document, this, OfficeIMO.OpenXml.Internal.OfficeXmlNode.FromSdk(drawing));
                        }
                    }
                }
                return null;
            }
        }
        /// <summary>
        /// Gets a value indicating whether an image is found in the paragraph.
        /// </summary>
        public bool IsImage => Image is not null;

        /// <summary>
        /// Gets a value indicating whether the paragraph has an embedded object.
        /// </summary>
        public bool IsEmbeddedObject => EmbeddedObject is not null;
        /// <summary>
        /// Gets a value indicating whether a chart is associated with the paragraph.
        /// </summary>
        public bool IsChart => Chart is not null;

        /// <summary>
        /// Gets a value indicating whether SmartArt is present in the paragraph.
        /// </summary>
        public bool IsSmartArt => SmartArt is not null;
        /// <summary>
        /// Gets the <see cref="WordTextBox"/> contained within the paragraph, if any.
        /// </summary>
        public WordTextBox? TextBox => GetTextBoxes().FirstOrDefault();

        internal IEnumerable<WordTextBox> GetTextBoxes() {
            OfficeXmlNode run = InlineRunNode;
            if (run.IsNone) yield break;
            foreach (OfficeXmlNode child in DirectGraphicContent(run)) {
                if (child.Is(WordXml.W, "drawing")) {
                    if (InsideDrawingTextBoxes(child).Any(box => !InsideShapeGroup(box)))
                        yield return new WordTextBox(this, child);
                    continue;
                }
                foreach (OfficeXmlNode box in WordFieldInventory.EnumerateFieldContent(child)) {
                    if (box.Is(WordXml.V, "textbox") && box.AncestorOrSelf(WordXml.V, "group").IsNone &&
                        box.AncestorOrSelf(W, "r") == run) yield return new WordTextBox(this, box);
                }
            }
        }

        /// <summary>Enumerates selected text boxes inside DrawingML groups.</summary>
        internal IEnumerable<WordTextBox> GetGroupTextBoxes() {
            OfficeXmlNode run = InlineRunNode;
            if (run.IsNone) yield break;
            foreach (OfficeXmlNode drawing in DirectGraphicContent(run)) {
                if (!drawing.Is(WordXml.W, "drawing")) continue;
                OfficeXmlNode[] boxes = InsideDrawingTextBoxes(drawing).ToArray();
                if (boxes.Length > 0 && boxes.All(InsideShapeGroup))
                    yield return new WordTextBox(this, drawing);
            }
        }

        private static bool InsideShapeGroup(OfficeXmlNode node) {
            for (OfficeXmlNode parent = node.Parent; !parent.IsNone; parent = parent.Parent) {
                if (parent.Is(WordXml.Wpg, "wgp")) return true;
            }
            return false;
        }

        private static IEnumerable<OfficeXmlNode> InsideDrawingTextBoxes(OfficeXmlNode drawing) =>
            WordFieldInventory.EnumerateFieldContent(drawing).Where(node => node.Is(WordXml.Wps, "txbx"));

        private IEnumerable<OfficeXmlNode> DirectGraphicContent(OfficeXmlNode run) {
            IEnumerable<OfficeXmlNode> children = VisibleRunSourceChildren ?? run.Elements();
            foreach (OfficeXmlNode child in children) {
                if (child.LocalName == "extLst" || !WordXml.IsWordStoryMarkup(child)) continue;
                if (!child.Is(WordXml.Mc, "AlternateContent")) yield return child;
                else {
                    OfficeXmlNode branch = WordAlternateContentResolver.SelectBranch(child);
                    foreach (OfficeXmlNode selected in branch.SelectedChildren()) {
                        if (WordXml.IsWordStoryMarkup(selected)) yield return selected;
                    }
                }
            }
        }

        /// <summary>
        /// Returns a <see cref="WordShape"/> instance when the paragraph contains shapes.
        /// </summary>
        public WordShape? Shape => EnumerateShapes().FirstOrDefault();

        /// <summary>Enumerates the independent shapes associated with this run.</summary>
        internal IEnumerable<WordShape> EnumerateShapes() {
            OfficeXmlNode run = InlineRunNode;
            if (run.IsNone || TextBox != null) yield break;
            foreach (OfficeXmlNode node in GraphicContent(run)) {
                if (node.NamespaceId != WordXml.V || !node.AncestorOrSelf(WordXml.V, "group").IsNone) continue;
                if (node.LocalName is "rect" or "roundrect" or "oval" or "line" or "polyline" ||
                    node.LocalName == "shape" && !WordFieldInventory.EnumerateFieldContent(node).Any(child =>
                        child.Is(WordXml.V, "imagedata") || child.Is(WordXml.V, "textbox"))) {
                    yield return new WordShape(this, node);
                }
            }
            foreach (OfficeXmlNode drawing in DirectGraphicContent(run)) {
                if (!drawing.Is(WordXml.W, "drawing")) continue;
                bool hasShape = false, hasOtherDrawing = false;
                foreach (OfficeXmlNode node in WordFieldInventory.EnumerateFieldContent(drawing)) {
                    if (node.Is(WordXml.Wps, "wsp")) hasShape = true;
                    else if (node.Is(WordXml.Pic, "pic") || node.Is(WordXml.Wps, "txbx") || node.Is(WordXml.Wpg, "wgp")) hasOtherDrawing = true;
                }
                if (hasShape && !hasOtherDrawing) yield return new WordShape(this, drawing);
            }
        }

        /// <summary>
        /// Gets the line shape contained in this paragraph, if present.
        /// </summary>
        public WordLine? Line {
            get {
                OfficeXmlNode run = InlineRunNode;
                OfficeXmlNode line = GraphicContent(run).FirstOrDefault(element => element.Is(WordXml.V, "line"));
                return line.IsNone ? null : new WordLine(this, line);
            }
        }

        /// <summary>
        /// Gets a value indicating whether the paragraph contains a text box.
        /// </summary>
        public bool IsTextBox => TextBox is not null;

        /// <summary>
        /// Gets a value indicating whether the paragraph contains a shape.
        /// </summary>
        public bool IsShape => Shape is not null;

        /// <summary>
        /// Gets a value indicating whether the paragraph contains a VML line shape.
        /// </summary>
        public bool IsLine => Line is not null;
    }
}
