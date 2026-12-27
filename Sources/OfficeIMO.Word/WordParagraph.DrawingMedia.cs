using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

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
            // DrawingML pictures come first and VML pictures after them, in one walk of the run. Only VML pictures are
            // held back, so a run without them allocates no buffer.
            List<OfficeXmlNode>? shapes = null;
            foreach (OfficeXmlNode node in GraphicContent(run)) {
                if (node.Is(WordXml.W, "drawing")) {
                    if (node.Ancestor(WordXml.W, "r") != run || !WordImage.ContainsPicture(node)) continue;
                    yield return new WordImage(this, node);
                } else if (node.Is(WordXml.V, "shape")) {
                    if (node.Ancestor(WordXml.W, "r") != run || node.Child(WordXml.V, "imagedata").IsNone ||
                        !node.AncestorOrSelf(WordXml.V, "group").IsNone) continue;
                    (shapes ??= new List<OfficeXmlNode>()).Add(node);
                }
            }
            if (shapes == null) yield break;
            foreach (OfficeXmlNode shape in shapes) yield return new WordImage(this, shape);
        }

        private IEnumerable<OfficeXmlNode> GraphicContent(OfficeXmlNode run) {
            IEnumerable<OfficeXmlNode> children = VisibleRunSourceChildren?.Select(_document.ReadRetainedNode) ?? run.Elements();
            foreach (OfficeXmlNode child in children) {
                if (child.LocalName == "extLst" || !WordXml.IsWordStoryMarkup(child)) continue;
                if (!child.Is(WordXml.Mc, "AlternateContent")) yield return child;
                foreach (OfficeXmlNode nested in WordStoryContent.Descendants(child)) yield return nested;
            }
        }

        /// <summary>
        /// Enumerates direct run content of the paragraph's run while selecting the active markup-compatibility branch.
        /// </summary>
        internal IEnumerable<OfficeXmlNode> EffectiveRunContentNodes() {
            foreach (OfficeXmlNode child in VisibleSourceRunChildNodes()) {
                if (!child.Is(WordXml.Mc, "AlternateContent") || !child.IsModelElement()) {
                    yield return child;
                    continue;
                }

                OfficeXmlNode branch = WordAlternateContentResolver.SelectBranch(child);
                if (branch.IsNone) continue;
                foreach (OfficeXmlNode branchChild in branch.Elements()) {
                    yield return branchChild;
                }
            }
        }

        // Images, text boxes and shapes all come from a DrawingML drawing or a VML shape, text box or primitive
        // under the run's visible children, so a run without any of them has none in any markup-compatibility
        // branch. Most runs hold only text, and this answers for them without enumerating their content.
        private bool HasGraphicCandidate() {
            foreach (OfficeXmlNode child in VisibleSourceRunChildNodes()) {
                if (IsGraphicCandidate(child)) return true;
                foreach (OfficeXmlNode node in child.DescendantElements(excludeUnknownContent: true)) {
                    if (IsGraphicCandidate(node)) return true;
                }
            }
            return false;
        }

        private static bool IsGraphicCandidate(OfficeXmlNode node) =>
            (node.Is(W, "drawing") || node.NamespaceId == WordXml.V &&
                node.LocalName is "shape" or "textbox" or "rect" or "roundrect" or "oval" or "line" or "polyline") &&
            WordXml.IsWordStoryMarkup(node);

        // The children of the paragraph's run, or its visible source children as the document holds them now.
        private IEnumerable<OfficeXmlNode> VisibleSourceRunChildNodes() =>
            VisibleRunSourceChildren?.Select(_document.ReadRetainedNode) ?? InlineRunNode.Elements();

        private static bool IsOleObject(OfficeXmlNode node) => node.Is(WordXml.O, "OLEObject") && WordXml.IsWordStoryMarkup(node);

        /// <summary>
        /// Gets the embedded object associated with this run, if any.
        /// </summary>
        public WordEmbeddedObject? EmbeddedObject {
            get {
                if (!InlineRunNode.IsNone) {
                    foreach (OfficeXmlNode child in VisibleSourceRunChildNodes()) {
                        if (IsOleObject(child) || child.DescendantElements(excludeUnknownContent: true).Any(IsOleObject)) {
                            return new WordEmbeddedObject(_document, InlineRunNode);
                        }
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
            if (InlineRunNode.IsNone) {
                IEnumerable<OfficeXmlNode>? content = WrapperContentNodes();
                if (content != null) {
                    var charts = new List<WordChart>();
                    _document.CollectChartNodes(content, charts);
                    foreach (WordChart chart in charts) yield return chart;
                }
                yield break;
            }
            if (!HasGraphicCandidate()) yield break;
            foreach (OfficeXmlNode drawing in EffectiveRunContentNodes()) {
                if (drawing.Is(W, "drawing") && WordXml.IsWordStoryMarkup(drawing) && DrawingNodeOwnsChart(drawing)) {
                    yield return new WordChart(_document, this, drawing);
                }
            }
        }

        /// <summary>
        /// The content of the inline content control, hyperlink or field this paragraph wraps instead of a run, or null
        /// when it wraps none of them.
        /// </summary>
        private IEnumerable<OfficeXmlNode>? WrapperContentNodes() {
            OfficeXmlNode control = InlineControl;
            if (!control.IsNone) return control.Elements();
            OfficeXmlNode hyperlink = InlineHyperlinkNode;
            if (!hyperlink.IsNone) return hyperlink.Elements();
            if (_ownedTree == null) return null;
            if (_authoredField == null) return null;
            (OfficeXmlNode simpleField, List<OfficeXmlNode> runs) = _authoredField.CurrentNodes();
            return simpleField.Exists ? simpleField.Elements() : runs;
        }

        /// <summary>Whether the <c>w:drawing</c> holds a chart reference of its own, not one of a nested drawing.</summary>
        internal static bool DrawingNodeOwnsChart(OfficeXmlNode drawing) =>
            drawing.DescendantsSkippingExtLst(WordXml.C, "chart").Any(reference => reference.IsModelElement() &&
                IsChartReference(reference) && reference.Ancestor(W, "drawing") == drawing) || WordChart.IsDrawnChartEx(drawing);

        // A c:chart is a chart reference only under a:graphicData, through any compatibility branches; under
        // c:chartSpace it is embedded chart content.
        private static bool IsChartReference(OfficeXmlNode chart) {
            OfficeXmlNode parent = chart.Parent;
            while (parent.NamespaceId == WordXml.Mc && parent.LocalName is "Choice" or "Fallback" or "AlternateContent") parent = parent.Parent;
            return parent.Is(WordXml.A, "graphicData");
        }

        private OfficeXmlNode FindSmartArtDrawing() {
            OfficeXmlNode run = InlineRunNode;
            if (run.IsNone) return default;
            OfficeXmlNode drawing = DirectGraphicContent(run).FirstOrDefault(child => child.IsW("drawing"));
            OfficeXmlNode data = WordSmartArt.GraphicDataNode(drawing);
            return data.Attribute("uri") == WordSmartArt.DiagramGraphicDataUri ? drawing : default;
        }

        /// <summary>
        /// Gets the SmartArt diagram contained in this paragraph, if present.
        /// </summary>
        public WordSmartArt? SmartArt {
            get {
                OfficeXmlNode drawing = FindSmartArtDrawing();
                return drawing.IsNone ? null : new WordSmartArt(_document, this, drawing);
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
        public bool IsSmartArt => FindSmartArtDrawing().Exists;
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
            IEnumerable<OfficeXmlNode> children = VisibleRunSourceChildren?.Select(_document.ReadRetainedNode) ?? run.Elements();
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
