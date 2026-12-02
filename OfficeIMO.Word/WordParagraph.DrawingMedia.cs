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
        /// Enumerates direct run content of the run held by the SDK package while selecting the active
        /// markup-compatibility branch.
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

        // The children of the run held by the SDK package, or the SDK elements of its visible source children.
        private IEnumerable<OfficeXmlNode> VisibleSourceRunChildNodes() =>
            VisibleRunSourceChildren == null ? SdkInlineRunNode.Elements() : VisibleRunSourceChildren.Where(node => node.IsSdk);

        private static bool IsOleObject(OfficeXmlNode node) => node.Is(WordXml.O, "OLEObject") && WordXml.IsWordStoryMarkup(node);

        /// <summary>
        /// Gets the embedded object associated with this run, if any.
        /// </summary>
        public WordEmbeddedObject? EmbeddedObject {
            get {
                if (!SdkInlineRunNode.IsNone) {
                    foreach (OfficeXmlNode child in VisibleSourceRunChildNodes()) {
                        if (IsOleObject(child) || child.DescendantElements(excludeUnknownContent: true).Any(IsOleObject)) {
                            return SdkEmbeddedObject();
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
            if (SdkInlineRunNode.IsNone) {
                object? wrapper = SdkInlineRunControlElement ?? SdkHyperlinkElement ?? SdkSimpleFieldElement;
                IEnumerable<OfficeXmlNode>? content = wrapper != null ? OfficeXmlNode.FromSdk(wrapper).Elements() : SdkFieldRunNodes;
                if (content != null) {
                    var charts = new List<WordChart>();
                    CollectCharts(content, charts);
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
        /// Lists every chart drawing in the given content in document order, at any depth. Deleted and moved-from
        /// content is skipped, and only the branch the Word reader selects from each markup-compatibility block is read.
        /// </summary>
        private void CollectCharts(IEnumerable<OfficeXmlNode> content, List<WordChart> charts) {
            foreach (OfficeXmlNode element in content) {
                // Below markup the SDK doesn't know, every element is untyped, so nothing there is a chart.
                if (!WordXml.IsWordStoryMarkup(element)) continue;
                if (element.Is(W, "del") || element.Is(W, "moveFrom")) continue;
                if (element.Is(WordXml.Mc, "AlternateContent")) {
                    OfficeXmlNode branch = WordAlternateContentResolver.SelectBranch(element);
                    if (!branch.IsNone) CollectCharts(branch.Elements(), charts);
                    continue;
                }
                if (element.Is(W, "drawing") && DrawingNodeOwnsChart(element)) {
                    OfficeXmlNode run = element.Ancestor(W, "r");
                    OfficeXmlNode paragraph = run.Ancestor(W, "p");
                    if (!run.IsNone && !paragraph.IsNone) {
                        charts.Add(new WordChart(_document, Wrap(_document, paragraph, run), element));
                    }
                    continue;
                }
                CollectCharts(element.Elements(), charts);
            }
        }

        /// <summary>Whether the <c>w:drawing</c> holds a chart reference of its own, not one of a nested drawing.</summary>
        internal static bool DrawingNodeOwnsChart(OfficeXmlNode drawing) =>
            drawing.DescendantsSkippingExtLst(WordXml.C, "chart").Any(reference => reference.IsModelElement() &&
                IsChartReference(reference) && reference.Ancestor(W, "drawing") == drawing);

        // A c:chart is a chart reference only under a:graphicData, through any compatibility branches; under
        // c:chartSpace it is embedded chart content.
        private static bool IsChartReference(OfficeXmlNode chart) {
            OfficeXmlNode parent = chart.Parent;
            while (parent.NamespaceId == WordXml.Mc && parent.LocalName is "Choice" or "Fallback" or "AlternateContent") parent = parent.Parent;
            return parent.Is(WordXml.A, "graphicData");
        }

        /// <summary>
        /// Gets the SmartArt diagram contained in this paragraph, if present.
        /// </summary>
        public WordSmartArt? SmartArt {
            get {
                if (!SdkInlineRunNode.IsNone) {
                    OfficeXmlNode drawing = VisibleSourceRunChildNodes()
                        .FirstOrDefault(child => child.Is(W, "drawing") && WordXml.IsWordStoryMarkup(child));
                    if (!drawing.IsNone) {
                        OfficeXmlNode data = drawing.DescendantElements(excludeUnknownContent: true)
                            .FirstOrDefault(node => node.Is(WordXml.A, "graphicData"));
                        if (!data.IsNone && data.Attribute("uri") == "http://schemas.openxmlformats.org/drawingml/2006/diagram") {
                            return new WordSmartArt(_document, this, drawing);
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
