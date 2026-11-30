using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public partial class WordParagraph {
        /// <summary>Gets the native DrawingML shape group hosted by this paragraph, when present.</summary>
        public WordShapeGroup? ShapeGroup {
            get {
                OfficeXmlNode run = InlineRunNode;
                if (run.IsNone) return null;
                foreach (OfficeXmlNode drawing in DirectGraphicContent(run)) {
                    if (drawing.Is(WordXml.W, "drawing") && WordFieldInventory.EnumerateFieldContent(drawing)
                        .Any(node => node.Is(WordXml.Wpg, "wgp"))) return new WordShapeGroup(this, drawing);
                }
                return null;
            }
        }

        /// <summary>Gets whether this paragraph hosts a native DrawingML shape group.</summary>
        public bool IsShapeGroup => ShapeGroup != null;

        /// <summary>Adds an inline native DrawingML group of bounded preset shapes.</summary>
        public WordShapeGroup AddShapeGroup(IEnumerable<WordShapeGroupItem> items) =>
            WordShapeGroup.Add(this, items, null, null);

        /// <summary>Adds a native DrawingML shape group anchored at page-relative physical offsets.</summary>
        public WordShapeGroup AddShapeGroup(IEnumerable<WordShapeGroupItem> items, OfficeLength left, OfficeLength top) =>
            WordShapeGroup.Add(this, items, left, top);
    }
}
