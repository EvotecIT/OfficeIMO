using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    /// <summary>
    /// Describes one bounded DrawingML shape inside a Word shape group.
    /// Coordinates are relative to the group's top-left corner and use physical lengths.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class WordShapeGroupItem {
        /// <summary>Creates a shape-group item.</summary>
        public WordShapeGroupItem(OfficePresetShapeType shapeType, OfficeLength left, OfficeLength top, OfficeLength width, OfficeLength height) {
            ShapeType = shapeType;
            Left = left;
            Top = top;
            Width = width;
            Height = height;
        }

        /// <summary>Preset DrawingML geometry.</summary>
        public OfficePresetShapeType ShapeType { get; }
        /// <summary>Horizontal position relative to the group.</summary>
        public OfficeLength Left { get; }
        /// <summary>Vertical position relative to the group.</summary>
        public OfficeLength Top { get; }
        /// <summary>Shape width.</summary>
        public OfficeLength Width { get; }
        /// <summary>Shape height.</summary>
        public OfficeLength Height { get; }
        /// <summary>Optional literal or theme-role fill.</summary>
        public OfficeIMO.OfficeColor? FillColor { get; set; }
        /// <summary>Optional literal or theme-role outline.</summary>
        public OfficeIMO.OfficeColor? StrokeColor { get; set; }
    }

    /// <summary>
    /// Represents a native Wordprocessing DrawingML group of bounded preset shapes.
    /// This API does not claim arbitrary imported-group editing or rendered Word coordinates.
    /// </summary>
    public sealed class WordShapeGroup : WordElement {
        private readonly OfficeXmlNode _drawing;
        private OfficeXmlNode Drawing => _paragraph._document.ReadRetainedNode(_drawing);
        internal OfficeXmlNode DrawingNode => Drawing;
        private readonly WordParagraph _paragraph;

        internal WordShapeGroup(WordParagraph paragraph, OfficeXmlNode drawing) {
            _paragraph = paragraph;
            _drawing = _paragraph._document.TrackRetainedNode(drawing);
        }

        /// <summary>Number of preset shape children persisted in the group.</summary>
        public int ChildCount => WordFieldInventory.EnumerateFieldContent(Drawing).Count(child => child.Is(WordXml.Wps, "wsp"));

        /// <summary>Reads the group's inline or anchored geometry from the document.</summary>
        public bool TryGetLayoutSnapshot(out WordDrawingLayoutInfo? snapshot) => WordDrawingLayoutReader.TryRead(Drawing, out snapshot);

        /// <summary>Removes the group drawing from its containing paragraph.</summary>
        public void Remove() {
            OfficeXmlNode drawing = Drawing;
            _paragraph.MarkInlineEdit(drawing);
            drawing.Remove();
        }

        internal static WordShapeGroup Add(WordParagraph paragraph, IEnumerable<WordShapeGroupItem> items, OfficeLength? left, OfficeLength? top) {
            ArgumentNullException.ThrowIfNull(paragraph);
            ArgumentNullException.ThrowIfNull(items);

            List<WordShapeGroupItem> materialized = items.ToList();
            if (materialized.Count < 2) {
                throw new ArgumentException("A shape group requires at least two shapes.", nameof(items));
            }

            bool anchored = left.HasValue || top.HasValue;
            if (left.HasValue != top.HasValue) {
                throw new ArgumentException("Anchored groups require both left and top offsets.", nameof(left));
            }
            if (anchored) {
                if (left!.Value < OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(left));
                if (top!.Value < OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(top));
                // wp:posOffset is a signed 32-bit coordinate, unlike a:xfrm's 64-bit coordinates.
                _ = checked((int)left.Value.ToEmus());
                _ = checked((int)top.Value.ToEmus());
            }

            long groupCx = 0;
            long groupCy = 0;
            OfficeXmlNode drawing = paragraph.ParagraphNode.CreateElement(WordXml.W, "drawing");
            OfficeXmlNode graphic = drawing.CreateElement(WordXml.A, "graphic");
            OfficeXmlNode data = Append(graphic, WordXml.A, "graphicData");
            data.SetAttribute("uri", WordXml.Wpg);
            OfficeXmlNode group = AppendGroup(data, "wgp");
            uint id = WordDrawingIdAllocator.Reserve(paragraph._document, 2U);
            OfficeXmlNode nonVisual = AppendGroup(group, "cNvPr");
            nonVisual.SetUInt32Attribute("id", id);
            nonVisual.SetAttribute("name", "Shape Group");
            Append(AppendGroup(group, "cNvGrpSpPr"), WordXml.A, "grpSpLocks");
            OfficeXmlNode transform = Append(AppendGroup(group, "grpSpPr"), WordXml.A, "xfrm");

            foreach (WordShapeGroupItem item in materialized) {
                if (item.Width <= OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(items), "Shape width must be positive.");
                if (item.Height <= OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(items), "Shape height must be positive.");
                if (item.Left < OfficeLength.Zero || item.Top < OfficeLength.Zero)
                    throw new ArgumentOutOfRangeException(nameof(items), "Child offsets cannot be negative.");
                long x = item.Left.ToEmus(), y = item.Top.ToEmus();
                long cx = item.Width.ToEmus(), cy = item.Height.ToEmus();
                OfficeXmlNode shape = group.Append(WordShape.BuildWpsShape(group, cx, cy, item.ShapeType));
                OfficeXmlNode properties = shape.Elements(WordXml.Wps, "spPr").First();
                SetCoordinates(properties.Child(WordXml.A, "xfrm").Child(WordXml.A, "off"), "x", x, "y", y);
                if (item.FillColor is OfficeColor fill) WordShape.ReplaceDrawingFill(properties, fill, paragraph._document, stroke: false);
                if (item.StrokeColor is OfficeColor stroke)
                    WordShape.ReplaceDrawingFill(Append(properties, WordXml.A, "ln"), stroke, paragraph._document, stroke: true);
                groupCx = Math.Max(groupCx, checked(x + cx));
                groupCy = Math.Max(groupCy, checked(y + cy));
            }
            SetCoordinates(Append(transform, WordXml.A, "off"), "x", 0L, "y", 0L);
            SetCoordinates(Append(transform, WordXml.A, "ext"), "cx", groupCx, "cy", groupCy);
            SetCoordinates(Append(transform, WordXml.A, "chOff"), "x", 0L, "y", 0L);
            SetCoordinates(Append(transform, WordXml.A, "chExt"), "cx", groupCx, "cy", groupCy);
            OfficeXmlNode frame = WordShape.BuildShapeFrame(drawing, groupCx, groupCy, left?.ToEmus(), top?.ToEmus(), graphic, id + 1U);
            if (!anchored) frame.Child(WordXml.Wp, "docPr").SetAttribute("name", "Shape Group");
            drawing.Append(frame);
            return new WordShapeGroup(paragraph, paragraph.AppendInlineDrawing(drawing));
        }

        private static void SetCoordinates(OfficeXmlNode element, string first, long firstValue, string second, long secondValue) {
            element.SetInt64Attribute(first, firstValue);
            element.SetInt64Attribute(second, secondValue);
        }

        private static OfficeXmlNode AppendGroup(OfficeXmlNode parent, string name) => parent.Append(parent.CreateElement(WordXml.Wpg, name, "wpg"));
        private static OfficeXmlNode Append(OfficeXmlNode parent, int ns, string name) => parent.Append(parent.CreateElement(ns, name));
    }
}
