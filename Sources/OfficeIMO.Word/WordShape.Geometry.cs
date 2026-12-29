using System.Globalization;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    [PowerForge.Fluent.Fluent, PowerForge.Fluent.FluentScope]
    public partial class WordShape {
        private OfficeLength? ReadVmlLength(string name) {
            string? text = GetStyleValue(name)?.Trim();
            if (WordVmlImageGeometry.ReadPoints(text) is not double points) return null;
            // A length with a unit is read exactly; the others round through points.
            return char.IsLetter(text![text.Length - 1]) && OfficeLength.TryParse(text, out OfficeLength length) ? length : OfficeLength.Points(points);
        }

        /// <summary>Gets or sets the displayed shape width. Returns zero when no width is stored.</summary>
        public OfficeLength Width {
            get => !ShapeDrawingNode.IsNone ? (TryGetLayoutSnapshot(out var layout) ? layout.Width : OfficeLength.Zero)
                : ReadVmlLength("width") ?? OfficeLength.Zero;
            set => WriteShapeLength(value, horizontal: true);
        }

        /// <summary>Gets or sets the displayed shape height. Returns zero when no height is stored.</summary>
        public OfficeLength Height {
            get => !ShapeDrawingNode.IsNone ? (TryGetLayoutSnapshot(out var layout) ? layout.Height : OfficeLength.Zero)
                : ReadVmlLength("height") ?? OfficeLength.Zero;
            set => WriteShapeLength(value, horizontal: false);
        }

        private void WriteShapeLength(OfficeLength value, bool horizontal) {
            OfficeXmlNode drawing = ShapeDrawingNode;
            if (drawing.IsNone) {
                SetStyleValue(horizontal ? "width" : "height", FormatVmlLength(value));
                return;
            }
            long emus = value.ToEmus();
            if (emus <= 0) throw new ArgumentOutOfRangeException(nameof(value), "Shape dimensions must be positive.");
            OfficeXmlNode frame = drawing.Child(WordXml.Wp, "inline");
            if (frame.IsNone) frame = drawing.Child(WordXml.Wp, "anchor");
            OfficeXmlNode extent = frame.Child(WordXml.Wp, "extent");
            string axis = horizontal ? "cx" : "cy";
            if (!extent.IsNone) {
                // In a group or canvas, the frame belongs to all shapes together.
                double? rotation = _selectedShape.IsNone ? Rotation : null;
                (long, long) room = WordRotatedFrame.Room(frame, rotation);
                extent.SetInt64Attribute(axis, emus);
                WordRotatedFrame.Update(frame, room, WordRotatedFrame.Room(frame, rotation));
                if (frame.Is(WordXml.Wp, "anchor")) RemoveRelativeSize(frame, horizontal);
            }
            OfficeXmlNode properties = DrawingShapeProperties;
            if (!properties.IsNone) {
                OfficeXmlNode transform = properties.GetOrPrependChild(WordXml.A, "xfrm");
                OfficeXmlNode inner = transform.Child(WordXml.A, "ext");
                if (inner.IsNone) {
                    inner = AddShapeChild(transform, WordXml.A, "ext");
                    inner.SetInt64Attribute("cx", extent.Int64Attribute("cx") ?? 0L);
                    inner.SetInt64Attribute("cy", extent.Int64Attribute("cy") ?? 0L);
                }
                inner.SetInt64Attribute(axis, emus);
            }
            MarkShapeChanged();
        }

        /// <summary>Gets or sets the horizontal shape offset. Setting an inline shape's offset anchors it.</summary>
        public OfficeLength? Left {
            get => !ShapeDrawingNode.IsNone ? (TryGetLayoutSnapshot(out var layout) ? layout.HorizontalOffset : null) : ReadVmlLength("margin-left");
            set => SetShapeOffset(value, horizontal: true);
        }

        /// <summary>Gets or sets the vertical shape offset. Setting an inline shape's offset anchors it.</summary>
        public OfficeLength? Top {
            get => !ShapeDrawingNode.IsNone ? (TryGetLayoutSnapshot(out var layout) ? layout.VerticalOffset : null) : ReadVmlLength("margin-top");
            set => SetShapeOffset(value, horizontal: false);
        }

        private void SetShapeOffset(OfficeLength? value, bool horizontal) {
            if (!ShapeDrawingNode.IsNone) {
                WriteDrawingOffset(value, horizontal);
                return;
            }
            string margin = horizontal ? "margin-left" : "margin-top";
            if (value == null) {
                RemoveStyleValue(margin);
            } else {
                SetStyleValue(margin, FormatVmlLength(value.Value));
                if (GetStyleValue("position") == null) SetStyleValue("position", "absolute");
            }
        }

        private void WriteDrawingOffset(OfficeLength? value, bool horizontal) {
            int? emus = value.HasValue ? checked((int)value.Value.ToEmus()) : (int?)null;
            OfficeXmlNode drawing = ShapeDrawingNode;
            OfficeXmlNode anchor = drawing.Child(WordXml.Wp, "anchor");
            if (anchor.IsNone) {
                OfficeXmlNode inline = drawing.Child(WordXml.Wp, "inline");
                if (!emus.HasValue || inline.IsNone) return;
                anchor = ConvertShapeFrame(inline);
            }

            if (WordXml.ParseBoolean(anchor.Attribute("simplePos")) == true) {
                OfficeXmlNode simple = anchor.Child(WordXml.Wp, "simplePos");
                if (emus.HasValue && !simple.IsNone) {
                    simple.SetInt32Attribute(horizontal ? "x" : "y", emus);
                    MarkShapeChanged();
                    return;
                }
                int other = checked((int)(simple.Int64Attribute(horizontal ? "y" : "x") ?? 0L));
                SetAxisOffset(anchor, horizontal: true, horizontal ? 0 : other, reset: true);
                SetAxisOffset(anchor, horizontal: false, horizontal ? other : 0, reset: true);
                anchor.SetAttribute("simplePos", "false");
            }
            SetAxisOffset(anchor, horizontal, emus, reset: false);
            MarkShapeChanged();
        }

        private static OfficeXmlNode ConvertShapeFrame(OfficeXmlNode inline) {
            OfficeXmlNode anchor = WordWrapTextImage.ConvertToAnchor(inline, WordTextWrapping.Square);
            foreach (string name in new[] { "anchorId", "editId" }) {
                if (inline.Attr(WordXml.Wp14, name) is string value) WordXmlNodes.SetAttribute(anchor, "wp14", WordXml.Wp14, name, value);
                else WordXmlNodes.RemoveAttribute(anchor, WordXml.Wp14, name);
            }
            foreach (string name in new[] { "distT", "distB", "distL", "distR" })
                anchor.SetUInt32Attribute(name, inline.UInt32Attribute(name) ?? 0U);
            RemoveRelativeSize(anchor, horizontal: true);
            RemoveRelativeSize(anchor, horizontal: false);
            SetAxisOffset(anchor, horizontal: true, emus: null, reset: true);
            SetAxisOffset(anchor, horizontal: false, emus: null, reset: true);

            OfficeXmlNode extension = inline.LastChild;
            if (extension.LocalName == "extLst") anchor.Append(extension.Clone());
            anchor = inline.Parent.InsertBefore(anchor, inline);
            MoveOriginal(WordXml.Wp, "extent");
            MoveOriginal(WordXml.Wp, "effectExtent");
            MoveOriginal(WordXml.Wp, "docPr");
            MoveOriginal(WordXml.Wp, "cNvGraphicFramePr");
            MoveOriginal(WordXml.A, "graphic");
            inline.Remove();
            return anchor;

            void MoveOriginal(int namespaceId, string name) {
                OfficeXmlNode original = inline.Child(namespaceId, name);
                if (original.IsNone) return;
                OfficeXmlNode copied = anchor.Child(namespaceId, name);
                original.Remove();
                anchor.InsertBefore(original, copied);
                if (!copied.IsNone) copied.Remove();
            }
        }

        private static void SetAxisOffset(OfficeXmlNode anchor, bool horizontal, int? emus, bool reset) {
            string name = horizontal ? "positionH" : "positionV";
            OfficeXmlNode position = anchor.Child(WordXml.Wp, name);
            if (position.IsNone) {
                if (!emus.HasValue && !reset) return;
                OfficeXmlNode before = horizontal ? anchor.Child(WordXml.Wp, "positionV") : default;
                if (before.IsNone) before = anchor.Child(WordXml.Wp, "extent");
                position = anchor.InsertBefore(anchor.CreateElement(WordXml.Wp, name), before);
                position.SetAttribute("relativeFrom", "page");
            }
            if (reset) position.SetAttribute("relativeFrom", "page");
            position.RemoveChildren(WordXml.Wp, "posOffset");
            if (emus.HasValue || reset) position.RemoveChildren(WordXml.Wp, "align");
            if (emus.HasValue) AddShapeChild(position, WordXml.Wp, "posOffset").SetInnerText(emus.Value.ToString(CultureInfo.InvariantCulture));
            else if (position.Child(WordXml.Wp, "align").IsNone) AddShapeChild(position, WordXml.Wp, "align").SetInnerText(horizontal ? "left" : "top");
        }

        private static void RemoveRelativeSize(OfficeXmlNode anchor, bool horizontal) {
            OfficeXmlNode size = anchor.Elements(WordXml.Wp14, horizontal ? "sizeRelH" : "sizeRelV").FirstOrDefault();
            if (!size.IsNone) size.Remove();
        }

        /// <summary>Gets or sets the outline thickness while preserving other outline formatting.</summary>
        public OfficeLength? StrokeWidth {
            get {
                string? text = VmlShapeNode.Attribute("strokeweight");
                if (!string.IsNullOrEmpty(text)) return OfficeLength.Parse(text!);
                return DrawingShapeProperties.Child(WordXml.A, "ln").Int32Attribute("w") is int emus ? OfficeLength.Emus(emus) : null;
            }
            set {
                OfficeXmlNode properties = DrawingShapeProperties;
                int? emus = !properties.IsNone && value.HasValue ? checked((int)value.Value.ToEmus()) : null;
                if (!VmlShapeNode.IsNone) VmlShapeNode.SetAttribute("strokeweight", value.HasValue ? FormatVmlLength(value.Value) : null);
                if (!properties.IsNone) {
                    OfficeXmlNode outline = properties.Child(WordXml.A, "ln");
                    if (outline.IsNone && emus.HasValue) outline = properties.AddOrdered(WordXml.A, "ln", DmlShapePropertiesView.Order);
                    if (!outline.IsNone) outline.SetInt32Attribute("w", emus);
                }
                MarkShapeChanged();
            }
        }

        private static OfficeXmlNode AddShapeChild(OfficeXmlNode parent, int ns, string name) =>
            WordParagraph.InsertBeforeTerminalExtension(parent, parent.CreateElement(ns, name));
    }
}
