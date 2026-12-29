using System.Globalization;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    /// <summary>Represents a DrawingML or VML shape in a paragraph.</summary>
    public sealed partial class WordShape : WordElement {
        private const int EmusPerPoint = 12700;
        internal WordDocument _document { get; }
        private readonly WordParagraph _wordParagraph;
        private WordDrawingOccurrence _occurrence;
        private readonly bool _isDrawing;
        internal OfficeXmlNode ShapeDrawingNode => _isDrawing ? _occurrence.Node : default;
        internal OfficeXmlNode VmlShapeNode => _isDrawing ? default : _occurrence.Node;
        private readonly OfficeXmlNode _selectedShape;
        private readonly OfficeXmlNode _selectionDrawing;
        private readonly int _shapeIndex;

        internal OfficeXmlNode DrawingShapeNode {
            get {
                OfficeXmlNode drawing = ShapeDrawingNode;
                if (!_selectedShape.IsNone && drawing == _document.ReadRetainedNode(_selectionDrawing))
                    return _document.ReadRetainedNode(_selectedShape);
                return ShapesIn(drawing).Skip(_shapeIndex).FirstOrDefault();
            }
        }
        /// <summary>The frame when it holds only this shape. In a group or canvas, it belongs to all shapes together.</summary>
        private OfficeXmlNode OwnFrame => DrawingShapeNode.Parent.Is(WordXml.A, "graphicData") ? WordDrawingOccurrence.FrameOf(ShapeDrawingNode) : default;
        internal OfficeXmlNode ShapeRunNode => _wordParagraph.InlineRunNode;

        internal WordShape(WordParagraph paragraph, OfficeXmlNode occurrence, OfficeXmlNode selectedShape = default) {
            _document = paragraph._document;
            _wordParagraph = paragraph;
            _isDrawing = occurrence.IsW("drawing");
            _occurrence = new WordDrawingOccurrence(paragraph, occurrence);
            _selectedShape = selectedShape;
            _selectionDrawing = occurrence;
            _shapeIndex = selectedShape.IsNone ? 0 : ShapesIn(occurrence).TakeWhile(node => node != selectedShape).Count();
        }

        private static IEnumerable<OfficeXmlNode> ShapesIn(OfficeXmlNode drawing) =>
            WordStoryContent.Descendants(drawing).Where(node => node.Is(WordXml.Wps, "wsp"));

        internal WordShape(WordDocument document, WordParagraph paragraph, OfficeLength width, OfficeLength height, string fillColor = "#FFFFFF")
            : this(paragraph, AddVmlGeometry(paragraph, "rect", "Rectangle", width, height, EnsureHashPrefix(fillColor))) { }

        internal static WordShape AddVmlRectangle(WordParagraph paragraph, OfficeLength width, OfficeLength height, OfficeColor fillColor) =>
            new WordShape(paragraph._document, paragraph, width, height, WordRunColor.Resolve(fillColor, paragraph._document).ToRgbHex());

        internal static WordShape AddVmlEllipse(WordParagraph paragraph, OfficeLength width, OfficeLength height, OfficeColor? fillColor = null) {
            string? color = EnsureHashPrefix(WordRunColor.Resolve(fillColor ?? OfficeColor.White, paragraph._document).ToRgbHex());
            return new WordShape(paragraph, AddVmlGeometry(paragraph, "oval", "Ellipse", width, height, color));
        }

        internal static WordShape AddVmlRoundedRectangle(WordParagraph paragraph, OfficeLength width, OfficeLength height,
            OfficeColor? fillColor = null, double arcSize = 0.25) {
            string? color = EnsureHashPrefix(WordRunColor.Resolve(fillColor ?? OfficeColor.White, paragraph._document).ToRgbHex());
            OfficeXmlNode shape = AddVmlGeometry(paragraph, "roundrect", "RoundedRect", width, height, color);
            shape.SetAttribute("arcsize", ((int)Math.Round(arcSize * 65536d)).ToString(CultureInfo.InvariantCulture) + "f");
            return new WordShape(paragraph, shape);
        }

        internal static WordShape AddVmlLine(WordParagraph paragraph, OfficeLength startX, OfficeLength startY, OfficeLength endX,
            OfficeLength endY, OfficeColor? color = null, OfficeLength? strokeWeight = null) {
            OfficeXmlNode line = NewVmlElement(paragraph, "line", "Line");
            line.SetAttribute("style", "mso-wrap-style:square");
            line.SetAttribute("from", FormatVmlLength(startX) + "," + FormatVmlLength(startY));
            line.SetAttribute("to", FormatVmlLength(endX) + "," + FormatVmlLength(endY));
            line.SetAttribute("strokecolor", EnsureHashPrefix(WordRunColor.Resolve(color ?? OfficeColor.Black, paragraph._document).ToRgbHex()));
            line.SetAttribute("strokeweight", FormatVmlLength(strokeWeight ?? OfficeLength.Points(1)));
            return new WordShape(paragraph, AttachVml(paragraph, line));
        }

        internal static WordShape AddVmlPolygon(WordParagraph paragraph, string points, OfficeColor fill, OfficeColor stroke) {
            ArgumentException.ThrowIfNullOrWhiteSpace(points);
            OfficeXmlNode polygon = NewVmlElement(paragraph, "polyline", "Polygon");
            polygon.SetAttribute("style", "mso-wrap-style:square");
            polygon.SetAttribute("points", points);
            polygon.SetAttribute("fillcolor", EnsureHashPrefix(WordRunColor.Resolve(fill, paragraph._document).ToRgbHex()));
            polygon.SetAttribute("strokecolor", EnsureHashPrefix(WordRunColor.Resolve(stroke, paragraph._document).ToRgbHex()));
            return new WordShape(paragraph, AttachVml(paragraph, polygon));
        }

        private static OfficeXmlNode AddVmlGeometry(WordParagraph paragraph, string name, string id, OfficeLength width, OfficeLength height, string? fill) {
            OfficeXmlNode shape = NewVmlElement(paragraph, name, id);
            shape.SetAttribute("style", $"width:{FormatVmlLength(width)};height:{FormatVmlLength(height)};mso-wrap-style:square");
            shape.SetAttribute("fillcolor", fill);
            shape.SetAttribute("stroked", "f");
            return AttachVml(paragraph, shape);
        }

        private static OfficeXmlNode NewVmlElement(WordParagraph paragraph, string name, string id) {
            OfficeXmlNode shape = paragraph.ParagraphNode.CreateElement(WordXml.V, name);
            shape.SetAttribute("id", id + Guid.NewGuid().ToString("N"));
            return shape;
        }

        private static OfficeXmlNode AttachVml(WordParagraph paragraph, OfficeXmlNode shape) {
            OfficeXmlNode picture = paragraph.ParagraphNode.CreateElement(WordXml.W, "pict");
            picture.Append(shape);
            return paragraph.AppendInlineDrawing(picture).Child(WordXml.V, shape.LocalName);
        }

        internal static WordShape AddDrawingShape(WordParagraph paragraph, OfficePresetShapeType shapeType, OfficeLength width,
            OfficeLength height, OfficeLength? left = null, OfficeLength? top = null) {
            if (width <= OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(width), "Width must be positive.");
            if (height <= OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(height), "Height must be positive.");
            if (left < OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(left), "Left offset cannot be negative.");
            if (top < OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(top), "Top offset cannot be negative.");
            long cx = width.ToEmus();
            long cy = height.ToEmus();
            OfficeXmlNode drawing = paragraph.ParagraphNode.CreateElement(WordXml.W, "drawing");
            OfficeXmlNode graphic = drawing.CreateElement(WordXml.A, "graphic");
            OfficeXmlNode data = AddShapeChild(graphic, WordXml.A, "graphicData");
            data.SetAttribute("uri", WordXml.Wps);
            data.Append(BuildWpsShape(graphic, cx, cy, shapeType));
            OfficeXmlNode frame = BuildShapeFrame(drawing, cx, cy, left?.ToEmus(), top?.ToEmus(), graphic,
                WordDrawingIdAllocator.Reserve(paragraph._document));
            drawing.Append(frame);
            return new WordShape(paragraph, paragraph.AppendInlineDrawing(drawing));
        }

        internal static OfficeXmlNode BuildWpsShape(OfficeXmlNode owner, long cx, long cy, OfficePresetShapeType shapeType) {
            OfficeXmlNode shape = owner.CreateElement(WordXml.Wps, "wsp", "wps");
            OfficeXmlNode nonVisual = AddWps(shape, "cNvSpPr");
            AddShapeChild(nonVisual, WordXml.A, "spLocks").SetAttribute("noChangeArrowheads", "1");
            OfficeXmlNode properties = AddWps(shape, "spPr");
            OfficeXmlNode transform = AddShapeChild(properties, WordXml.A, "xfrm");
            OfficeXmlNode offset = AddShapeChild(transform, WordXml.A, "off");
            offset.SetAttribute("x", "0");
            offset.SetAttribute("y", "0");
            WriteShapeExtent(AddShapeChild(transform, WordXml.A, "ext"), cx, cy);
            OfficeXmlNode preset = AddShapeChild(properties, WordXml.A, "prstGeom");
            preset.SetAttribute("prst", shapeType.ToOpenXmlToken());
            OfficeXmlNode adjustments = AddShapeChild(preset, WordXml.A, "avLst");
            if (shapeType == OfficePresetShapeType.RoundRectangle) {
                OfficeXmlNode guide = AddShapeChild(adjustments, WordXml.A, "gd");
                guide.SetAttribute("name", "adj");
                guide.SetAttribute("fmla", "val 16667");
            }
            OfficeXmlNode body = AddWps(shape, "bodyPr");
            foreach ((string name, string value) in TextBodyAttributes) body.SetAttribute(name, value);
            AddShapeChild(body, WordXml.A, "noAutofit");
            return shape;
        }

        private static readonly (string Name, string Value)[] TextBodyAttributes = {
            ("rot", "0"), ("spcFirstLastPara", "0"), ("vertOverflow", "overflow"), ("horzOverflow", "overflow"),
            ("vert", "horz"), ("wrap", "square"), ("lIns", "91440"), ("tIns", "45720"), ("rIns", "91440"),
            ("bIns", "45720"), ("numCol", "1"), ("spcCol", "0"), ("rtlCol", "0"), ("fromWordArt", "0"),
            ("anchor", "ctr"), ("anchorCtr", "0"), ("forceAA", "0"), ("compatLnSpc", "1")
        };

        internal static OfficeXmlNode BuildShapeFrame(OfficeXmlNode drawing, long cx, long cy, long? x, long? y, OfficeXmlNode graphic, uint id) {
            bool anchored = x.HasValue;
            OfficeXmlNode frame = drawing.CreateElement(WordXml.Wp, anchored ? "anchor" : "inline");
            foreach (string name in new[] { "distT", "distB", "distL", "distR" }) frame.SetAttribute(name, "0");
            if (anchored) {
                foreach ((string name, string value) in AnchorAttributes) frame.SetAttribute(name, value);
                OfficeXmlNode point = AddShapeChild(frame, WordXml.Wp, "simplePos");
                point.SetAttribute("x", "0");
                point.SetAttribute("y", "0");
                WriteAnchorAxis(frame, "positionH", x.GetValueOrDefault());
                WriteAnchorAxis(frame, "positionV", y.GetValueOrDefault());
            }
            WriteShapeExtent(AddShapeChild(frame, WordXml.Wp, "extent"), cx, cy);
            OfficeXmlNode effect = AddShapeChild(frame, WordXml.Wp, "effectExtent");
            foreach (string name in new[] { "l", "t", "r", "b" }) effect.SetAttribute(name, "0");
            if (anchored) WordWrapTextImage.AppendWrap(frame, WordTextWrapping.Square);
            OfficeXmlNode props = AddShapeChild(frame, WordXml.Wp, "docPr");
            props.SetUInt32Attribute("id", id);
            props.SetAttribute("name", "Shape");
            OfficeXmlNode nonVisual = AddShapeChild(frame, WordXml.Wp, "cNvGraphicFramePr");
            AddShapeChild(nonVisual, WordXml.A, "graphicFrameLocks").SetAttribute("noChangeAspect", "1");
            frame.Append(graphic);
            return frame;
        }

        private static readonly (string Name, string Value)[] AnchorAttributes = {
            ("simplePos", "0"), ("relativeHeight", "0"), ("behindDoc", "0"), ("locked", "0"),
            ("layoutInCell", "1"), ("allowOverlap", "1")
        };

        private static void WriteShapeExtent(OfficeXmlNode extent, long cx, long cy) {
            extent.SetInt64Attribute("cx", cx);
            extent.SetInt64Attribute("cy", cy);
        }

        private static void WriteAnchorAxis(OfficeXmlNode frame, string name, long offset) {
            OfficeXmlNode position = AddShapeChild(frame, WordXml.Wp, name);
            position.SetAttribute("relativeFrom", "page");
            AddShapeChild(position, WordXml.Wp, "posOffset").SetInnerText(offset.ToString(CultureInfo.InvariantCulture));
        }

        private static OfficeXmlNode AddWps(OfficeXmlNode shape, string name) => shape.Append(shape.CreateElement(WordXml.Wps, name, "wps"));

        internal static long ToEmuChecked(double points, string paramName) {
            // reject NaN/Infinity and absurd negatives early
            if (double.IsNaN(points) || double.IsInfinity(points))
                throw new ArgumentOutOfRangeException(paramName, "Value must be a finite number.");
            // Convert using checked bounds to avoid long overflow
            double emu = points * EmusPerPoint;
            if (emu > long.MaxValue || emu < long.MinValue)
                throw new ArgumentOutOfRangeException(paramName, "Value is too large for EMU conversion.");
            return (long)Math.Round(emu);
        }

        internal static void ValidateDimensions(double widthPt, double heightPt) {
            if (widthPt <= 0) throw new ArgumentOutOfRangeException(nameof(widthPt), "Width must be positive.");
            if (heightPt <= 0) throw new ArgumentOutOfRangeException(nameof(heightPt), "Height must be positive.");
        }

        internal static void ValidatePosition(double leftPt, double topPt) {
            if (leftPt < 0) throw new ArgumentOutOfRangeException(nameof(leftPt), "Left offset cannot be negative.");
            if (topPt < 0) throw new ArgumentOutOfRangeException(nameof(topPt), "Top offset cannot be negative.");
        }

        private static string? EnsureHashPrefix(string? color) {
            if (string.IsNullOrEmpty(color)) return color;
            return color!.StartsWith("#", StringComparison.Ordinal) ? color : "#" + color;
        }

        /// <summary>Formats an exact shared length as invariant VML point text, without display rounding.</summary>
        internal static string FormatVmlLength(OfficeLength value) =>
            (value.ToEmus() / 12700m).ToString(CultureInfo.InvariantCulture) + "pt";

        /// <summary>Gets or sets the VML shape identifier.</summary>
        public string Id { get => VmlShapeNode.Attribute("id") ?? string.Empty; set => SetVml("id", value); }

        /// <summary>Gets or sets the shape's accessible title.</summary>
        public string? AltTextTitle {
            get => VmlShapeNode.IsNone ? DrawingDocProperties.Attribute("title") : VmlShapeNode.Attribute("title");
            set => SetAccessibility("title", "title", value);
        }

        /// <summary>Gets or sets the shape's alternative text.</summary>
        public string? AltText {
            get => VmlShapeNode.IsNone ? DrawingDocProperties.Attribute("descr") : VmlShapeNode.Attribute("alt");
            set => SetAccessibility("descr", "alt", value);
        }

        private OfficeXmlNode DrawingDocProperties {
            get {
                OfficeXmlNode drawing = ShapeDrawingNode;
                if (drawing.IsNone) return default;
                OfficeXmlNode frame = WordAlternateContentResolver.EffectiveChild(drawing, WordXml.Wp, "inline");
                if (frame.IsNone) frame = WordAlternateContentResolver.EffectiveChild(drawing, WordXml.Wp, "anchor");
                return frame.IsNone ? default : frame.Child(WordXml.Wp, "docPr");
            }
        }

        private void SetAccessibility(string drawingAttribute, string vmlAttribute, string? value) {
            string? token = string.IsNullOrEmpty(value) ? null : value;
            if (!VmlShapeNode.IsNone) {
                SetVml(vmlAttribute, token);
                return;
            }
            OfficeXmlNode properties = DrawingDocProperties;
            if (properties.IsNone) return;
            properties.SetAttribute(drawingAttribute, token);
            MarkShapeChanged();
        }

        /// <summary>Gets or sets the VML shape's visibility.</summary>
        public bool? Hidden {
            get => GetStyleValue("visibility") is { Length: > 0 } value ? value == "hidden" : null;
            set {
                if (!value.HasValue) RemoveStyleValue("visibility");
                else SetStyleValue("visibility", value.Value ? "hidden" : "visible");
            }
        }

        internal double? StrokeWidthPoints => StrokeWidth?.ToPoints();

        /// <summary>Gets or sets the corner roundness of a VML rounded rectangle.</summary>
        public double? ArcSize {
            get {
                string? value = VmlShapeNode.Is(WordXml.V, "roundrect") ? VmlShapeNode.Attribute("arcsize")?.TrimEnd('f') : null;
                return value != null && double.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out double size) ? size / 65536d : null;
            }
            set {
                if (value.HasValue && VmlShapeNode.Is(WordXml.V, "roundrect"))
                    SetVml("arcsize", ((int)Math.Round(value.Value * 65536d)).ToString(CultureInfo.InvariantCulture) + "f");
            }
        }

        /// <summary>Gets or sets whether Word draws the VML outline.</summary>
        public bool? Stroked {
            get => VmlShapeNode.Attribute("stroked") switch {
                "t" => true, "f" => false, string value => WordXml.ParseBoolean(value), _ => null
            };
            set => SetVml("stroked", value.HasValue ? value.Value ? "t" : "f" : null);
        }

        private string? GetStyle() => VmlShapeNode.Attribute("style");
        private void SetStyle(string style) => SetVml("style", style);
        private void SetVml(string attribute, string? value) {
            if (VmlShapeNode.IsNone) return;
            OfficeXmlNode shape = VmlShapeNode;
            shape.SetAttribute(attribute, value);
            if (attribute == "id") WordDrawingOccurrence.RecordVmlIdentity(shape);
            MarkShapeChanged();
        }

        // Style names are written in any case and may have spaces around them.
        private static bool IsStyleName(string text, string name) => string.Equals(text.Trim(), name, StringComparison.OrdinalIgnoreCase);

        private string? GetStyleValue(string name) {
            var style = GetStyle();
            if (style is not { Length: > 0 } s) return null;
            foreach (var part in s.Split(';')) {
                var kv = part.Split(':');
                if (kv.Length == 2 && IsStyleName(kv[0], name)) return kv[1].Trim();
            }
            return null;
        }

        /// <summary>
        /// Gets or sets the stacking order of a VML shape (style "z-index"). DrawingML shapes keep their anchor order.
        /// </summary>
        public int? ZOrder {
            get {
                var v = GetStyleValue("z-index");
                if (string.IsNullOrEmpty(v)) return null;
                if (int.TryParse(v, out var n)) return n;
                return null;
            }
            set {
                if (value == null) {
                    RemoveStyleValue("z-index");
                } else {
                    SetStyleValue("z-index", value.Value.ToString(System.Globalization.CultureInfo.InvariantCulture));
                }
            }
        }

        private void SetStyleValue(string name, string value) => SetStyle(WithStyleValue(GetStyle(), name, value));

        private void RemoveStyleValue(string name) {
            if (GetStyle() is { Length: > 0 } style) SetStyle(WithStyleValue(style, name, null));
        }

        /// <summary>The style with one value replaced, added, or removed when <paramref name="value"/> is null.</summary>
        private static string WithStyleValue(string? style, string name, string? value) {
            var parts = (style ?? string.Empty).Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries).ToList();
            int index = value == null ? -1 : parts.FindIndex(part => part.Split(':') is { Length: 2 } pair && IsStyleName(pair[0], name));
            if (index >= 0) parts[index] = $"{name}:{value}";
            else if (value != null) parts.Add($"{name}:{value}");
            else parts.RemoveAll(part => IsStyleName(part.Split(':')[0], name));
            return string.Join(";", parts);
        }

        /// <summary>
        /// Width of the shape in points.
        /// </summary>
        internal double WidthPoints {
            get => WordVmlImageGeometry.ReadPoints(GetStyleValue("width")) ?? 0D;
            set => SetStyleValue("width", $"{value.ToString(CultureInfo.InvariantCulture)}pt");
        }

        /// <summary>
        /// Height of the shape in points.
        /// </summary>
        internal double HeightPoints {
            get => WordVmlImageGeometry.ReadPoints(GetStyleValue("height")) ?? 0D;
            set => SetStyleValue("height", $"{value.ToString(CultureInfo.InvariantCulture)}pt");
        }

        /// <summary>
        /// Left position of the shape in points. Returns null when not explicitly set.
        /// </summary>
        internal double? LeftPoints {
            get => WordVmlImageGeometry.ReadPoints(GetStyleValue("margin-left"));
            set {
                if (value == null) {
                    RemoveStyleValue("margin-left");
                } else {
                    SetStyleValue("margin-left", $"{value.Value.ToString(CultureInfo.InvariantCulture)}pt");
                    if (GetStyleValue("position") == null) SetStyleValue("position", "absolute");
                }
            }
        }

        /// <summary>
        /// Top position of the shape in points. Returns null when not explicitly set.
        /// </summary>
        internal double? TopPoints {
            get => WordVmlImageGeometry.ReadPoints(GetStyleValue("margin-top"));
            set {
                if (value == null) {
                    RemoveStyleValue("margin-top");
                } else {
                    SetStyleValue("margin-top", $"{value.Value.ToString(CultureInfo.InvariantCulture)}pt");
                    if (GetStyleValue("position") == null) SetStyleValue("position", "absolute");
                }
            }
        }

        private const double DrawingAngleUnitsPerDegree = 60000D;

        /// <summary>
        /// Rotation of the shape in degrees. Returns null when not set.
        /// </summary>
        public double? Rotation {
            get {
                if (!ShapeDrawingNode.IsNone)
                    return DrawingShapeProperties.Child(WordXml.A, "xfrm").Int32Attribute("rot") is int rot ? rot / DrawingAngleUnitsPerDegree : null;
                var v = GetStyleValue("rotation");
                if (v is not { Length: > 0 } text) return null;
                // "fd" counts 65536ths of a degree.
                bool fraction = text.EndsWith("fd", StringComparison.OrdinalIgnoreCase);
                if (fraction) text = text.Substring(0, text.Length - 2);
                return OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(text, System.Globalization.NumberStyles.Float, CultureInfo.InvariantCulture, out double degrees)
                    ? fraction ? degrees / 65536D : degrees : null;
            }
            set {
                OfficeXmlNode properties = DrawingShapeProperties;
                if (!properties.IsNone) {
                    int? angle = value.HasValue
                        ? checked((int)Math.Round(value.Value * DrawingAngleUnitsPerDegree, MidpointRounding.AwayFromZero)) : null;
                    OfficeXmlNode transform = angle.HasValue ? properties.GetOrPrependChild(WordXml.A, "xfrm") : properties.Child(WordXml.A, "xfrm");
                    OfficeXmlNode frame = OwnFrame;
                    (long, long) room = WordRotatedFrame.Room(frame, Rotation);
                    if (!transform.IsNone) transform.SetInt32Attribute("rot", angle);
                    if (!frame.IsNone) WordRotatedFrame.Update(frame, room, WordRotatedFrame.Room(frame, Rotation));
                    // Readers without DrawingML shapes take the older copy of the same shape. With several shapes in the block,
                    // nothing says which copy belongs to this one.
                    OfficeXmlNode alternate = frame.IsNone ? default : ShapeDrawingNode.Ancestor(WordXml.Mc, "AlternateContent");
                    OfficeXmlNode[] copies = alternate.IsNone || alternate.Child(WordXml.Mc, "Choice").DescendantElements().Count(node => node.IsW("drawing")) != 1 ? [] :
                        alternate.Child(WordXml.Mc, "Fallback").DescendantElements().Where(node => node.IsW("pict")).SelectMany(picture => picture.Elements())
                            .Where(node => node.NamespaceId == WordXml.V && node.Attribute("style") != null).ToArray();
                    if (copies.Length == 1)
                        copies[0].SetAttribute("style", WithStyleValue(copies[0].Attribute("style"), "rotation",
                            value.HasValue ? OfficeIMO.Core.Internal.OfficeRoundTripText.FormatPositional(value.Value) : null));
                    MarkShapeChanged();
                }
                if (value == null) {
                    RemoveStyleValue("rotation");
                } else {
                    SetStyleValue("rotation", OfficeIMO.Core.Internal.OfficeRoundTripText.FormatPositional(value.Value));
                }
            }
        }

        /// <summary>Removes the shape from its paragraph.</summary>
        public void Remove() {
            OfficeXmlNode shape = ShapeDrawingNode.IsNone ? VmlShapeNode : ShapeDrawingNode;
            if (shape.IsNone) return;
            OfficeXmlNode parent = shape.Parent;
            if (parent.Is(WordXml.W, "pict") && parent.FirstChild == parent.LastChild) parent.Remove();
            else shape.Remove();
            MarkShapeChanged();
        }

        private void MarkShapeChanged() => _wordParagraph.MarkInlineEdit(ShapeDrawingNode.IsNone ? VmlShapeNode : ShapeDrawingNode);
    }
}
