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

        /// <summary>Adds a VML ellipse.</summary>
        public static WordShape AddEllipse(WordParagraph paragraph, OfficeLength width, OfficeLength height, OfficeColor? fillColor = null) {
            string? color = EnsureHashPrefix(WordRunColor.Resolve(fillColor ?? OfficeColor.White, paragraph._document).ToRgbHex());
            return new WordShape(paragraph, AddVmlGeometry(paragraph, "oval", "Ellipse", width, height, color));
        }

        /// <summary>Adds a VML rounded rectangle.</summary>
        public static WordShape AddRoundedRectangle(WordParagraph paragraph, OfficeLength width, OfficeLength height,
            OfficeColor? fillColor = null, double arcSize = 0.25) {
            string? color = EnsureHashPrefix(WordRunColor.Resolve(fillColor ?? OfficeColor.White, paragraph._document).ToRgbHex());
            OfficeXmlNode shape = AddVmlGeometry(paragraph, "roundrect", "RoundedRect", width, height, color);
            shape.SetAttribute("arcsize", ((int)Math.Round(arcSize * 65536d)).ToString(CultureInfo.InvariantCulture) + "f");
            return new WordShape(paragraph, shape);
        }

        /// <summary>Adds a VML line with the given endpoints.</summary>
        public static WordShape AddLine(WordParagraph paragraph, OfficeLength startX, OfficeLength startY, OfficeLength endX,
            OfficeLength endY, OfficeColor? color = null, OfficeLength? strokeWeight = null) {
            OfficeXmlNode line = NewVmlElement(paragraph, "line", "Line");
            line.SetAttribute("style", "mso-wrap-style:square");
            line.SetAttribute("from", FormatVmlLength(startX) + "," + FormatVmlLength(startY));
            line.SetAttribute("to", FormatVmlLength(endX) + "," + FormatVmlLength(endY));
            line.SetAttribute("strokecolor", EnsureHashPrefix(WordRunColor.Resolve(color ?? OfficeColor.Black, paragraph._document).ToRgbHex()));
            line.SetAttribute("strokeweight", FormatVmlLength(strokeWeight ?? OfficeLength.Points(1)));
            return new WordShape(paragraph, AttachVml(paragraph, line));
        }

        /// <summary>Adds a VML polygon using the supplied points and colors.</summary>
        public static WordShape AddPolygon(WordParagraph paragraph, string points, string fillColor = "#FFFFFF", string strokeColor = "#000000") {
            OfficeXmlNode polygon = NewVmlElement(paragraph, "polyline", "Polygon");
            polygon.SetAttribute("style", "mso-wrap-style:square");
            polygon.SetAttribute("points", points);
            polygon.SetAttribute("fillcolor", EnsureHashPrefix(fillColor));
            polygon.SetAttribute("strokecolor", EnsureHashPrefix(strokeColor));
            return new WordShape(paragraph, AttachVml(paragraph, polygon));
        }

        /// <summary>Adds a VML polygon using the supplied Office colors.</summary>
        public static WordShape AddPolygon(WordParagraph paragraph, string points, OfficeColor fillColor, OfficeColor strokeColor) =>
            AddPolygon(paragraph, points, WordRunColor.Resolve(fillColor, paragraph._document).ToRgbHex(),
                WordRunColor.Resolve(strokeColor, paragraph._document).ToRgbHex());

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

        /// <summary>Adds an inline DrawingML shape.</summary>
        public static WordShape AddDrawingShape(WordParagraph paragraph, WordShapeType shapeType, OfficeLength width, OfficeLength height) =>
            AddDrawingShape(paragraph, shapeType, width, height, null, null);

        /// <summary>Adds a DrawingML shape anchored to a position on the page.</summary>
        public static WordShape AddDrawingShapeAnchored(WordParagraph paragraph, WordShapeType shapeType, OfficeLength width,
            OfficeLength height, OfficeLength left, OfficeLength top) => AddDrawingShape(paragraph, shapeType, width, height, left, top);

        private static WordShape AddDrawingShape(WordParagraph paragraph, WordShapeType shapeType, OfficeLength width,
            OfficeLength height, OfficeLength? left, OfficeLength? top) {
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

        internal static OfficeXmlNode BuildWpsShape(OfficeXmlNode owner, long cx, long cy, WordShapeType shapeType) {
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
            preset.SetAttribute("prst", PresetToken(shapeType));
            OfficeXmlNode adjustments = AddShapeChild(preset, WordXml.A, "avLst");
            if (shapeType == WordShapeType.RoundedRectangle) {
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

        private static string PresetToken(WordShapeType type) => type switch {
            WordShapeType.Line => "line", WordShapeType.Ellipse => "ellipse", WordShapeType.Rectangle => "rect",
            WordShapeType.RoundedRectangle => "roundRect", WordShapeType.Triangle => "triangle", WordShapeType.Diamond => "diamond",
            WordShapeType.Pentagon => "pentagon", WordShapeType.Hexagon => "hexagon", WordShapeType.Parallelogram => "parallelogram",
            WordShapeType.Trapezoid => "trapezoid", WordShapeType.Chevron => "chevron", WordShapeType.Plus => "plus",
            WordShapeType.RightArrow => "rightArrow", WordShapeType.LeftArrow => "leftArrow", WordShapeType.UpArrow => "upArrow",
            WordShapeType.DownArrow => "downArrow", WordShapeType.LeftRightArrow => "leftRightArrow", WordShapeType.Star5 => "star5",
            WordShapeType.Heart => "heart", WordShapeType.Cloud => "cloud", WordShapeType.Donut => "donut", WordShapeType.Can => "can",
            WordShapeType.Cube => "cube", _ => throw new ArgumentOutOfRangeException(nameof(type), type, null)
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
            if (anchored) WordWrapTextImage.AppendWrap(frame, WordImageTextWrapping.Square);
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

        /// <summary>Gets or sets the optional VML shape title.</summary>
        public string? Title { get => VmlShapeNode.Attribute("title"); set => SetVml("title", value); }

        /// <summary>Gets or sets the VML shape's alternative text.</summary>
        public string? Description { get => VmlShapeNode.Attribute("alt"); set => SetVml("alt", value); }

        /// <summary>Gets or sets the VML shape's visibility.</summary>
        public bool? Hidden {
            get => GetStyleValue("visibility") is { Length: > 0 } value ? value == "hidden" : null;
            set {
                if (!value.HasValue) RemoveStyleValue("visibility");
                else SetStyleValue("visibility", value.Value ? "hidden" : "visible");
            }
        }

        internal double? StrokeWeightPoints => StrokeWeight?.ToPoints();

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

        private string? GetStyleValue(string name) {
            var style = GetStyle();
            if (style is not { Length: > 0 } s) return null;
            foreach (var part in s.Split(';')) {
                var kv = part.Split(':');
                if (kv.Length == 2 && kv[0] == name) return kv[1];
            }
            return null;
        }

        /// <summary>
        /// Gets or sets the z-index for VML shapes (style "z-index"). DrawingML is not affected.
        /// </summary>
        public int? ZIndex {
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

        private void SetStyleValue(string name, string value) {
            var style = GetStyle() ?? string.Empty;
            var parts = style.Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries).ToList();
            bool updated = false;
            for (int i = 0; i < parts.Count; i++) {
                var kv = parts[i].Split(':');
                if (kv.Length == 2 && kv[0] == name) {
                    parts[i] = $"{name}:{value}";
                    updated = true;
                    break;
                }
            }
            if (!updated) parts.Add($"{name}:{value}");
            SetStyle(string.Join(";", parts));
        }

        private void RemoveStyleValue(string name) {
            var style = GetStyle();
            if (style is not { Length: > 0 } s) return;
            var parts = s.Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries).ToList();
            parts.RemoveAll(p => p.Split(':').FirstOrDefault() == name);
            SetStyle(string.Join(";", parts));
        }

        /// <summary>
        /// Width of the shape in points.
        /// </summary>
        internal double WidthPoints {
            get {
                var v = GetStyleValue("width");
                if (v is { Length: > 0 } s) return OfficeIMO.Core.Internal.OfficeRoundTripText.ParseDouble(s.Replace("pt", string.Empty), System.Globalization.NumberStyles.Float | System.Globalization.NumberStyles.AllowThousands, CultureInfo.InvariantCulture);
                return 0;
            }
            set => SetStyleValue("width", $"{value.ToString(CultureInfo.InvariantCulture)}pt");
        }

        /// <summary>
        /// Height of the shape in points.
        /// </summary>
        internal double HeightPoints {
            get {
                var v = GetStyleValue("height");
                if (v is { Length: > 0 } s) return OfficeIMO.Core.Internal.OfficeRoundTripText.ParseDouble(s.Replace("pt", string.Empty), System.Globalization.NumberStyles.Float | System.Globalization.NumberStyles.AllowThousands, CultureInfo.InvariantCulture);
                return 0;
            }
            set => SetStyleValue("height", $"{value.ToString(CultureInfo.InvariantCulture)}pt");
        }

        /// <summary>
        /// Left position of the shape in points. Returns null when not explicitly set.
        /// </summary>
        internal double? LeftPoints {
            get {
                var v = GetStyleValue("margin-left");
                if (v is not { Length: > 0 } s) return null;
                return OfficeIMO.Core.Internal.OfficeRoundTripText.ParseDouble(s.Replace("pt", string.Empty), System.Globalization.NumberStyles.Float | System.Globalization.NumberStyles.AllowThousands, CultureInfo.InvariantCulture);
            }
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
            get {
                var v = GetStyleValue("margin-top");
                if (v is not { Length: > 0 } s) return null;
                return OfficeIMO.Core.Internal.OfficeRoundTripText.ParseDouble(s.Replace("pt", string.Empty), System.Globalization.NumberStyles.Float | System.Globalization.NumberStyles.AllowThousands, CultureInfo.InvariantCulture);
            }
            set {
                if (value == null) {
                    RemoveStyleValue("margin-top");
                } else {
                    SetStyleValue("margin-top", $"{value.Value.ToString(CultureInfo.InvariantCulture)}pt");
                    if (GetStyleValue("position") == null) SetStyleValue("position", "absolute");
                }
            }
        }

        /// <summary>
        /// Rotation of the shape in degrees. Returns null when not set.
        /// </summary>
        public double? Rotation {
            get {
                var v = GetStyleValue("rotation");
                if (string.IsNullOrEmpty(v)) return null;
                return OfficeIMO.Core.Internal.OfficeRoundTripText.ParseDouble(v, System.Globalization.NumberStyles.Float | System.Globalization.NumberStyles.AllowThousands, CultureInfo.InvariantCulture);
            }
            set {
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
