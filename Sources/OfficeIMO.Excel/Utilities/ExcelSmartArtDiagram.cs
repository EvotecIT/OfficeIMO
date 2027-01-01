using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.Utilities {
    /// <summary>A worksheet SmartArt diagram as the shapes of the drawing that Office stored beside its data.</summary>
    internal sealed class ExcelSmartArtDiagram {
        private const int A = OfficeXmlNamespaces.DrawingML;
        private const int Xdr = OfficeXmlNamespaces.SpreadsheetDrawing;
        private const long MaximumXmlCharacters = 16L * 1024L * 1024L;

        internal ExcelSmartArtDiagram(double width, double height, IReadOnlyList<Shape> shapes, IReadOnlyList<string> omissions) {
            Width = width;
            Height = height;
            Shapes = shapes;
            Omissions = omissions;
        }

        /// <summary>The width the shapes are laid out in, in pixels.</summary>
        internal double Width { get; }
        /// <summary>The height the shapes are laid out in, in pixels.</summary>
        internal double Height { get; }
        /// <summary>The shapes in drawing order.</summary>
        internal IReadOnlyList<Shape> Shapes { get; }
        /// <summary>The shapes that cannot be drawn, each with the reason.</summary>
        internal IReadOnlyList<string> Omissions { get; }

        internal string Text => string.Join(Environment.NewLine, Shapes.SelectMany(static shape => shape.Paragraphs)
            .Select(static paragraph => paragraph.Text).Where(static text => !string.IsNullOrWhiteSpace(text)));

        /// <summary>One shape with its frame in the diagram, in pixels, and its paragraphs.</summary>
        internal sealed class Shape {
            internal Shape(ExcelWorksheetDrawingObjectInfo info, double x, double y, double width, double height, IReadOnlyList<ExcelSmartArtParagraph> paragraphs) {
                Info = info;
                X = x;
                Y = y;
                Width = width;
                Height = height;
                Paragraphs = paragraphs;
            }

            internal ExcelWorksheetDrawingObjectInfo Info { get; }
            internal double X { get; }
            internal double Y { get; }
            internal double Width { get; }
            internal double Height { get; }
            internal IReadOnlyList<ExcelSmartArtParagraph> Paragraphs { get; }
        }

        /// <summary>
        /// Reads the stored drawing of a SmartArt frame as a detached group of worksheet shapes. A diagram whose stored drawing is
        /// missing, damaged or no longer shows its text is laid out by the definition in the file. False when the frame holds no
        /// diagram or that isn't possible either.
        /// </summary>
        /// <param name="frame">The graphic frame.</param>
        /// <param name="workbookPart">The workbook, for its theme.</param>
        /// <param name="drawingPart">The worksheet drawing that holds the frame.</param>
        /// <param name="width">Width of the frame in EMUs.</param>
        /// <param name="height">Height of the frame in EMUs.</param>
        /// <param name="group">The group, whose child space is the frame.</param>
        /// <param name="storedDrawing">The part of the stored drawing, which its pictures belong to.</param>
        internal static bool TryReadShapes(OfficeXmlNode frame, ExcelPartRef workbookPart, ExcelPartRef drawingPart, long width, long height,
            out OfficeXmlNode group, out ExcelPartRef storedDrawing) {
            group = default;
            storedDrawing = default;
            if (width <= 0L || height <= 0L) return false;
            OfficeXmlNode diagram = ExcelDrawingMarkup.Descendants(frame).FirstOrDefault(static node => node.Is(OfficeXmlNamespaces.Diagram, "relIds"));
            ExcelPartRef dataPart = diagram.Exists ? drawingPart.GetPartById(diagram.Attribute(OfficeXmlNamespaces.Relationships, "dm")) : default;
            if (!dataPart.Exists) return false;
            try {
                // A smaller limit that the workbook was opened with also holds for the parts read here.
                long maximumCharacters = drawingPart.MaxCharactersInPart is > 0L and < MaximumXmlCharacters and var limit ? limit : MaximumXmlCharacters;
                XDocument data;
                using (Stream stream = dataPart.OpenRead())
                using (XmlReader reader = XmlReader.Create(stream, new XmlReaderSettings {
                    DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = maximumCharacters
                })) data = XDocument.Load(reader);
                storedDrawing = drawingPart.GetPartById(OfficeSmartArtDrawing.FindDrawingRelationship(data));
                OfficeXmlNode colors = ExcelThemeColorResolver.FindColorScheme(workbookPart.Theme.Root);
                IReadOnlyDictionary<string, OfficeColor>? textColors = null;
                if (TryReadCurrentDrawing(data, storedDrawing, maximumCharacters, out OfficeXmlTree drawing, out int shapes)) {
                    textColors = OfficeSmartArtDrawing.ReadTextColors(data, ReadDefinition, colors, default, out _);
                } else {
                    string font = ExcelDrawingShapeReader.ResolveThemeFontFamily("+mn-lt", workbookPart) ?? "Calibri";
                    if (!OfficeSmartArtDrawing.TryCalculate(data, ReadDefinition, width, height, font, colors, default, out XDocument calculated, out _, true)) return false;
                    storedDrawing = dataPart;
                    drawing = OfficeSmartArtDrawing.Parse(calculated.Root!);
                    shapes = OfficeSmartArtDrawing.FindShapeTree(drawing);
                }
                OfficeXmlNode transform = frame.Child(Xdr, "xfrm");
                OfficeXmlTree output = OfficeSmartArtDrawing.CreateGroup(drawing, shapes, Xdr, string.Empty,
                    new OfficeSmartArtDrawing.Frame(0L, 0L, width, height, transform.Int32Attribute("rot") ?? 0,
                        transform.BooleanAttribute("flipH") == true, transform.BooleanAttribute("flipV") == true),
                    colors, default, textColors);
                group = new OfficeXmlNode(output, output.Root);
                return true;

                XElement? ReadDefinition(string name) {
                    ExcelPartRef part = drawingPart.GetPartById(diagram.Attribute(OfficeXmlNamespaces.Relationships, name));
                    if (!part.Exists) return null;
                    using Stream stream = part.OpenRead();
                    return OfficeSmartArtDrawing.ReadDefinition(stream, maximumCharacters);
                }
            } catch (Exception exception) when (exception is OfficeLimitExceededException or InvalidOperationException or InvalidDataException or
                FormatException or OverflowException or XmlException) {
                return false;
            }
        }

        private static bool TryReadCurrentDrawing(XDocument data, ExcelPartRef part, long maximumCharacters, out OfficeXmlTree drawing, out int shapes) {
            drawing = null!;
            shapes = OfficeXmlTree.NoNode;
            if (part.Kind != ExcelPartKind.DiagramPersistLayout) return false;
            try {
                using (Stream stream = part.OpenRead()) OfficeSmartArtDrawing.Validate(stream, maximumCharacters);
                OfficeXmlNode root = part.Root;
                drawing = root.Tree ?? OfficeSmartArtDrawing.Parse(root.OuterXml());
                shapes = OfficeSmartArtDrawing.FindShapeTree(drawing);
                return shapes != OfficeXmlTree.NoNode && OfficeSmartArtDrawing.MatchesDiagramText(data, drawing, shapes);
            } catch (Exception exception) when (exception is InvalidOperationException or InvalidDataException or FormatException or XmlException) {
                return false;
            }
        }

        /// <summary>The outline of a shape in a frame of the given size, or null when it is not supported.</summary>
        /// <param name="properties">The shape properties.</param>
        /// <param name="width">Width of the frame.</param>
        /// <param name="height">Height of the frame.</param>
        /// <param name="unitsPerPoint">How long a point is in the units of the frame.</param>
        internal static OfficePresetGeometry? CreateGeometry(OfficeXmlNode properties, double width, double height, double unitsPerPoint) {
            OfficeXmlNode custom = properties.Child(A, "custGeom");
            OfficePresetGeometry? geometry;
            if (custom.Exists) {
                return width > 0D && height > 0D
                    && OfficeDrawingGeometryReader.TryCreateCustomGeometry(custom, width, height, unitsPerPoint, unitsPerPoint, out geometry) ? geometry : null;
            }
            OfficeXmlNode preset = properties.Child(A, "prstGeom");
            return OfficeShapePresets.TryCreateGeometry(preset.Attribute("prst"), width, height,
                OfficeDrawingGeometryReader.ReadAdjustmentValues(preset.Child(A, "avLst")), out geometry, unitsPerPoint, unitsPerPoint) ? geometry : null;
        }
    }

    /// <summary>A paragraph of a SmartArt shape. Lengths are in points; spacing is a share of the font size unless it is a length.</summary>
    internal sealed class ExcelSmartArtParagraph {
        private const int A = OfficeXmlNamespaces.DrawingML;
        private const double DefaultFontSize = 18D;
        private const double SingleLineFactor = 1.2D;

        private readonly List<OfficeRichTextRun> _runs = new();
        private string? _bullet;
        private OfficeAlignment _alignment;
        private double _first, _continuation, _before, _after;
        private OfficeLineSpacing _lineSpacing;

        /// <summary>Reads the paragraphs of a text body, or none when it shows no text.</summary>
        internal static IReadOnlyList<ExcelSmartArtParagraph> Read(OfficeXmlNode shape, ExcelPartRef workbookPart) {
            OfficeXmlNode body = shape.Child(OfficeXmlNamespaces.SpreadsheetDrawing, "txBody");
            List<OfficeXmlNode> paragraphs = body.Children(A, "p").ToList();
            if (paragraphs.All(static paragraph => string.IsNullOrWhiteSpace(ExcelDrawingShapeReader.GetParagraphText(paragraph, "\n")))) return Array.Empty<ExcelSmartArtParagraph>();
            bool major = shape.Child(OfficeXmlNamespaces.SpreadsheetDrawing, "style").Child(A, "fontRef").Attribute("idx") == "major";
            string font = ExcelDrawingShapeReader.ResolveThemeFontFamily(major ? "+mj-lt" : "+mn-lt", workbookPart) ?? "Calibri";
            OfficeColor color = ExcelDrawingShapeReader.ResolveColor(
                ExcelDrawingShapeReader.GetStyleColor(shape.Child(OfficeXmlNamespaces.SpreadsheetDrawing, "spPr"), "fontRef"), workbookPart) ?? OfficeColor.Black;
            bool keepsOuterSpacing = body.Child(A, "bodyPr").BooleanAttribute("spcFirstLastPara") == true;
            // The scale that Office stored when it fitted the text. Fonts of a drawing need a size above zero.
            double fontScale = Math.Min(1D, Math.Max(0.001D, ReadStoredFontScale(shape) ?? 1D));
            double lineReduction = Math.Max(0D, ReadFit(shape, "lnSpcReduction") ?? 0D);
            var result = new List<ExcelSmartArtParagraph>(paragraphs.Count);
            for (int index = 0; index < paragraphs.Count; index++) {
                ExcelSmartArtParagraph paragraph = Read(paragraphs[index], font, color, fontScale, lineReduction, workbookPart);
                if (!keepsOuterSpacing && index == 0) paragraph._before = 0D;
                if (!keepsOuterSpacing && index == paragraphs.Count - 1) paragraph._after = 0D;
                result.Add(paragraph);
            }
            return result;
        }

        /// <summary>The share of their size that the letters of a shape are stored to show at, or null when none is stored.</summary>
        internal static double? ReadStoredFontScale(OfficeXmlNode shape) => ReadFit(shape, "fontScale");

        private static double? ReadFit(OfficeXmlNode shape, string name) =>
            OfficeDrawingColorTransforms.TryReadValue(shape.Child(OfficeXmlNamespaces.SpreadsheetDrawing, "txBody").Child(A, "bodyPr")
                .Child(A, "normAutofit").Attribute(name), out double share) ? share : null;

        private static ExcelSmartArtParagraph Read(OfficeXmlNode source, string font, OfficeColor color, double fontScale, double lineReduction, ExcelPartRef workbookPart) {
            var paragraph = new ExcelSmartArtParagraph();
            // The paragraph's own properties, then those of its list level.
            OfficeXmlNode properties = source.Child(A, "pPr"), level = ExcelDrawingShapeReader.GetListLevel(source);
            foreach (OfficeXmlNode child in source.Children()) {
                if (child.Is(A, "br")) Add(child, "\n");
                else if (child.Is(A, "r") || child.Is(A, "fld")) Add(child, child.ChildText(A, "t") ?? string.Empty);
            }
            bool hasText = paragraph._runs.Any(static run => run.Text.Length > 0);
            if (!hasText) {
                // An empty paragraph keeps the height of its mark.
                paragraph._runs.Clear();
                paragraph._runs.Add(CreateRun(source.Child(A, "endParaRPr"), string.Empty));
            }
            paragraph._alignment = (properties.Attribute("algn") ?? level.Attribute("algn")) switch {
                "ctr" => OfficeAlignment.Center,
                "r" => OfficeAlignment.Right,
                "just" or "dist" or "justLow" or "thaiDist" => OfficeAlignment.Justify,
                _ => OfficeAlignment.Left
            };
            double margin = OfficeLength.Emus(properties.Int64Attribute("marL") ?? level.Int64Attribute("marL") ?? 0L).ToPoints();
            double indent = OfficeLength.Emus(properties.Int64Attribute("indent") ?? level.Int64Attribute("indent") ?? 0L).ToPoints();
            paragraph._continuation = Math.Max(0D, margin);
            paragraph._first = Math.Max(0D, margin + indent);
            bool ownBullet = properties.Child(A, "buNone").Exists || properties.Child(A, "buChar").Exists || properties.Child(A, "buAutoNum").Exists || properties.Child(A, "buBlip").Exists;
            OfficeXmlNode bulleted = ownBullet ? properties : level;
            paragraph.LosesLabel = hasText && (bulleted.Child(A, "buAutoNum").Exists || bulleted.Child(A, "buBlip").Exists);
            if (hasText && bulleted.Child(A, "buChar").Attribute("char") is { Length: > 0 } bullet) {
                // The private characters of symbol fonts have no meaning in the font of the text.
                paragraph._bullet = bullet[0] is >= '\uE000' and <= '\uF8FF' ? "\u2022" : bullet;
            }
            double size = paragraph._runs.Max(static run => run.FontSize.ToPoints());
            paragraph._before = Spacing(Inherited("spcBef"));
            paragraph._after = Spacing(Inherited("spcAft"));
            OfficeXmlNode line = Inherited("lnSpc");
            paragraph._lineSpacing = Points(line) is { } exact and > 0D ? OfficeLineSpacing.Exact(OfficeLength.Points(exact))
                : OfficeLineSpacing.Multiple(SingleLineFactor * Math.Max(0.01D, (Percent(line) ?? 1D) - lineReduction));
            return paragraph;

            OfficeXmlNode Inherited(string name) => properties.Child(A, name) is { Exists: true } own ? own : level.Child(A, name);

            double Spacing(OfficeXmlNode spacing) => Math.Max(0D, Points(spacing) ?? Percent(spacing) * SingleLineFactor * size ?? 0D);

            void Add(OfficeXmlNode run, string text) {
                if (text.Length > 0) paragraph._runs.Add(CreateRun(run.Child(A, "rPr"), text));
            }

            OfficeRichTextRun CreateRun(OfficeXmlNode format, string text) {
                ExcelRichTextRun run = ExcelDrawingShapeReader.ReadInheritedRun(format, source, workbookPart);
                return new OfficeRichTextRun(text, OfficeLength.Points((run.FontSize?.ToPoints() ?? DefaultFontSize) * fontScale), IsHidden(format) ? OfficeColor.Transparent : run.Color ?? color,
                    run.Bold, run.Italic, run.Underline, run.FontFamily ?? font, run.Strikethrough);
            }

            // Text without a fill keeps its space. The nearest properties that name a fill decide.
            bool IsHidden(OfficeXmlNode format) {
                foreach (OfficeXmlNode candidate in new[] { format, properties.Child(A, "defRPr"), level.Child(A, "defRPr") }) {
                    if (candidate.Child(A, "noFill").Exists) return true;
                    if (candidate.Child(A, "solidFill").Exists || candidate.Child(A, "gradFill").Exists) return false;
                }
                return false;
            }
        }

        private static double? Points(OfficeXmlNode spacing) => spacing.Child(A, "spcPts").Int32Attribute("val") / 100D;

        private static double? Percent(OfficeXmlNode spacing) =>
            OfficeDrawingColorTransforms.TryReadValue(spacing.Child(A, "spcPct").Attribute("val"), out double share) ? share : null;

        /// <summary>Whether the paragraphs keep the limits of drawn text, so that drawing them later cannot fail.</summary>
        internal static bool CanDraw(IReadOnlyList<ExcelSmartArtParagraph> paragraphs) {
            try {
                new OfficeDrawing(1D, 1D).AddRichTextParagraphs(paragraphs.Select(static paragraph => paragraph.ToRichText(1D)).ToList(), 0D, 0D, 1D, 1D);
                return true;
            } catch (Exception exception) when (exception is ArgumentException or OverflowException) {
                return false;
            }
        }

        internal string Text => string.Concat(_runs.Select(static run => run.Text));

        /// <summary>Whether the paragraph has an automatic number or a picture bullet, which is not drawn.</summary>
        internal bool LosesLabel { get; private set; }

        internal IEnumerable<string?> FontFamilies => _runs.Select(static run => run.FontFamily);

        /// <summary>The paragraph for a drawing whose units are shorter or longer than a point.</summary>
        internal OfficeRichTextParagraph ToRichText(double unitsPerPoint) {
            var runs = _runs.Select(Scale).ToList();
            OfficeTextParagraphLabel? label = null;
            if (_bullet != null) {
                OfficeRichTextRun first = runs[0];
                bool hangs = _continuation > _first && _alignment is OfficeAlignment.Left or OfficeAlignment.Justify;
                var bullet = new OfficeRichTextRun(hangs ? _bullet : _bullet + " ", first.FontSize, first.Color, first.Bold, first.Italic, fontFamily: first.FontFamily);
                if (hangs) label = OfficeTextParagraphLabel.AtPosition(bullet, _first * unitsPerPoint, textPosition: _continuation * unitsPerPoint);
                else runs.Insert(0, bullet);
            }
            OfficeLineSpacing spacing = _lineSpacing.Height is OfficeLength height
                ? OfficeLineSpacing.Exact(OfficeLength.Points(height.ToPoints() * unitsPerPoint)) : _lineSpacing;
            var margins = new OfficeTextPadding(0D, _before * unitsPerPoint, 0D, _after * unitsPerPoint);
            var indent = new OfficeTextParagraphIndent(_first * unitsPerPoint, _continuation * unitsPerPoint);
            OfficeRichTextParagraph paragraph = label == null ? new OfficeRichTextParagraph(runs, _alignment, spacing, margins, indent)
                : new OfficeRichTextParagraph(runs, label, _alignment, spacing, margins, indent);
            paragraph.KeepsFractionalAdvances = true;
            return paragraph;

            OfficeRichTextRun Scale(OfficeRichTextRun run) => new(run.Text, OfficeLength.Points(run.FontSize.ToPoints() * unitsPerPoint), run.Color,
                run.Bold, run.Italic, run.Underline, run.FontFamily, run.Strikethrough);
        }
    }
}
