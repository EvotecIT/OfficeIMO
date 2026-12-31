using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public partial class WordSmartArt {
        private const int FullTurn = 21600000;
        // Word allows no shape over 22 inches, and effects cannot be painted at just any size.
        private const long MaximumShapeLength = 1584L * 12700L;

        /// <summary>Whether a <c>w:drawing</c> element holds a diagram.</summary>
        internal static bool IsDiagram(OfficeXmlNode drawing) =>
            drawing.Is(WordXml.W, "drawing") && GraphicDataNode(drawing).Attribute("uri") == DiagramGraphicDataUri;

        /// <summary>
        /// The drawing that Office stores of the diagram, as a <c>wpg:wgp</c> group of Word shapes and text boxes. A diagram
        /// without one, or whose drawing is of an older text or a larger frame, is laid out by the definition in its file. Where
        /// that is not possible, the older drawing is adapted, or the result is <see cref="OfficeXmlNode.None"/> when there is none,
        /// it cannot be read, or the diagram has nodes that are not in it.
        /// The group is in a tree of its own that belongs to the stored drawing's part, which holds its pictures, or to the diagram's data.
        /// </summary>
        /// <param name="width">The width of the diagram in points.</param>
        /// <param name="height">The height of the diagram in points.</param>
        /// <param name="simplified">Whether some text has formatting that the text boxes do not have, a pattern reads as one colour,
        /// or the drawing was made for an older text or a larger frame and Office would lay it out again.</param>
        internal OfficeXmlNode CreateStoredDrawingGroup(double width, double height, out bool simplified) {
            simplified = false;
            if (!(width > 0D) || !(height > 0D)) return default;
            try {
                WordPartView dataPart = GetDiagramDataPart();
                XDocument data = LoadDiagramXDocument(dataPart);
                OfficeXmlNode stored = ReadStoredGroup(data, dataPart, width, height, out simplified, out bool adapted);
                if (stored.Exists && !adapted) return stored;
                bool approximate = simplified;
                simplified = false;
                OfficeXmlNode calculated = default;
                try {
                    calculated = CreateCalculatedGroup(data, dataPart, width, height, ref simplified);
                } catch (Exception exception) when (IsUnreadable(exception)) {
                    // A layout that can't be read leaves the older drawing.
                }
                if (calculated.Exists) return calculated;
                simplified = approximate;
                return stored;
            } catch (Exception exception) when (IsUnreadable(exception)) {
                return default;
            }
        }

        private static bool IsUnreadable(Exception exception) => exception is InvalidOperationException or KeyNotFoundException or ArgumentOutOfRangeException or
            XmlException or InvalidDataException or FormatException or OverflowException or OfficeLimitExceededException;

        private OfficeXmlNode CreateCalculatedGroup(XDocument data, WordPartView dataPart, double width, double height, ref bool simplified) {
            OfficeXmlNode theme = dataPart.Root.PackageThemeNode().Child(A, "themeElements"), colors = theme.Child(A, "clrScheme");
            string font = theme.Child(A, "fontScheme").Child(A, "minorFont").Child(A, "latin").Attr("typeface") is { Length: > 0 } typeface ? typeface : "Calibri";
            if (!OfficeSmartArtDrawing.TryCalculate(data, ReadDefinition, (long)Math.Round(width * 12700D), (long)Math.Round(height * 12700D),
                    font, colors, default, out XDocument drawing, out _)) return default;
            OfficeXmlTree tree = OfficeSmartArtDrawing.Parse(drawing.Root!);
            return CreateGroup(tree, OfficeSmartArtDrawing.FindShapeTree(tree), dataPart, colors, dataPart, width, height, true, ref simplified, out _);

            XElement? ReadDefinition(string name) {
                WordDiagramPartKind kind = name == "lo" ? WordDiagramPartKind.Layout : name == "cs" ? WordDiagramPartKind.Colors : WordDiagramPartKind.Style;
                if (RelationshipIdsNode() is not { Exists: true } ids || ids.Attribute(R, name) is not { Length: > 0 } id ||
                    GetDiagramOwner()?.GetDiagramPart(id, kind)?.Root is not { Exists: true } root) return null;
                using var stream = new MemoryStream(root.OuterXml(), writable: false);
                return OfficeSmartArtDrawing.ReadDefinition(stream, 0L);
            }
        }

        private OfficeXmlNode ReadStoredGroup(XDocument data, WordPartView dataPart, double width, double height, out bool simplified, out bool adapted) {
            simplified = adapted = false;
            try {
                if (OfficeSmartArtDrawing.FindDrawingRelationship(data) is not { Length: > 0 } id ||
                    GetDiagramOwner()?.GetDiagramPart(id, WordDiagramPartKind.PersistLayout) is not { Root: { Exists: true, Tree: { } tree } root } drawingPart) return default;
                int shapes = OfficeSmartArtDrawing.FindShapeTree(tree);
                if (shapes == OfficeXmlTree.NoNode) return default;
                OfficeXmlTree current = tree;
                if (!OfficeSmartArtDrawing.MatchesDiagramText(data, tree, shapes)) {
                    current = OfficeSmartArtDrawing.Parse(root.OuterXml());
                    shapes = OfficeSmartArtDrawing.FindShapeTree(current);
                    if (!OfficeSmartArtDrawing.HasShapesForDiagramText(data, current, shapes, out List<(int Shape, string Text)> changes)) return default;
                    WriteTexts(current, changes);
                    simplified = adapted = true;
                }
                OfficeXmlNode colors = root.PackageThemeNode().Child(A, "themeElements").Child(A, "clrScheme");
                OfficeXmlNode group = CreateGroup(current, shapes, drawingPart, colors, dataPart, width, height, false, ref simplified, out bool scaled);
                adapted |= scaled;
                return group;
            } catch (Exception exception) when (IsUnreadable(exception)) {
                return default;
            }
        }

        /// <summary>Projects a drawing into a group in a tree of its own.</summary>
        private OfficeXmlNode CreateGroup(OfficeXmlTree current, int shapes, WordPartView owner, OfficeXmlNode colors, WordPartView dataPart, double width, double height,
            bool calculated, ref bool simplified, out bool scaled) {
            scaled = false;
            OfficeXmlTree output = OfficeSmartArtDrawing.CreateWordGroup(current, shapes,
                new OfficeSmartArtDrawing.Frame(0L, 0L, (long)Math.Round(width * 12700D), (long)Math.Round(height * 12700D)), colors);
            var group = new OfficeXmlNode(output, output.Root);
            WordPackageView.SetProjectionOwner(group, owner);
            if (group.DescendantElements().Any(node => new[] { "cx", "cy", "blurRad", "dist" }.Any(name => node.Int64Attr(name) > MaximumShapeLength))) return default;
            scaled = FitFrame(group, width, height);
            simplified |= scaled;
            // Every calculated shape already has its own colour of the set.
            OfficeXmlNode textColors = calculated ? default : ReadTextColors(ref simplified);
            foreach (OfficeXmlNode shape in group.DescendantElements().Where(node => node.Is(WordXml.Wps, "wsp")).ToList()) {
                OfficeXmlNode text = shape.Child(WordXml.Wps, "txBody");
                if (text.IsNone) continue;
                if (!TryProjectText(shape, text, textColors, colors, ref simplified)) return default;
                text.Remove();
            }
            AddCanvas(group, dataPart);
            simplified |= ReplacePatterns(group, colors);
            return group;
        }

        /// <summary>The text colours that the diagram's colour set gives its nodes, or none when it leaves them to the style.</summary>
        private OfficeXmlNode ReadTextColors(ref bool unreadable) {
            try {
                return RelationshipIdsNode() is { Exists: true } ids && ids.Attribute(R, "cs") is { Length: > 0 } id &&
                    GetDiagramOwner()?.GetDiagramPart(id, WordDiagramPartKind.Colors)?.Root is { } set
                    ? set.Elements(Dgm, "styleLbl").FirstOrDefault(label => label.Attr("name") == "node1").Child(Dgm, "txFillClrLst") : default;
            } catch (Exception exception) when (exception is InvalidOperationException or KeyNotFoundException or ArgumentOutOfRangeException or
                XmlException or InvalidDataException) {
                unreadable = true;
                return default;
            }
        }

        // A pattern reads as the colour it has from a distance, so that text over it stays readable.
        private static bool ReplacePatterns(OfficeXmlNode group, OfficeXmlNode colors) {
            List<OfficeXmlNode> patterns = group.DescendantElements().Where(node => node.Is(A, "pattFill")).ToList();
            foreach (OfficeXmlNode pattern in patterns) {
                OfficeColor front = OfficeXmlThemeColors.ResolveColor(pattern.Child(A, "fgClr"), colors) ?? OfficeColor.Black;
                OfficeColor back = OfficeXmlThemeColors.ResolveColor(pattern.Child(A, "bgClr"), colors) ?? OfficeColor.White;
                double share = OfficePresetPatterns.FromToken(pattern.Attr("prst")) is { } preset
                    ? Enumerable.Range(0, 64).Average(pixel => OfficePresetPatterns.GetCoverage(preset, pixel & 7, pixel >> 3)) : 0.5D;
                byte Mix(byte first, byte second) => (byte)Math.Round(first * share + second * (1D - share));
                OfficeXmlNode fill = pattern.Parent.InsertBefore(group.CreateElement(A, "solidFill"), pattern);
                fill.Append(fill.CreateElement(A, "srgbClr")).SetAttribute("val", $"{Mix(front.R, back.R):X2}{Mix(front.G, back.G):X2}{Mix(front.B, back.B):X2}");
                pattern.Remove();
            }
            return patterns.Count > 0;
        }

        // The data of the diagram holds the background behind its shapes and the outline in front of them.
        private static void AddCanvas(OfficeXmlNode group, WordPartView dataPart) {
            OfficeXmlNode model = dataPart.Root;
            OfficeXmlNode background = model.Child(Dgm, "bg"), outline = model.Child(Dgm, "whole").Child(A, "ln");
            if (Paint(background) is { Exists: true } fill)
                AddFrame(fill, default, group.Elements().FirstOrDefault(child => child.Is(WordXml.Wps, "wsp") || child.Is(WordXml.Wpg, "grpSp")));
            if (Paint(outline).Exists) AddFrame(default, outline, default);

            void AddFrame(OfficeXmlNode fill, OfficeXmlNode line, OfficeXmlNode before) {
                OfficeXmlNode extent = group.Child(WordXml.Wpg, "grpSpPr").Child(A, "xfrm").Child(A, "ext");
                OfficeXmlNode shape = group.CreateElement(WordXml.Wps, "wsp", "wps");
                shape = before.Exists ? group.InsertBefore(shape, before) : group.Append(shape);
                shape.Append(shape.CreateElement(WordXml.Wps, "cNvSpPr", "wps"));
                OfficeXmlNode properties = shape.Append(shape.CreateElement(WordXml.Wps, "spPr", "wps"));
                OfficeXmlNode transform = properties.Append(properties.CreateElement(A, "xfrm"));
                SetPoint(transform, "off", "x", 0L, "y", 0L);
                SetPoint(transform, "ext", "cx", extent.Int64Attr("cx") ?? 0L, "cy", extent.Int64Attr("cy") ?? 0L);
                properties.Append(properties.CreateElement(A, "prstGeom")).SetAttribute("prst", "rect");
                properties.Append(fill.Exists ? fill.Clone() : properties.CreateElement(A, "noFill"));
                // A picture behind the shapes is one of the data part.
                WordPackageView.SetProjectionOwner(shape, dataPart);
                if (line.Exists) properties.Append(line.Clone());
                else properties.Append(properties.CreateElement(A, "ln")).Append(properties.CreateElement(A, "noFill"));
            }

            static OfficeXmlNode Paint(OfficeXmlNode owner) => owner.Elements().FirstOrDefault(child => child.NamespaceId == A &&
                child.LocalName.EndsWith("Fill", StringComparison.Ordinal) && child.LocalName != "noFill");
        }

        private static void SetPoint(OfficeXmlNode transform, string name, string first, long firstValue, string second, long secondValue) {
            OfficeXmlNode point = transform.Child(A, name);
            if (point.IsNone) point = transform.Append(transform.CreateElement(A, name));
            point.SetInt64Attribute(first, firstValue);
            point.SetInt64Attribute(second, secondValue);
        }

        /// <summary>Writes the DrawingML text of a shape as the content of a Word text box, or returns false when it is not in ordinary paragraphs.</summary>
        private static bool TryProjectText(OfficeXmlNode shape, OfficeXmlNode text, OfficeXmlNode textColors, OfficeXmlNode colors, ref bool simplified) {
            List<OfficeXmlNode> paragraphs = text.Elements(A, "p").ToList();
            // Only the first text of a run or a field directly in a paragraph is shown.
            if (text.Descendants(A, "t").Any(node => node.Parent.Parent.Parent != text || !node.Parent.Parent.Is(A, "p") || node.Parent.Child(A, "t") != node ||
                !node.Parent.Is(A, "r") && !node.Parent.Is(A, "fld"))) return false;
            simplified |= WordSmartArtText.LosesFormatting(text);
            OfficeXmlNode source = text.Child(A, "bodyPr"), fit = source.Child(A, "normAutofit");
            var style = new WordSmartArtText(textColors, shape.Child(WordXml.Wps, "style").Child(A, "fontRef"), colors,
                // The scale that Office stored when it fitted the text.
                Math.Min(1D, WordSmartArtText.ReadPercent(fit.Attr("fontScale")) is > 0D and var scale ? scale : 1D),
                Math.Max(0D, WordSmartArtText.ReadPercent(fit.Attr("lnSpcReduction")) ?? 0D));
            OfficeXmlNode content = shape.Append(shape.CreateElement(WordXml.Wps, "txbx", "wps")).Append(shape.CreateElement(WordXml.W, "txbxContent"));
            // Unless the text says otherwise, no space is added before its first paragraph or after its last.
            bool outerSpace = WordXml.ParseBoolean(source.Attr("spcFirstLastPara")) == true;
            for (int index = 0; index < paragraphs.Count; index++) {
                if (!style.TryAddParagraph(content, paragraphs[index], outerSpace || index > 0, outerSpace || index < paragraphs.Count - 1)) return false;
            }
            AddTextBody(shape, source);
            return true;
        }

        // Turned text is laid out upright in a rectangle that turns, so that every consumer can draw it.
        private static void AddTextBody(OfficeXmlNode shape, OfficeXmlNode source) {
            OfficeXmlNode transform = shape.Child(WordXml.Wps, "spPr").Child(A, "xfrm"), offset = transform.Child(A, "off"), extent = transform.Child(A, "ext");
            long width = extent.Int64Attr("cx") ?? 0L, height = extent.Int64Attr("cy") ?? 0L, turn = transform.Int32Attr("rot") ?? 0;
            long[] insets = { source.Int32Attr("lIns") ?? 91440, source.Int32Attr("tIns") ?? 45720, source.Int32Attr("rIns") ?? 91440, source.Int32Attr("bIns") ?? 45720 };
            for (int side = 0; side < insets.Length; side++) insets[side] = Math.Max(0L, insets[side]);
            bool sideways = false;
            if (WordXml.ParseBoolean(source.Attr("upright")) == true) {
                // Text that stays upright takes the place that the turned rectangle covers.
                sideways = ((turn % FullTurn + FullTurn) % FullTurn + FullTurn / 8) / (FullTurn / 4) % 2 == 1;
                turn = 0L;
            } else {
                turn += source.Int32Attr("rot") ?? 0;
                if (source.Attr("vert") is { } vertical && vertical != "horz") {
                    sideways = true;
                    bool upward = vertical == "vert270";
                    turn += upward ? -FullTurn / 4 : FullTurn / 4;
                    insets = upward ? new[] { insets[3], insets[0], insets[1], insets[2] } : new[] { insets[1], insets[2], insets[3], insets[0] };
                }
            }
            if (sideways) {
                SetPoint(transform, "off", "x", (offset.Int64Attr("x") ?? 0L) + (width - height) / 2L, "y", (offset.Int64Attr("y") ?? 0L) + (height - width) / 2L);
                (width, height) = (height, width);
                SetPoint(transform, "ext", "cx", width, "cy", height);
            }
            transform.SetAttribute("rot", turn % FullTurn == 0L ? null : (turn % FullTurn).ToString(CultureInfo.InvariantCulture));
            // Insets that leave no room are not used.
            if (insets[0] + insets[2] >= width) insets[0] = insets[2] = 0L;
            if (insets[1] + insets[3] >= height) insets[1] = insets[3] = 0L;
            OfficeXmlNode body = shape.Append(shape.CreateElement(WordXml.Wps, "bodyPr", "wps"));
            string[] names = { "lIns", "tIns", "rIns", "bIns" };
            for (int side = 0; side < names.Length; side++) body.SetInt64Attribute(names[side], insets[side]);
            foreach (string name in new[] { "anchor", "wrap" })
                if (source.Attr(name) is { } value) body.SetAttribute(name, value);
        }
    }
}
