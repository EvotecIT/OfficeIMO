using System.Globalization;
using OfficeIMO.Drawing;
using OfficeIMO.Core.Internal.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    private const long MaximumNativeDiagramLength = 1584L * 12700L;
    private const string NativeDiagramDrawingNamespace = "http://schemas.microsoft.com/office/drawing/2008/diagram";

    /// <summary>
    /// The drawing that Word stores of a diagram, written as the shape group it stands for, or
    /// <see cref="OfficeXmlNode.None"/> when the group route cannot draw all of it. The diagram then keeps its
    /// approximate projection. Only a paragraph of the body has room for a diagram at its own size.
    /// </summary>
    private static OfficeXmlNode GetNativeSmartArtGroup(WordParagraph paragraph, WordParagraph run, OfficeXmlNode content, WordPdfExportOptions? options) {
        if (!content.IsW("drawing") || !content.DescendantsSkippingExtLst(A, "graphicData").Any(data => data.Elements().Any(child => child.LocalName == "relIds")) ||
            !IsNativePlainBodyParagraph(paragraph) || paragraph.GetBodySection() is not { } section ||
            content.Child(Wp, "inline").Exists && HasNativeMultipleColumns(section) ||
            !WordConverterNodes.TryReadDrawingLayout(content, out WordDrawingLayoutInfo layout) || layout.WidthPoints <= 0D || layout.HeightPoints <= 0D ||
            content.Child(Wp, "inline").IsNone && !CanPlaceNativeBodyDrawing(paragraph, section, content, layout, options) ||
            CreateNativeRunContentView(run, new[] { content }).SmartArt is not { } smartArt || smartArt.PaintsItsCanvas()) return default;
        OfficeXmlNode drawing = smartArt.GetPersistedLayoutDrawing();
        if (drawing.IsNone || !smartArt.HasCurrentPersistedLayoutText(drawing) || !smartArt.TryGetTextColors(out OfficeXmlNode textColors)) return default;
        OfficeXmlNode group = CreateNativeSmartArtGroup(content, drawing, textColors, layout, options);
        if (group.IsNone) return default;
        int pictures = 0;
        var scene = new NativeGroupScene(layout.WidthPoints, layout.HeightPoints, SkipNativeGroupText);
        return TryAddNativeGroup(scene, group, run, content, options, ref pictures) ? group : default;
    }

    /// <summary>Whether a run holds a diagram that is drawn from its stored drawing, as a shape group.</summary>
    private static bool HasNativeSmartArtGroup(WordParagraph paragraph, WordParagraph run, WordPdfExportOptions? options) =>
        run.EffectiveRunContentNodes().Any(content => GetNativeSmartArtGroup(paragraph, run, content, options).Exists);

    private static OfficeXmlNode CreateNativeSmartArtGroup(OfficeXmlNode owner, OfficeXmlNode drawing, OfficeXmlNode textColors, WordDrawingLayoutInfo layout, WordPdfExportOptions? options) {
        OfficeXmlNode tree = drawing.Child(NativeDiagramDrawingNamespace, "spTree");
        if (tree.IsNone) return default;
        // The group belongs to the part of its paragraph, which does not hold it.
        OfficeXmlNode group = owner.CreateElement(NativeWordGroupNamespace, "wgp", "wpg");
        OfficeXmlNode transform = group.Append(group.CreateElement(NativeWordGroupNamespace, "grpSpPr", "wpg")).Append(group.CreateElement(A, "xfrm"));
        long width = (long)Math.Round(layout.WidthPoints * 12700D), height = (long)Math.Round(layout.HeightPoints * 12700D);
        AddBox(transform, "off", "ext", 0L, 0L, width, height);
        AddBox(transform, "chOff", "chExt", 0L, 0L, width, height);
        IReadOnlyDictionary<string, OfficeColor> theme = GetNativeDrawingThemeColors(drawing);
        foreach (OfficeXmlNode child in tree.Elements()) {
            options?.CancellationToken.ThrowIfCancellationRequested();
            if (child.LocalName is "nvGrpSpPr" or "grpSpPr" or "extLst") continue;
            if (!child.Is(NativeDiagramDrawingNamespace, "sp")) return default;
            OfficeXmlNode properties = child.Child(NativeDiagramDrawingNamespace, "spPr");
            // Pictures are related to the diagram's own part.
            if (properties.IsNone || properties.HasDescendant(A, "blip")) return default;
            // Word allows no shape over 22 inches. Its effects cannot be painted at just any size, so such a drawing is not used.
            if (properties.DescendantElements().Any(node => new[] { "cx", "cy", "blurRad", "dist" }.Any(name => node.Int64Attr(name) > MaximumNativeDiagramLength))) return default;
            OfficeXmlNode shape = AddShape();
            OfficeXmlNode copied = shape.Append(shape.CreateElement(Wps, "spPr", "wps"));
            foreach (OfficeXmlNode property in properties.Elements()) copied.Append(property.Clone());
            OfficeXmlNode style = child.Child(NativeDiagramDrawingNamespace, "style");
            if (style.Exists) {
                OfficeXmlNode copiedStyle = shape.Append(shape.CreateElement(Wps, "style", "wps"));
                foreach (OfficeXmlNode reference in style.Elements()) copiedStyle.Append(reference.Clone());
            }
            if (HasNativeUnsupportedDiagramPaint(copied)) return default;

            OfficeXmlNode text = child.Child(NativeDiagramDrawingNamespace, "txBody");
            if (!text.Descendants(A, "t").Any(node => !string.IsNullOrWhiteSpace(node.InnerText))) continue;
            // Only the first text of a run or a field directly in a paragraph is drawn.
            if (text.Descendants(A, "t").Any(node => node.Parent.Parent.Parent != text || !node.Parent.Parent.Is(A, "p") || node.Parent.Child(A, "t") != node ||
                !node.Parent.Is(A, "r") && !node.Parent.Is(A, "fld"))) return default;
            if (HasNativeUnsupportedDiagramText(properties, text, theme)) return default;
            // The text has a frame of its own in the diagram.
            OfficeXmlNode textTransform = child.Child(NativeDiagramDrawingNamespace, "txXfrm");
            if (textTransform.IsNone) textTransform = properties.Child(A, "xfrm");
            OfficeXmlNode box = AddShape();
            OfficeXmlNode boxProperties = box.Append(box.CreateElement(Wps, "spPr", "wps"));
            OfficeXmlNode boxTransform = boxProperties.Append(box.CreateElement(A, "xfrm"));
            AddBox(boxTransform, "off", "ext", textTransform.Child(A, "off").Int64Attr("x") ?? 0L, textTransform.Child(A, "off").Int64Attr("y") ?? 0L,
                textTransform.Child(A, "ext").Int64Attr("cx") ?? 0L, textTransform.Child(A, "ext").Int64Attr("cy") ?? 0L);
            // The text turns with its shape, and by its own angle on top of that.
            int turn = ((properties.Child(A, "xfrm").Int32Attr("rot") ?? 0) % 21600000 + (textTransform == properties.Child(A, "xfrm") ? 0 : textTransform.Int32Attr("rot") ?? 0) % 21600000) % 21600000;
            if (turn != 0) boxTransform.SetInt32Attribute("rot", turn);
            boxProperties.Append(box.CreateElement(A, "prstGeom")).SetAttribute("prst", "rect");
            boxProperties.Append(box.CreateElement(A, "noFill"));
            boxProperties.Append(box.CreateElement(A, "ln")).Append(box.CreateElement(A, "noFill"));
            OfficeXmlNode content = box.Append(box.CreateElement(Wps, "txbx", "wps")).Append(box.CreateElement(W, "txbxContent"));
            // Unless the text says otherwise, no space is added before its first paragraph or after its last.
            bool outerSpace = ParseBoolean(text.Child(A, "bodyPr").Attr("spcFirstLastPara")) == true;
            OfficeXmlNode firstParagraph = text.Elements(A, "p").First(), lastParagraph = text.Elements(A, "p").Last();
            foreach (OfficeXmlNode paragraph in text.Elements(A, "p"))
                if (!TryAddNativeDrawingTextParagraph(content, paragraph, outerSpace || paragraph != firstParagraph, outerSpace || paragraph != lastParagraph, style.Child(A, "fontRef"), textColors, theme)) return default;
            OfficeXmlNode body = box.Append(box.CreateElement(Wps, "bodyPr", "wps"));
            foreach (string name in new[] { "rot", "vert", "upright", "numCol", "lIns", "tIns", "rIns", "bIns", "anchor", "wrap" })
                if (text.Child(A, "bodyPr").Attr(name) is { } value) body.SetAttribute(name, value);
        }
        return group;

        OfficeXmlNode AddShape() {
            OfficeXmlNode shape = group.Append(group.CreateElement(Wps, "wsp", "wps"));
            shape.Append(shape.CreateElement(Wps, "cNvSpPr", "wps"));
            return shape;
        }

        static void AddBox(OfficeXmlNode transform, string offsetName, string extentName, long x, long y, long cx, long cy) {
            OfficeXmlNode offset = transform.Append(transform.CreateElement(A, offsetName));
            offset.SetInt64Attribute("x", x);
            offset.SetInt64Attribute("y", y);
            OfficeXmlNode extent = transform.Append(transform.CreateElement(A, extentName));
            extent.SetInt64Attribute("cx", cx);
            extent.SetInt64Attribute("cy", cy);
        }
    }

    /// <summary>Whether a shape of a diagram has paint that the group route would leave out or draw as something else.</summary>
    private static bool HasNativeUnsupportedDiagramPaint(OfficeXmlNode properties) {
        OfficeXmlNode effects = properties.Child(A, "effectLst"), threeDimensional = properties;
        if (effects.IsNone) {
            effects = GetNativeThemeEffects(properties, ParseUInt32(properties.Parent.Child(Wps, "style").Child(A, "effectRef").Attr("idx")));
            if (properties.Child(A, "scene3d").IsNone && properties.Child(A, "sp3d").IsNone) threeDimensional = effects.Parent;
        }
        OfficeXmlNode outline = properties.Child(A, "ln");
        return properties.Child(A, "effectDag").HasChildren() || effects.Elements().Any(effect => !effect.Is(A, "outerShdw")) || HasNativeVisibleDepth(threeDimensional) ||
            properties.Child(A, "pattFill").Exists || properties.Child(A, "grpFill").Exists || properties.Child(A, "gradFill").Child(A, "path").Exists ||
            outline.Child(A, "noFill").IsNone && (outline.Child(A, "gradFill").Exists || outline.Child(A, "pattFill").Exists || outline.Child(A, "custDash").Exists ||
                outline.Attr("cmpd") is not (null or "sng") || outline.Attr("algn") is not (null or "ctr"));
    }

    /// <summary>Whether the text of a diagram's shape has formatting that <see cref="TryAddNativeDrawingTextParagraph"/> would leave out.</summary>
    private static bool HasNativeUnsupportedDiagramText(OfficeXmlNode properties, OfficeXmlNode text, IReadOnlyDictionary<string, OfficeColor> theme) {
        OfficeXmlNode body = text.Child(A, "bodyPr"), fit = body.Child(A, "normAutofit");
        // A shape that is flipped upside down turns its text around.
        return ParseBoolean(properties.Child(A, "xfrm").Attr("flipV")) == true ||
            ParseBoolean(body.Attr("anchorCtr")) == true || body.Attr("vertOverflow") is not (null or "overflow") ||
            fit.Attr("fontScale") is not (null or "100000" or "100%") || fit.Attr("lnSpcReduction") is not (null or "0" or "0%") ||
            body.Child(A, "prstTxWarp").Attr("prst") is not (null or "textNoShape") || HasNativeVisibleDepth(body) ||
            text.Child(A, "lstStyle").Elements().Any(level => level.LocalName != "extLst") ||
            text.Elements(A, "p").Any(paragraph => HasUnsupportedParagraph(paragraph.Child(A, "pPr"))) ||
            text.Descendants(A, "t").Any(run => run.InnerText.IndexOf('\t') >= 0 || HasUnsupportedRun(run.Parent.Child(A, "rPr")));

        static bool HasUnsupportedParagraph(OfficeXmlNode paragraph) =>
            paragraph.Attr("algn") is not (null or "l" or "ctr" or "r" or "just") ||
            paragraph.Child(A, "defRPr") is { Exists: true } defaults && (defaults.HasAttributes || defaults.HasChildren()) ||
            paragraph.Child(A, "buChar").Exists && (paragraph.Child(A, "buClr").Exists || paragraph.Child(A, "buSzPts").Exists ||
                paragraph.Child(A, "buSzPct").Attr("val") is not (null or "100000" or "100%"));

        bool HasUnsupportedRun(OfficeXmlNode run) =>
            // Superscript and subscript are drawn at the usual heights only.
            run.Attr("baseline") is not (null or "0" or "0%" or "30000" or "30%" or "-25000" or "-25%") ||
            run.Attr("spc") is not (null or "0") || run.Attr("u") is not (null or "none" or "sng") || run.Attr("strike") is not (null or "noStrike" or "sngStrike") ||
            run.Child(A, "solidFill") is { Exists: true } fill && TryGetNativeDrawingColor(fill, out OfficeColor color, theme) && color.A < 255 ||
            run.Child(A, "ln") is { Exists: true } outline && outline.Elements().Any(paint => paint.LocalName.EndsWith("Fill", StringComparison.Ordinal) && paint.LocalName != "noFill") ||
            run.Child(A, "effectLst").HasChildren() || run.Child(A, "effectDag").HasChildren() ||
            run.Elements().Any(child => child.LocalName is "noFill" or "gradFill" or "blipFill" or "pattFill" or "grpFill" or "highlight" or "uFill" or "hlinkClick");
    }

    /// <summary>Whether a bevel, a contour or a camera beside the front shows the depth of a shape or a text. Other settings change nothing seen from the front.</summary>
    private static bool HasNativeVisibleDepth(OfficeXmlNode owner) {
        OfficeXmlNode shape = owner.Child(A, "sp3d"), bevel = shape.Child(A, "bevelT"), camera = owner.Child(A, "scene3d").Child(A, "camera");
        return bevel.Exists && bevel.Attr("w") != "0" && bevel.Attr("h") != "0" || shape.Int64Attr("contourW") is > 0L ||
            camera.Attr("prst") is not (null or "orthographicFront") || camera.Child(A, "rot") is { Exists: true } turn && new[] { "lat", "lon", "rev" }.Any(name => turn.Attr(name) is not (null or "0"));
    }

    /// <summary>Writes a DrawingML paragraph as the Word paragraph that looks the same, or returns false when it has other content than text.</summary>
    private static bool TryAddNativeDrawingTextParagraph(OfficeXmlNode content, OfficeXmlNode source, bool spaceBefore, bool spaceAfter, OfficeXmlNode fontReference, OfficeXmlNode textColors, IReadOnlyDictionary<string, OfficeColor> theme) {
        OfficeXmlNode properties = source.Child(A, "pPr");
        OfficeXmlNode paragraph = content.Append(content.CreateElement(W, "p"));
        OfficeXmlNode target = paragraph.Append(paragraph.CreateElement(W, "pPr"));
        double size = source.DescendantElements().Where(node => node.Is(A, "rPr") || node.Is(A, "endParaRPr"))
            .Select(node => node.Int32Attr("sz")).Where(value => value is > 0).DefaultIfEmpty(1800).Max()!.Value / 100D;
        OfficeXmlNode spacing = target.Append(target.CreateElement(W, "spacing"));
        SetTwips(spacing, "before", spaceBefore ? GetSpace("spcBef") : 0D);
        SetTwips(spacing, "after", spaceAfter ? GetSpace("spcAft") : 0D);
        OfficeXmlNode line = properties.Child(A, "lnSpc");
        if (line.Child(A, "spcPts").Int32Attr("val") is int exact) {
            SetTwips(spacing, "line", exact / 100D);
            spacing.SetAttribute(W, "lineRule", "exact");
        } else {
            SetTwips(spacing, "line", 12D * (ReadPercent(line.Child(A, "spcPct")) ?? 1D));
            spacing.SetAttribute(W, "lineRule", "auto");
        }
        double left = ConvertNativeEmusToPoints(properties.Int64Attr("marL") ?? 0L), first = (properties.Int64Attr("indent") ?? 0L) / 12700D;
        OfficeXmlNode indent = target.Append(target.CreateElement(W, "ind"));
        SetTwips(indent, "left", left);
        SetTwips(indent, "right", ConvertNativeEmusToPoints(properties.Int64Attr("marR") ?? 0L));
        // The first line hangs no further than the edge of the frame.
        SetTwips(indent, first < 0D ? "hanging" : "firstLine", first < 0D ? Math.Min(-first, Math.Max(0D, left)) : first);
        // The margins of right-to-left text change sides, as in Word. Left and right alignment do not, but in Word they do.
        bool rightToLeft = ParseBoolean(properties.Attr("rtl")) == true;
        if (rightToLeft) AddSwitch(target, "bidi", "1");
        target.Append(target.CreateElement(W, "jc")).SetAttribute(W, "val", properties.Attr("algn") switch {
            "ctr" => "center", "just" => "both", "r" => rightToLeft ? "left" : "right", _ => rightToLeft ? "right" : "left"
        });
        // The end of the paragraph sets the height of one without text.
        SetSize(target.Append(target.CreateElement(W, "rPr")), source.Child(A, "endParaRPr"));
        if (properties.Child(A, "buAutoNum").Exists || properties.Child(A, "buBlip").Exists) return false;
        // A symbol font decides which character a bullet shows, so one without known characters keeps the approximate projection.
        string? bulletFont = properties.Child(A, "buFont").Attr("typeface");
        if (properties.Child(A, "buChar").Exists && IsNativeSymbolFont(NormalizeNativeFontName(bulletFont)) &&
            PdfCore.PdfSymbolicFontEncoding.ForFamily(NormalizeNativeFontName(bulletFont)) == null) return false;
        bool bulleted = false;
        foreach (OfficeXmlNode child in source.Elements()) {
            if (child.Is(A, "pPr") || child.Is(A, "endParaRPr")) continue;
            if (!child.Is(A, "r") && !child.Is(A, "br") && !child.Is(A, "fld")) return false;
            OfficeXmlNode runProperties = child.Child(A, "rPr");
            if (!bulleted && properties.Child(A, "buChar").Attr("char") is { Length: > 0 } bullet) {
                OfficeXmlNode marker = AddRun(runProperties, bulletFont);
                marker.Append(marker.CreateElement(W, "t")).SetInnerText(bullet);
                marker.Append(marker.CreateElement(W, "tab"));
            }
            bulleted = true;
            if (child.Is(A, "br")) {
                OfficeXmlNode lineBreak = AddRun(runProperties);
                lineBreak.Append(lineBreak.CreateElement(W, "br"));
                continue;
            }
            foreach ((string part, bool complexScript) in SplitNativeComplexScriptText(child.Child(A, "t").InnerText)) {
                OfficeXmlNode run = AddRun(runProperties, complexScript: complexScript);
                OfficeXmlNode text = run.Append(run.CreateElement(W, "t"));
                text.SetAttribute(OfficeXmlNamespaces.Xml, "space", "preserve");
                text.SetInnerText(part);
            }
        }
        return true;

        double GetSpace(string name) {
            OfficeXmlNode space = properties.Child(A, name);
            if (space.Child(A, "spcPts").Int32Attr("val") is int points) return points / 100D;
            // A share counts from the height of a line, which is a fifth more than the size of its font.
            return (ReadPercent(space.Child(A, "spcPct")) ?? 0D) * size * 1.2D;
        }

        static double? ReadPercent(OfficeXmlNode node) => ReadPercentValue(node.Attr("val")) is >= 0D and var share ? share : null;

        static double? ReadPercentValue(string? text) => text == null ? null
            : double.TryParse(text.TrimEnd('%'), NumberStyles.Float, CultureInfo.InvariantCulture, out double value) && Math.Abs(value) < 1E9D
                ? value / (text.EndsWith("%", StringComparison.Ordinal) ? 100D : 100000D) : null;

        static void SetTwips(OfficeXmlNode node, string name, double points) =>
            node.SetAttribute(W, name, ((int)Math.Round(Math.Max(0D, Math.Min(points, 1584D)) * 20D)).ToString(CultureInfo.InvariantCulture));

        OfficeXmlNode AddRun(OfficeXmlNode runProperties, string? font = null, bool complexScript = false) {
            OfficeXmlNode run = paragraph.Append(paragraph.CreateElement(W, "r"));
            OfficeXmlNode format = run.Append(run.CreateElement(W, "rPr"));
            OfficeXmlNode fonts = format.Append(format.CreateElement(W, "rFonts"));
            SetFace("latin", "HAnsi", "asciiTheme", "ascii");
            SetFace("latin", "HAnsi", "hAnsiTheme", "hAnsi");
            SetFace("ea", "EastAsia", "eastAsiaTheme", "eastAsia");
            // A right-to-left run takes the font of complex scripts for all of its text, also for text in Latin letters.
            if (rightToLeft && !complexScript) SetFace("latin", "HAnsi", "cstheme", "cs");
            else SetFace("cs", "Bidi", "cstheme", "cs");
            if (rightToLeft) AddSwitch(format, "rtl", "1");
            if (complexScript) AddSwitch(format, "cs", "1");
            foreach (string suffix in new[] { "", "Cs" }) {
                AddSwitch(format, "b" + suffix, runProperties.Attr("b"));
                AddSwitch(format, "i" + suffix, runProperties.Attr("i"));
            }
            OfficeColor color = OfficeColor.Black;
            // The colours of the diagram come before the text colour of the shape's style.
            if (!TryGetNativeDrawingColor(runProperties.Child(A, "solidFill"), out color, theme) && !TryGetNativeDrawingColor(textColors, out color, theme) &&
                !TryGetNativeDrawingColor(fontReference, out color, theme))
                color = OfficeColor.Black;
            format.Append(format.CreateElement(W, "color")).SetAttribute(W, "val", $"{color.R:X2}{color.G:X2}{color.B:X2}");
            SetSize(format, runProperties);
            if (runProperties.Attr("u") is { } underline && underline != "none")
                format.Append(format.CreateElement(W, "u")).SetAttribute(W, "val", "single");
            if (font != null) return run;
            AddSwitch(format, "strike", runProperties.Attr("strike") is { } strike && strike != "noStrike" ? "1" : "0");
            if (runProperties.Attr("cap") is "all" or "small")
                AddSwitch(format, runProperties.Attr("cap") == "all" ? "caps" : "smallCaps", "1");
            if (ReadPercentValue(runProperties.Attr("baseline")) is { } raised && raised != 0D)
                format.Append(format.CreateElement(W, "vertAlign")).SetAttribute(W, "val", raised > 0D ? "superscript" : "subscript");
            return run;

            // Each script takes its own font of the run, or that of the theme fonts the shape's style names.
            void SetFace(string script, string themeScript, string themeAttribute, string attribute) {
                string? face = font ?? runProperties.Child(A, script).Attr("typeface");
                bool named = face is { Length: > 0 } && face[0] != '+';
                bool major = face?.StartsWith("+mj", StringComparison.Ordinal) ?? fontReference.Attr("idx") == "major";
                fonts.SetAttribute(W, named ? attribute : themeAttribute, named ? face : (major ? "major" : "minor") + themeScript);
            }
        }

        void SetSize(OfficeXmlNode format, OfficeXmlNode runProperties) {
            int halfPoints = (int)Math.Round((runProperties.Int32Attr("sz") ?? size * 100D) / 50D);
            foreach (string name in new[] { "sz", "szCs" })
                format.Append(format.CreateElement(W, name)).SetAttribute(W, "val", Math.Max(2, Math.Min(halfPoints, 3276)).ToString(CultureInfo.InvariantCulture));
        }

        static void AddSwitch(OfficeXmlNode format, string name, string? value) =>
            format.Append(format.CreateElement(W, name)).SetAttribute(W, "val", ParseBoolean(value) == true ? "1" : "0");
    }

    /// <summary>
    /// Splits text where it changes to or from a complex script, which a drawing recognizes by its characters and Word markup by
    /// the run. The spaces between its words are not part of it.
    /// </summary>
    private static IEnumerable<(string Text, bool ComplexScript)> SplitNativeComplexScriptText(string text) {
        int start = 0;
        bool complex = false;
        for (int index = 0; index < text.Length; index += NativeCharacterLength(text, index)) {
            bool next = GetNativeRunScripts(text.Substring(index, NativeCharacterLength(text, index))).ComplexScript;
            if (next == complex) continue;
            if (index > start) yield return (text.Substring(start, index - start), complex);
            (start, complex) = (index, next);
        }
        yield return (text.Substring(start), complex);
    }
}
