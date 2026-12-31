using OfficeIMO.Drawing;
using static OfficeIMO.Word.OpenXml.WordXml;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    /// <summary>
    /// The drawing that Office stores of a diagram as a shape group, or <see cref="OfficeXmlNode.None"/> for other content and
    /// for a diagram without a current drawing. That one keeps its approximate projection.
    /// </summary>
    private static OfficeXmlNode GetNativeSmartArtGroup(WordParagraph paragraph, WordParagraph run, OfficeXmlNode content, WordPdfExportOptions? options) =>
        ReadNativeSmartArtGroup(run, content, options, out _, out _);

    private static OfficeXmlNode ReadNativeSmartArtGroup(WordParagraph run, OfficeXmlNode content, WordPdfExportOptions? options,
        out WordDrawingLayoutInfo layout, out bool simplified) {
        layout = default!;
        simplified = false;
        if (!IsNativeSmartArtDrawing(content) || !WordConverterNodes.TryReadDrawingLayout(content, out layout) ||
            CreateNativeRunContentView(run, new[] { content }).SmartArt is not { } smartArt) return default;
        options?.CancellationToken.ThrowIfCancellationRequested();
        OfficeXmlNode group = smartArt.CreateStoredDrawingGroup(layout.WidthPoints, layout.HeightPoints, out simplified);
        if (group.IsNone) return default;
        int pictures = 0;
        var scene = new NativeGroupScene(layout.WidthPoints, layout.HeightPoints, SkipNativeGroupText) { IsDiagram = true };
        // This only asks whether something shows. The scene that is painted reports its own warnings.
        if (!TryAddNativeGroup(scene, group, run, content, options?.CloneForProjection(), ref pictures)) return default;
        simplified |= scene.LeftOut || group.DescendantElements(Wps, "spPr").Any(HasNativeUnsupportedDiagramPaint);
        return group;
    }

    private static bool IsNativeSmartArtDrawing(OfficeXmlNode content) => content.IsW("drawing") &&
        content.DescendantsSkippingExtLst(A, "graphicData").Any(data => data.Elements().Any(child => child.LocalName == "relIds"));

    /// <summary>
    /// The stored drawing of a diagram that is placed with the shape groups of its paragraph, or <see cref="OfficeXmlNode.None"/>.
    /// Only a paragraph of the body has room for a diagram at its own size. Others take it as one drawing.
    /// </summary>
    private static OfficeXmlNode GetNativePlacedSmartArtGroup(WordParagraph paragraph, WordParagraph run, OfficeXmlNode content, WordPdfExportOptions? options) =>
        IsNativePlacedSmartArt(paragraph, content, options) ? GetNativeSmartArtGroup(paragraph, run, content, options) : default;

    private static bool IsNativePlacedSmartArt(WordParagraph paragraph, OfficeXmlNode content, WordPdfExportOptions? options) =>
        IsNativeSmartArtDrawing(content) && IsNativePlainBodyParagraph(paragraph) && paragraph.GetBodySection() is { } section &&
        (content.Child(Wp, "inline").Exists ? !HasNativeMultipleColumns(section)
            : WordConverterNodes.TryReadDrawingLayout(content, out WordDrawingLayoutInfo layout) && CanPlaceNativeBodyDrawing(paragraph, section, content, layout, options));

    /// <summary>Whether a run holds a diagram that is placed with the shape groups of its paragraph.</summary>
    private static bool HasNativeSmartArtGroup(WordParagraph paragraph, WordParagraph run, WordPdfExportOptions? options) =>
        run.EffectiveRunContentNodes().Any(content => GetNativePlacedSmartArtGroup(paragraph, run, content, options).Exists);

    /// <summary>
    /// Draws a diagram with its text as one drawing: from its stored drawing, or in an approximate layout when that is missing or
    /// out of date. Null when it shows nothing.
    /// </summary>
    private static OfficeDrawing? CreateNativeSmartArtDrawing(WordParagraph run, OfficeXmlNode content, WordPdfExportOptions? options,
        string source, bool isHeaderFooter, bool reportDiagnostics, ref int imageCount, NativeFontMap? fontMap, bool reportSimplified = false) {
        if (CreateNativeRunContentView(run, new[] { content }).SmartArt is not { } smartArt) return null;
        OfficeXmlNode group = ReadNativeSmartArtGroup(run, content, options, out WordDrawingLayoutInfo layout, out bool simplified);
        if (group.Exists) {
            var scene = new NativeGroupScene(layout.WidthPoints, layout.HeightPoints, layOutText: null) { IsDiagram = true, FontMap = fontMap };
            if (TryAddNativeGroup(scene, group, run, content, reportDiagnostics ? options : options?.CloneForProjection(), ref imageCount)) {
                // Text of a drawing has no letter spacing.
                simplified |= scene.LeftOut || group.DescendantElements(W, "rPr").Any(format => format.WChild("spacing").Exists);
                if (reportDiagnostics) WarnNativeStoredSmartArt(options, source, group, simplified);
                else if (reportSimplified && simplified) WarnNativeSimplifiedSmartArt(options, source);
                return scene.Drawing;
            }
        }
        OfficeDrawing? drawing;
        string projection;
        try {
            drawing = WordSmartArtDrawingRenderer.CreateDrawing(smartArt, out projection, options?.CancellationToken ?? default);
        } catch (Exception exception) when (exception is InvalidOperationException or
            KeyNotFoundException or ArgumentOutOfRangeException or System.Xml.XmlException or FormatException or OverflowException) {
            // Diagram parts outside the semantic reader's supported relationship layout,
            // or malformed diagram data, must not discard the rest of the paragraph.
            drawing = null;
            projection = "unavailable";
        }
        if (!reportDiagnostics) return drawing;
        if (drawing == null) WarnNativeSmartArt(options, isHeaderFooter ? "native-header-footer-smart-art-unsupported" : "native-body-smart-art-unsupported", source,
            "SmartArt has no readable editable nodes or current stored drawing within the semantic reader's supported diagram relationships.");
        else WarnNativeSmartArt(options, "native-smart-art-layout-approximated", source,
            "Painted SmartArt node text using an approximate " + projection + " layout; authored diagram geometry, styles and relationships are not reproduced.");
        return drawing;
    }

    private static void WarnNativeStoredSmartArt(WordPdfExportOptions? options, string source, OfficeXmlNode group, bool simplified) {
        if (options == null) return;
        if (simplified) WarnNativeSimplifiedSmartArt(options, source);
        int shadows = group.DescendantElements(Wps, "spPr").Count(HasNativeReshapedShadow);
        if (shadows > 0) WarnNativeReshapedShadows(options, shadows);
    }

    private static void WarnNativeSimplifiedSmartArt(WordPdfExportOptions? options, string source) =>
        WarnNativeSmartArt(options, "native-smart-art-persisted-layout", source,
            "Painted the stored drawing of the SmartArt with approximate effects, fills, text formatting or, after an edit, text sizes and places.");

    private static void WarnNativeSmartArt(WordPdfExportOptions? options, string code, string source, string message) {
        if (options != null && !options.Warnings.Any(warning => warning.Code == code && warning.Source == source && warning.Message == message))
            AddNativeExportWarning(options, code, source, message);
    }

    /// <summary>Whether a shape of a diagram has paint that the group route leaves out or draws as something else.</summary>
    private static bool HasNativeUnsupportedDiagramPaint(OfficeXmlNode properties) {
        OfficeXmlNode effects = properties.Child(A, "effectLst"), threeDimensional = properties;
        if (effects.IsNone) {
            effects = GetNativeThemeEffects(properties, ParseUInt32(properties.Parent.Child(Wps, "style").Child(A, "effectRef").Attr("idx")));
            if (properties.Child(A, "scene3d").IsNone && properties.Child(A, "sp3d").IsNone) threeDimensional = effects.Parent;
        }
        OfficeXmlNode outline = properties.Child(A, "ln");
        return properties.Child(A, "effectDag").HasChildren() || effects.Elements().Any(effect => !effect.Is(A, "outerShdw")) || WordSmartArtText.HasVisibleDepth(threeDimensional) ||
            properties.Child(A, "grpFill").Exists || properties.Child(A, "gradFill").Child(A, "path").Exists ||
            outline.Child(A, "noFill").IsNone && (outline.Child(A, "gradFill").Exists || outline.Child(A, "custDash").Exists ||
                outline.Attr("cmpd") is not (null or "sng") || outline.Attr("algn") is not (null or "ctr"));
    }

    /// <summary>The paragraphs of a diagram's text for a drawing, which has no text flow of its own.</summary>
    private static List<OfficeRichTextParagraph> CreateNativeDiagramText(IReadOnlyList<WordParagraph> paragraphs, NativeFontMap? fontMap) {
        var result = new List<OfficeRichTextParagraph>(paragraphs.Count);
        foreach (WordParagraph paragraph in paragraphs) {
            OfficeXmlNode properties = paragraph.Node().WChild("pPr"), spacing = properties.WChild("spacing"), indent = properties.WChild("ind");
            var runs = new List<OfficeRichTextRun>();
            OfficeRichTextRun? bullet = null;
            foreach (WordParagraph run in GetNativeRuns(paragraph)) {
                NativeResolvedTextStyle style = ResolveNativeTextRunStyle(run, paragraph, nativeFontMap: fontMap);
                OfficeXmlNode node = run.RunNode();
                bool marker = node.WChild("tab").Exists;
                string text = node.WChild("br").Exists ? "\n" : node.WChild("t").InnerText;
                if (marker && OfficeSymbolFontEncoding.IsSymbolFont(node.WChild("rPr").WChild("rFonts").WAttr("ascii") ?? string.Empty) && text.Length > 0 &&
                    OfficeSymbolFontEncoding.TryGetScalar(node.WChild("rPr").WChild("rFonts").WAttr("ascii"), text[0] & 0xFF, out int scalar)) text = char.ConvertFromUtf32(scalar);
                if (!(style.EffectiveFontSize > 0D)) style = style with { EffectiveFontSize = style.FontSize ?? 18D };
                if (marker) bullet = CreateRun(new NativeCasedTextSegment(text, style));
                else if (text.Length > 0) runs.AddRange(GetNativeCaseSegments(text, style).Select(CreateRun));
            }
            if (runs.Count == 0) runs.Add(new OfficeRichTextRun(string.Empty,
                OfficeLength.Points((properties.WChild("rPr").WChild("sz").WInt32("val") ?? 36) / 2D), OfficeColor.Black));
            double Twips(OfficeXmlNode node, string name) => (node.WInt32(name) ?? 0) / 20D;
            double left = Twips(indent, "left"), first = Math.Max(0D, left + Twips(indent, "firstLine") - Twips(indent, "hanging"));
            OfficeAlignment alignment = properties.WChild("jc").WAttr("val") switch {
                "center" => OfficeAlignment.Center, "both" => OfficeAlignment.Justify,
                // In right-to-left text of Word, left is the side where a line ends.
                "right" => properties.WChild("bidi").Exists ? OfficeAlignment.Left : OfficeAlignment.Right,
                _ => properties.WChild("bidi").Exists ? OfficeAlignment.Right : OfficeAlignment.Left
            };
            double line = Math.Max(0.05D, Twips(spacing, "line"));
            OfficeLineSpacing lineSpacing = spacing.WAttr("lineRule") == "exact" ? OfficeLineSpacing.Exact(OfficeLength.Points(line)) : OfficeLineSpacing.Multiple(line / 12D * 1.2D);
            var margins = new OfficeTextPadding(0D, Twips(spacing, "before"), Twips(indent, "right"), Twips(spacing, "after"));
            var indents = new OfficeTextParagraphIndent(first, left);
            OfficeTextParagraphLabel? label = null;
            if (bullet != null && first < left && alignment is OfficeAlignment.Left or OfficeAlignment.Justify) label = OfficeTextParagraphLabel.AtPosition(bullet, first, textPosition: left);
            else if (bullet != null) runs.Insert(0, new OfficeRichTextRun(bullet.Text + " ", bullet.FontSize, bullet.Color, bullet.Bold, bullet.Italic, fontFamily: bullet.FontFamily));
            result.Add(label == null ? new OfficeRichTextParagraph(runs, alignment, lineSpacing, margins, indents) { KeepsFractionalAdvances = true }
                : new OfficeRichTextParagraph(runs, label, alignment, lineSpacing, margins, indents) { KeepsFractionalAdvances = true });
        }
        return result;

        static OfficeRichTextRun CreateRun(NativeCasedTextSegment segment) => new(segment.Text, OfficeLength.Points(segment.Style.EffectiveFontSize), segment.Style.Color ?? OfficeColor.Black,
            segment.Style.Bold, segment.Style.Italic, segment.Style.Underline, segment.Style.FontFamily ?? GetStandardFamily(segment.Style.Font), segment.Style.Strike, baseline: segment.Style.Baseline);

        // The text of a drawing names its font, also one of the standard fonts.
        static string? GetStandardFamily(PdfCore.PdfStandardFont? font) => font is not { } standard ? null : PdfCore.PdfStandardFontMapper.GetFontFamily(standard) switch {
            PdfCore.PdfStandardFont.TimesRoman => "Times", PdfCore.PdfStandardFont.Courier => "Courier", _ => null
        };
    }
}
