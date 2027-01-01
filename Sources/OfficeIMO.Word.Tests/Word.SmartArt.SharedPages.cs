using System.Text;
using DocumentFormat.OpenXml.Drawing.Diagrams;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using Xunit;
using OfficeIMO.TestSupport.OpenXml;

namespace OfficeIMO.Tests;

public sealed class WordSmartArtSharedPageTests {
    [Theory]
    [InlineData(WordSmartArtType.BasicProcess, "process")]
    [InlineData(WordSmartArtType.Cycle, "cycle")]
    [InlineData(WordSmartArtType.Hierarchy, "hierarchy")]
    [InlineData(WordSmartArtType.PictureOrgChart, "hierarchy")]
    public void SmartArtTextAndGeometrySurviveSharedPdfAndImagePages(object typeValue, string expectedProjection) {
        var type = (WordSmartArtType)typeValue;
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Before diagram");
        WordSmartArt smartArt = document.AddSmartArt(type);
        if (smartArt.CanModifyNodes)
            while (smartArt.NodeCount < (type == WordSmartArtType.Cycle ? 4 : 3)) smartArt.AddNode("Node");
        string[] labels = SetNodeLabels(smartArt);
        document.AddParagraph("After diagram");

        OfficeDrawing scene = Assert.IsType<OfficeDrawing>(WordSmartArtDrawingRenderer.CreateDrawing(smartArt, out string projection));
        Assert.Equal(expectedProjection, projection);
        var nodes = scene.Elements.OfType<OfficeDrawingText>().ToDictionary(text => text.Text);
        Assert.All(labels, label => Assert.True(nodes.ContainsKey(label), "Missing node " + label));
        if (projection == "process") {
            Assert.True(nodes[labels[0]].X < nodes[labels[1]].X);
            Assert.True(nodes[labels[1]].X < nodes[labels[2]].X);
            Assert.Equal(nodes[labels[0]].Y, nodes[labels[1]].Y, 5);
            Assert.Equal(labels.Length - 1, scene.Shapes.Count(shape => shape.Shape.StrokeEndMarker != null));
        } else if (projection == "cycle") {
            Assert.True(nodes[labels[0]].Y < nodes[labels[2]].Y);
            Assert.True(nodes[labels[1]].X > nodes[labels[3]].X);
            Assert.Equal(labels.Length, scene.Shapes.Count(shape => shape.Shape.StrokeEndMarker != null));
        } else if (projection == "hierarchy") {
            Assert.True(nodes[labels[0]].Y < nodes[labels[1]].Y);
            Assert.True(nodes[labels[1]].X < nodes[labels[2]].X);
        }

        var conversion = document.ConvertToPdfWithEvidence();
        // The pages show the diagram as its definition lays it out, so nothing is approximated.
        Assert.DoesNotContain(conversion.Warnings, warning => warning.Code.Contains("smart-art", StringComparison.Ordinal));
        AssertSharedSvgPages(document, conversion, labels.Concat(new[] { "Before diagram", "After diagram" }).ToArray());
    }

    [Fact]
    public void MappedSmartArtFallbackIsAllowedByStrictOmissionPolicy() {
        using WordDocument document = WordDocument.Create();
        WordSmartArt smartArt = document.AddSmartArt(WordSmartArtType.BasicProcess);
        while (smartArt.NodeCount < 3) smartArt.AddNode("Node");
        string[] labels = SetNodeLabels(smartArt);
        UseUnknownAlgorithm(document);
        OfficeImageExportResult image = document.ToImage(
            new WordImageExportOptions {
                Format = OfficeImageExportFormat.Svg
            });
        Assert.Contains(image.Diagnostics, diagnostic => diagnostic.Code == "native-smart-art-layout-approximated" &&
            diagnostic.LossKind == OfficeConversionLossKind.Approximation);
        Assert.DoesNotContain(image.Diagnostics, diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Omission);
        string svg = Encoding.UTF8.GetString(image.Bytes);
        Assert.All(labels, label => Assert.Contains(label, svg, StringComparison.Ordinal));
    }

    private const string DiagramLayoutRelationshipType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramLayout";
    private const string DiagramDrawingRelationshipType = "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing";
    private const string DiagramDataRelationshipType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData";
    private const string DiagramColorsRelationshipType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramColors";

    [Fact]
    public void UnknownDiagramLayoutRetainsAllNodeTextInAnExplicitFallback() {
        using WordDocument document = WordDocument.Create();
        WordSmartArt smartArt = document.AddSmartArt(WordSmartArtType.BasicProcess);
        while (smartArt.NodeCount < 3) smartArt.AddNode("Node");
        string[] labels = SetNodeLabels(smartArt);
        WordPackageXml.Edit(document, Assert.Single(WordPackageXml.Parts(document, DiagramLayoutRelationshipType)),
            xml => new DocumentFormat.OpenXml.Drawing.Diagrams.LayoutDefinition(xml), layout => layout.UniqueId = "urn:officeimo:unknown-layout");
        UseUnknownAlgorithm(document);
        var conversion = document.ConvertToPdfWithEvidence();
        Assert.Contains(conversion.Warnings, warning => warning.Code == "native-smart-art-layout-approximated" &&
            warning.Message.Contains("text layout", StringComparison.Ordinal));
        AssertSharedSvgPages(document, conversion, labels, "native-smart-art-layout-approximated");
    }

    [Fact]
    public void IncompletePersistedLayoutCannotDropAnEditableNode() {
        using WordDocument document = WordDocument.Create();
        WordSmartArt smartArt = document.AddSmartArt(WordSmartArtType.CustomSmartArt1);
        string[] labels = SetNodeLabels(smartArt);
        string modelId = StoredModels(document)[labels[0]];
        UseUnknownAlgorithm(document);
        WordPackageXml.Edit(document, Assert.Single(WordPackageXml.Parts(document, DiagramDrawingRelationshipType)),
            xml => new DocumentFormat.OpenXml.Office.Drawing.Drawing(xml),
            drawing => drawing.Descendants<DocumentFormat.OpenXml.Office.Drawing.Shape>().First(shape => shape.ModelId?.Value == modelId).Remove());
        var conversion = document.ConvertToPdfWithEvidence();
        Assert.Contains(conversion.Warnings, warning => warning.Code == "native-smart-art-layout-approximated");
        AssertSharedSvgPages(document, conversion, labels, "native-smart-art-layout-approximated");
    }

    // The drawing that Word stores with a diagram has its shapes, colors and text at their places. A shape can be turned while its
    // text stays upright. The space after the last paragraph is not used, the end of an empty paragraph sets its height, a bullet hangs
    // before its text, text takes the color set's color, and the diagram stands inside its effect extent. A diagram whose text was changed after that, or changed places, keeps the approximate layout.
    [Theory]
    [InlineData(null)]
    [InlineData("Other", "Node1")]
    [InlineData("Node1", "Node0")]
    public void StoredDiagramDrawingIsDrawnAsItIs(params string[]? changes) {
        bool changed = changes != null;
        const string Namespaces = "xmlns:dsp=\"http://schemas.microsoft.com/office/drawing/2008/diagram\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"";
        var models = new Dictionary<string, string>();
        string Shape(string name, string color, string turn, int x, int y, int width, int height, string textTurn, int textX, int textY, int textWidth, int textHeight, string paragraph = "") =>
            $"<dsp:sp modelId=\"{models[name]}\"><dsp:nvSpPr><dsp:cNvPr id=\"0\" name=\"\"/><dsp:cNvSpPr/></dsp:nvSpPr><dsp:spPr><a:xfrm{turn}><a:off x=\"{x * 12700}\" y=\"{y * 12700}\"/><a:ext cx=\"{width * 12700}\" cy=\"{height * 12700}\"/></a:xfrm>" +
            $"<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val=\"{color}\"/></a:solidFill></dsp:spPr><dsp:txBody><a:bodyPr lIns=\"0\" tIns=\"0\" rIns=\"0\" bIns=\"0\" anchor=\"ctr\"/><a:lstStyle/><a:p><a:endParaRPr sz=\"100\"/></a:p><a:p>{(paragraph.Length > 0 ? paragraph : "<a:pPr algn=\"ctr\"><a:spcAft><a:spcPct val=\"200000\"/></a:spcAft></a:pPr>")}<a:r><a:rPr sz=\"1200\"/><a:t>{name}</a:t></a:r></a:p></dsp:txBody>" +
            $"<dsp:txXfrm{textTurn}><a:off x=\"{textX * 12700}\" y=\"{textY * 12700}\"/><a:ext cx=\"{textWidth * 12700}\" cy=\"{textHeight * 12700}\"/></dsp:txXfrm></dsp:sp>";
        using WordDocument document = WordDocument.Create();
        WordSmartArt smartArt = document.AddSmartArt(WordSmartArtType.CustomSmartArt1);
        for (int index = 0; index < smartArt.NodeCount; index++) smartArt.SetNodeText(index, index switch { 0 => "Node0", 1 => "Node1", 2 => "Alpha Gamma", _ => string.Empty });
        UseUnknownAlgorithm(document);
        foreach (var shape in StoredModels(document)) models[shape.Key] = shape.Value;
        WordNodeXml.Edit<DocumentFormat.OpenXml.Wordprocessing.Drawing>(document, smartArt.DrawingNode, drawing => {
            drawing.Inline!.Extent!.Cx = 300L * 12700L;
            drawing.Inline.Extent.Cy = 200L * 12700L;
            drawing.Inline.EffectExtent = new DocumentFormat.OpenXml.Drawing.Wordprocessing.EffectExtent { LeftEdge = 20L * 12700L, TopEdge = 0L, RightEdge = 0L, BottomEdge = 0L };
        });
        WordPackageXml.Replace(Assert.Single(WordPackageXml.Parts(document, DiagramDrawingRelationshipType)), Encoding.UTF8.GetBytes($"<dsp:drawing {Namespaces}><dsp:spTree><dsp:nvGrpSpPr/><dsp:grpSpPr/>" +
            // 40 points wide and 100 high on the page, reaching past the diagram only before the turn.
            Shape("Node0", "FF0000", " rot=\"5400000\"", -30, 50, 100, 40, " rot=\"-5400000\"", 0, 20, 40, 100) +
            Shape("Node1", "0000FF", string.Empty, 200, 100, 80, 60, string.Empty, 200, 100, 80, 60) +
            Shape("Alpha Gamma", "FFFF00", string.Empty, 100, 0, 60, 60, string.Empty, 100, 0, 60, 60,
                "<a:pPr marL=\"152400\" indent=\"-152400\"><a:buChar char=\"-\"/></a:pPr>") + "</dsp:spTree></dsp:drawing>"));
        WordPackageXml.Replace(Assert.Single(WordPackageXml.Parts(document, DiagramColorsRelationshipType)), Encoding.UTF8.GetBytes(
            "<dgm:colorsDef xmlns:dgm=\"http://schemas.openxmlformats.org/drawingml/2006/diagram\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">" +
            "<dgm:styleLbl name=\"node1\"><dgm:txFillClrLst><a:srgbClr val=\"00FF00\"/></dgm:txFillClrLst></dgm:styleLbl></dgm:colorsDef>"));
        for (int index = 0; index < changes?.Length; index++) smartArt.SetNodeText(index, changes[index]);
        var conversion = document.ConvertToPdfWithEvidence();
        Assert.Equal(changed, conversion.Warnings.Any(warning => warning.Code.StartsWith("native-smart-art-", StringComparison.Ordinal)));
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(conversion.ToBytes());
        var page = pdf.GetPage(1);
        Assert.All(changes ?? new[] { "Node1" }, text => Assert.Contains(text, page.GetWords().Select(word => word.Text)));
        if (changed) return;
        UglyToad.PdfPig.Core.PdfRectangle Box(double red, double blue) => Assert.Single(page.Paths,
            path => path.IsFilled && path.FillColor?.ToRGBValues() == (red, 0D, blue)).GetBoundingRectangle()!.Value;
        var turned = Box(1D, 0D);
        var upright = Box(0D, 1D);
        Assert.Equal((40D, 100D), (Math.Round(turned.Width, 1), Math.Round(turned.Height, 1)));
        Assert.Equal((200D, 40D), (Math.Round(upright.Left - turned.Left, 1), Math.Round(turned.Bottom - upright.Bottom, 1)));
        Assert.Equal(document.PageSetup.Margins.Left.GetValueOrDefault().ToPoints() + 20D, turned.Left, 1D);
        UglyToad.PdfPig.Content.Word Word(string text) => Assert.Single(page.GetWords(), candidate => candidate.Text == text);
        Assert.Equal(Word("Alpha").Letters[0].StartBaseLine.X, Word("Gamma").Letters[0].StartBaseLine.X, 1);
        Assert.True(Word("Alpha").Letters[0].StartBaseLine.Y - Word("Gamma").Letters[0].StartBaseLine.Y > 10D);
        Assert.Equal((0D, 1D, 0D), Word("Alpha").Letters[0].Color!.ToRGBValues());
        foreach (var (name, box) in new[] { ("Node0", turned), ("Node1", upright) }) {
            var word = Word(name);
            Assert.Equal(UglyToad.PdfPig.Content.TextOrientation.Horizontal, word.TextOrientation);
            Assert.Equal(box.Centroid.X, word.BoundingBox.Centroid.X, 1D);
            Assert.Equal(box.Centroid.Y, word.BoundingBox.Centroid.Y, 3D);
        }
    }

    private const string DiagramNamespaces = "xmlns:dsp=\"http://schemas.microsoft.com/office/drawing/2008/diagram\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"";

    /// <summary>The shape of the stored drawing that shows each label of the diagram.</summary>
    private static Dictionary<string, string> StoredModels(WordDocument document) {
        System.Xml.Linq.XDocument data = WordPackageXml.XDocument(Assert.Single(WordPackageXml.Parts(document, DiagramDataRelationshipType)));
        var shapes = new HashSet<string?>(WordPackageXml.XDocument(Assert.Single(WordPackageXml.Parts(document, DiagramDrawingRelationshipType))).Descendants()
            .Where(element => element.Name.LocalName == "sp").Select(shape => (string?)shape.Attribute("modelId")));
        var models = new Dictionary<string, string>();
        foreach (System.Xml.Linq.XElement node in data.Descendants().Where(element => element.Name.LocalName == "pt")) {
            string text = string.Concat(node.Descendants().Where(element => element.Name.LocalName == "t" && !element.HasElements).Select(element => element.Value));
            if (text.Length > 0) models[text] = data.Descendants().Where(element => element.Name.LocalName == "cxn" && (string?)element.Attribute("type") == "presOf" &&
                (string?)element.Attribute("srcId") == (string?)node.Attribute("modelId")).Select(element => (string)element.Attribute("destId")!).First(id => shapes.Contains(id));
        }
        return models;
    }

    /// <summary>Gives a diagram a layout definition that can't be followed, so that only its stored drawing or the approximate layout is left.</summary>
    private static void UseUnknownAlgorithm(WordDocument document) {
        var part = Assert.Single(WordPackageXml.Parts(document, DiagramLayoutRelationshipType));
        System.Xml.Linq.XDocument layout = WordPackageXml.XDocument(part);
        foreach (System.Xml.Linq.XElement algorithm in layout.Descendants().Where(element => element.Name.LocalName == "alg")) algorithm.SetAttributeValue("type", "unknown");
        WordPackageXml.Replace(part, Encoding.UTF8.GetBytes(layout.ToString(System.Xml.Linq.SaveOptions.DisableFormatting)));
    }

    /// <summary>Adds a diagram of 200 by 100 points whose stored drawing is one red box around the only text, and whose layout can't be followed.</summary>
    private static WordSmartArt AddStoredDiagram(WordDocument document, WordParagraph paragraph, string paragraphProperties = "", string more = "") {
        WordSmartArt smartArt = paragraph.AddSmartArt(WordSmartArtType.CustomSmartArt1);
        for (int index = 0; index < smartArt.NodeCount; index++) smartArt.SetNodeText(index, index == 0 ? "Node0" : string.Empty);
        WordNodeXml.Edit<DocumentFormat.OpenXml.Wordprocessing.Drawing>(document, smartArt.DrawingNode, drawing => {
            drawing.Inline!.Extent!.Cx = 200L * 12700L;
            drawing.Inline.Extent.Cy = 100L * 12700L;
        });
        UseUnknownAlgorithm(document);
        string model = StoredModels(document)["Node0"];
        string extent = $"cx=\"{200 * 12700}\" cy=\"{100 * 12700}\"";
        WordPackageXml.Replace(Assert.Single(WordPackageXml.Parts(document, DiagramDrawingRelationshipType)), Encoding.UTF8.GetBytes(
            $"<dsp:drawing {DiagramNamespaces}><dsp:spTree><dsp:nvGrpSpPr/><dsp:grpSpPr/><dsp:sp modelId=\"{model}\"><dsp:nvSpPr><dsp:cNvPr id=\"0\" name=\"\"/><dsp:cNvSpPr/></dsp:nvSpPr>" +
            $"<dsp:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext {extent}/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill></dsp:spPr>" +
            $"<dsp:txBody><a:bodyPr/><a:lstStyle/><a:p>{paragraphProperties}<a:r><a:rPr sz=\"1200\"/><a:t>Node0</a:t></a:r></a:p>{more}</dsp:txBody>" +
            $"<dsp:txXfrm><a:off x=\"0\" y=\"0\"/><a:ext {extent}/></dsp:txXfrm></dsp:sp></dsp:spTree></dsp:drawing>"));
        return smartArt;
    }

    // Text of the stored drawing that is not in the paragraphs of a shape is not drawn from it: the diagram keeps the approximate layout.
    [Theory]
    [InlineData("<a:r><a:t>Node0</a:t></a:r>")]
    [InlineData("<a:p><a:r><a:t>Node</a:t></a:r></a:p><a:r><a:t>0</a:t></a:r>")]
    [InlineData("<a:p><a:r><a:t>Node</a:t><a:t>0</a:t></a:r></a:p>")]
    [InlineData("<a:p><a:br><a:t>Node0</a:t></a:br></a:p>")]
    public void StoredDiagramWithTextOutsideItsParagraphsIsApproximated(string text) {
        using WordDocument document = WordDocument.Create();
        AddStoredDiagram(document, document.AddParagraph("Before"));
        var part = Assert.Single(WordPackageXml.Parts(document, DiagramDrawingRelationshipType));
        string stored = WordPackageXml.XDocument(part).ToString(System.Xml.Linq.SaveOptions.DisableFormatting);
        int start = stored.IndexOf("<a:p>", StringComparison.Ordinal), end = stored.IndexOf("</dsp:txBody>", StringComparison.Ordinal);
        WordPackageXml.Replace(part, Encoding.UTF8.GetBytes(stored.Substring(0, start) + text + stored.Substring(end)));
        var conversion = document.ConvertToPdfWithEvidence();
        Assert.Contains(conversion.Warnings, warning => warning.Code.StartsWith("native-smart-art-", StringComparison.Ordinal));
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(conversion.ToBytes());
        Assert.Contains("Node0", pdf.GetPage(1).Text);
    }

    // A size that nothing can be drawn at does not stop the export.
    [Theory]
    [InlineData("<a:ext cx=\"2540000\"", "<a:ext cx=\"9223372036854775807\"")]
    [InlineData("blurRad=\"40000\"", "blurRad=\"2147483647\"")]
    public void StoredDiagramWithAnImpossibleSizeIsApproximated(string size, string impossible) {
        using WordDocument document = WordDocument.Create();
        AddStoredDiagram(document, document.AddParagraph("Before"));
        var part = Assert.Single(WordPackageXml.Parts(document, DiagramDrawingRelationshipType));
        string stored = WordPackageXml.XDocument(part).ToString(System.Xml.Linq.SaveOptions.DisableFormatting)
            .Replace("</dsp:spPr>", "<a:effectLst><a:outerShdw blurRad=\"40000\" dist=\"20000\" dir=\"5400000\"><a:srgbClr val=\"000000\"/></a:outerShdw></a:effectLst></dsp:spPr>");
        foreach (bool changed in new[] { false, true }) {
            WordPackageXml.Replace(part, Encoding.UTF8.GetBytes(changed ? stored.Replace(size, impossible) : stored));
            var conversion = document.ConvertToPdfWithEvidence();
            Assert.Equal(changed, conversion.Warnings.Any(warning => warning.Code.StartsWith("native-smart-art-", StringComparison.Ordinal)));
            using var pdf = UglyToad.PdfPig.PdfDocument.Open(conversion.ToBytes());
            Assert.Contains("Node0", pdf.GetPage(1).Text);
        }
    }

    // Formatting that Word shows and the drawing does without is reported. Formatting that is drawn, and settings that change nothing, are not.
    [Theory]
    [InlineData("</dsp:spPr>", "<a:effectLst><a:glow rad=\"127000\"><a:srgbClr val=\"0000FF\"/></a:glow></a:effectLst></dsp:spPr>", true)]
    [InlineData("</dsp:spPr>", "<a:effectLst><a:softEdge rad=\"127000\"/></a:effectLst></dsp:spPr>", true)]
    [InlineData("</dsp:spPr>", "<a:effectLst><a:reflection stA=\"50000\" endPos=\"90000\"/></a:effectLst></dsp:spPr>", true)]
    [InlineData("</dsp:spPr>", "<a:scene3d><a:camera prst=\"orthographicFront\"/><a:lightRig rig=\"threePt\" dir=\"t\"/></a:scene3d><a:sp3d><a:bevelT w=\"139700\" h=\"139700\"/></a:sp3d></dsp:spPr>", true)]
    [InlineData("</dsp:spPr>", "<a:scene3d><a:camera prst=\"isometricOffAxis1Right\"/><a:lightRig rig=\"threePt\" dir=\"t\"/></a:scene3d></dsp:spPr>", true)]
    [InlineData("<a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill>", "<a:pattFill prst=\"wdUpDiag\"><a:fgClr><a:srgbClr val=\"FF0000\"/></a:fgClr><a:bgClr><a:srgbClr val=\"FFFFFF\"/></a:bgClr></a:pattFill>", true)]
    [InlineData("<a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill>", "<a:gradFill><a:gsLst><a:gs pos=\"0\"><a:srgbClr val=\"FF0000\"/></a:gs><a:gs pos=\"100000\"><a:srgbClr val=\"0000FF\"/></a:gs></a:gsLst><a:path path=\"rect\"/></a:gradFill>", true)]
    [InlineData("</dsp:spPr>", "<a:ln w=\"76200\" cmpd=\"dbl\"><a:solidFill><a:srgbClr val=\"0000FF\"/></a:solidFill></a:ln></dsp:spPr>", true)]
    [InlineData("</dsp:spPr>", "<a:ln w=\"76200\" algn=\"in\"><a:solidFill><a:srgbClr val=\"0000FF\"/></a:solidFill></a:ln></dsp:spPr>", true)]
    [InlineData("</dsp:spPr>", "<a:ln w=\"76200\"><a:gradFill><a:gsLst><a:gs pos=\"0\"><a:srgbClr val=\"FF0000\"/></a:gs><a:gs pos=\"100000\"><a:srgbClr val=\"0000FF\"/></a:gs></a:gsLst></a:gradFill></a:ln></dsp:spPr>", true)]
    [InlineData("<a:xfrm>", "<a:xfrm flipV=\"1\">", false)]
    [InlineData("<a:bodyPr/>", "<a:bodyPr anchorCtr=\"1\"></a:bodyPr>", true)]
    [InlineData("<a:bodyPr/>", "<a:bodyPr vertOverflow=\"clip\"></a:bodyPr>", true)]
    [InlineData("<a:bodyPr/>", "<a:bodyPr vertOverflow=\"ellipsis\"></a:bodyPr>", true)]
    [InlineData("<a:bodyPr/>", "<a:bodyPr><a:normAutofit fontScale=\"50000\"/></a:bodyPr>", false)]
    [InlineData("<a:bodyPr/>", "<a:bodyPr><a:prstTxWarp prst=\"textWave1\"><a:avLst/></a:prstTxWarp></a:bodyPr>", true)]
    [InlineData("<a:bodyPr/>", "<a:bodyPr><a:sp3d><a:bevelT w=\"38100\" h=\"38100\"/></a:sp3d></a:bodyPr>", true)]
    [InlineData("<a:lstStyle/>", "<a:lstStyle><a:lvl1pPr algn=\"r\"><a:defRPr b=\"1\"/></a:lvl1pPr></a:lstStyle>", true)]
    [InlineData("<a:p>", "<a:p><a:pPr rtl=\"1\"></a:pPr>", false)]
    [InlineData("<a:p>", "<a:p><a:pPr algn=\"dist\"></a:pPr>", true)]
    [InlineData("<a:p>", "<a:p><a:pPr><a:defRPr b=\"1\"/></a:pPr>", true)]
    [InlineData("<a:p>", "<a:p><a:pPr marL=\"152400\" indent=\"-152400\"><a:buClr><a:srgbClr val=\"0000FF\"/></a:buClr><a:buChar char=\"-\"/></a:pPr>", true)]
    [InlineData("<a:p>", "<a:p><a:pPr marL=\"152400\" indent=\"-152400\"><a:buSzPct val=\"200000\"/><a:buChar char=\"-\"/></a:pPr>", true)]
    [InlineData("Node0", "Node&#9;0", true)]
    [InlineData("<a:rPr sz=\"1200\"/>", "<a:rPr sz=\"1200\" spc=\"600\"/>", false)]
    [InlineData("<a:rPr sz=\"1200\"/>", "<a:rPr sz=\"1200\" u=\"dbl\"/>", true)]
    [InlineData("<a:rPr sz=\"1200\"/>", "<a:rPr sz=\"1200\" baseline=\"90000\"/>", true)]
    [InlineData("<a:rPr sz=\"1200\"/>", "<a:rPr sz=\"1200\" baseline=\"30000\"/>", false)]
    [InlineData("<a:rPr sz=\"1200\"/>", "<a:rPr sz=\"1200\" baseline=\"-25000\"/>", false)]
    [InlineData("<a:rPr sz=\"1200\"/>", "<a:rPr sz=\"1200\" strike=\"dblStrike\"/>", true)]
    [InlineData("<a:rPr sz=\"1200\"/>", "<a:rPr sz=\"1200\"><a:solidFill><a:srgbClr val=\"0000FF\"><a:alpha val=\"30000\"/></a:srgbClr></a:solidFill></a:rPr>", true)]
    [InlineData("<a:rPr sz=\"1200\"/>", "<a:rPr sz=\"1200\"><a:noFill/></a:rPr>", true)]
    [InlineData("<a:rPr sz=\"1200\"/>", "<a:rPr sz=\"1200\"><a:gradFill><a:gsLst><a:gs pos=\"0\"><a:srgbClr val=\"FF0000\"/></a:gs><a:gs pos=\"100000\"><a:srgbClr val=\"0000FF\"/></a:gs></a:gsLst></a:gradFill></a:rPr>", true)]
    [InlineData("<a:rPr sz=\"1200\"/>", "<a:rPr sz=\"1200\"><a:ln w=\"12700\"><a:solidFill><a:srgbClr val=\"0000FF\"/></a:solidFill></a:ln></a:rPr>", true)]
    [InlineData("<a:rPr sz=\"1200\"/>", "<a:rPr sz=\"1200\"><a:effectLst><a:glow rad=\"127000\"><a:srgbClr val=\"0000FF\"/></a:glow></a:effectLst></a:rPr>", true)]
    [InlineData("<a:rPr sz=\"1200\"/>", "<a:rPr sz=\"1200\"><a:highlight><a:srgbClr val=\"0000FF\"/></a:highlight></a:rPr>", true)]
    [InlineData("<dgm:bg/>", "<dgm:bg><a:solidFill><a:srgbClr val=\"0000FF\"/></a:solidFill></dgm:bg>", false)]
    [InlineData("<dgm:whole/>", "<dgm:whole><a:ln w=\"38100\"><a:solidFill><a:srgbClr val=\"0000FF\"/></a:solidFill></a:ln></dgm:whole>", false)]
    [InlineData("</dsp:spPr>", "<a:ln w=\"12700\" cap=\"flat\" cmpd=\"sng\" algn=\"ctr\"><a:solidFill><a:srgbClr val=\"0000FF\"/></a:solidFill><a:prstDash val=\"solid\"/></a:ln><a:effectLst/></dsp:spPr>", false)]
    [InlineData("</dsp:spPr>", "<a:scene3d><a:camera prst=\"orthographicFront\"/><a:lightRig rig=\"threePt\" dir=\"t\"/></a:scene3d><a:sp3d extrusionH=\"57150\" prstMaterial=\"plastic\"/></dsp:spPr>", false)]
    [InlineData("<a:bodyPr/>", "<a:bodyPr spcFirstLastPara=\"0\" vert=\"horz\" wrap=\"square\" numCol=\"1\" spcCol=\"1270\" anchor=\"ctr\" anchorCtr=\"0\" vertOverflow=\"overflow\"><a:normAutofit/></a:bodyPr>", false)]
    [InlineData("<a:p>", "<a:p><a:pPr algn=\"l\" defTabSz=\"1066800\" lvl=\"0\" rtl=\"0\"><a:buClr><a:srgbClr val=\"0000FF\"/></a:buClr><a:buNone/></a:pPr>", false)]
    [InlineData("<a:rPr sz=\"1200\"/>", "<a:rPr lang=\"en-US\" sz=\"1200\" kern=\"1200\" spc=\"0\" u=\"none\" strike=\"noStrike\"><a:ln><a:noFill/></a:ln><a:solidFill><a:srgbClr val=\"0000FF\"/></a:solidFill><a:effectLst/></a:rPr>", false)]
    [InlineData("<dgm:bg/>", "<dgm:bg><a:noFill/></dgm:bg>", false)]
    public void StoredDiagramReportsFormattingItCannotShow(string setting, string changed, bool approximated) {
        using WordDocument document = WordDocument.Create();
        AddStoredDiagram(document, document.AddParagraph("Before"));
        Assert.True(ReplaceInDiagram(document, setting, changed), "No " + setting);
        var conversion = document.ConvertToPdfWithEvidence();
        Assert.Equal(approximated, conversion.Warnings.Any(warning => warning.Code.StartsWith("native-smart-art-", StringComparison.Ordinal)));
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(conversion.ToBytes());
        Assert.Contains("Node", pdf.GetPage(1).Text, StringComparison.Ordinal);
    }

    // Right-to-left text keeps its left or right alignment, but its margins and first line change sides.
    [Theory]
    [InlineData("rtl=\"1\"", false, 0D)]
    [InlineData("rtl=\"1\" algn=\"r\"", true, 0D)]
    [InlineData("rtl=\"1\" algn=\"r\" marL=\"304800\"", true, 24D)]
    [InlineData("rtl=\"1\" algn=\"r\" marL=\"304800\" indent=\"-152400\"", true, 12D)]
    [InlineData("rtl=\"1\" algn=\"l\" marR=\"304800\"", false, 24D)]
    [InlineData("algn=\"l\" indent=\"-152400\"", false, 0D)]
    public void StoredDiagramDrawsRightToLeftText(string properties, bool right, double inside) {
        using WordDocument document = WordDocument.Create();
        AddStoredDiagram(document, document.AddParagraph("Before"), $"<a:pPr {properties}/>");
        // Neutral characters at the end show the direction of the paragraph.
        Assert.True(ReplaceInDiagram(document, "Node0", "\u05D0\u05D1 Node0!"));
        var conversion = document.ConvertToPdfWithEvidence();
        Assert.DoesNotContain(conversion.Warnings, warning => warning.Code.StartsWith("native-smart-art-", StringComparison.Ordinal));
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(conversion.ToBytes());
        var page = pdf.GetPage(1);
        var box = Assert.Single(page.Paths, path => path.IsFilled && path.FillColor?.ToRGBValues() == (1D, 0D, 0D)).GetBoundingRectangle()!.Value;
        var letters = page.Letters.Where(letter => letter.StartBaseLine.Y < box.Top && letter.StartBaseLine.Y > box.Bottom && !string.IsNullOrWhiteSpace(letter.Value)).ToList();
        const double inset = 7.2D;
        if (right) Assert.Equal(box.Right - inset - inside, letters.Max(letter => letter.EndBaseLine.X), 0.5D);
        else Assert.Equal(box.Left + inset + inside, letters.Min(letter => letter.StartBaseLine.X), 0.5D);
        double mark = letters.Single(letter => letter.Value == "!").StartBaseLine.X, name = letters.First(letter => letter.Value == "N").StartBaseLine.X;
        Assert.Equal(properties.Contains("rtl", StringComparison.Ordinal), mark < name);
    }

    /// <summary>Changes the markup of a diagram's model and stored drawing, and says whether any of it was there.</summary>
    private static bool ReplaceInDiagram(WordDocument document, string text, string changed) {
        bool found = false;
        foreach (string type in new[] { DiagramDrawingRelationshipType, DiagramDataRelationshipType }) {
            var part = Assert.Single(WordPackageXml.Parts(document, type));
            string xml = WordPackageXml.XDocument(part).ToString(System.Xml.Linq.SaveOptions.DisableFormatting).Replace(" />", "/>");
            if (!xml.Contains(text)) continue;
            found = true;
            WordPackageXml.Replace(part, Encoding.UTF8.GetBytes(xml.Replace(text, changed)));
        }
        return found;
    }

    // Text turns with its shape unless it stays upright.
    [Theory]
    [InlineData("10800000", "upright=\"1\"", false)]
    [InlineData("10800000", "upright=\"0\"", true)]
    [InlineData("0", "upright=\"1\"", false)]
    public void StoredDiagramTextTurnsWithItsShapeUnlessUpright(string turn, string upright, bool turned) {
        using WordDocument document = WordDocument.Create();
        AddStoredDiagram(document, document.AddParagraph("Before"));
        Assert.True(ReplaceInDiagram(document, "<a:xfrm>", $"<a:xfrm rot=\"{turn}\">") && ReplaceInDiagram(document, "<a:bodyPr/>", $"<a:bodyPr {upright}/>"));
        var conversion = document.ConvertToPdfWithEvidence();
        Assert.DoesNotContain(conversion.Warnings, warning => warning.Code.StartsWith("native-smart-art-", StringComparison.Ordinal));
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(conversion.ToBytes());
        Assert.Equal(turned ? UglyToad.PdfPig.Content.TextOrientation.Rotate180 : UglyToad.PdfPig.Content.TextOrientation.Horizontal,
            Assert.Single(pdf.GetPage(1).Letters, letter => letter.Value == "N").TextOrientation);
    }

    // Office lays a diagram out again when its frame changes. Until then the stored drawing is made to fit the frame, text included.
    // Text without a size has 18 points, and a group of shapes gets smaller like a shape.
    [Theory]
    [InlineData(true, false, 6D)]
    [InlineData(false, false, 9D)]
    [InlineData(true, true, 6D)]
    public void StoredDiagramOfALargerFrameIsMadeToFit(bool sized, bool grouped, double size) {
        using WordDocument document = WordDocument.Create();
        WordSmartArt smartArt = AddStoredDiagram(document, document.AddParagraph("Before"));
        if (!sized) Assert.True(ReplaceInDiagram(document, "<a:rPr sz=\"1200\"/>", string.Empty));
        if (grouped) {
            string extent = $"cx=\"{200 * 12700}\" cy=\"{100 * 12700}\"";
            var part = Assert.Single(WordPackageXml.Parts(document, DiagramDrawingRelationshipType));
            WordPackageXml.Replace(part, Encoding.UTF8.GetBytes(WordPackageXml.XDocument(part).ToString(System.Xml.Linq.SaveOptions.DisableFormatting)
                .Replace("<dsp:sp ", "<dsp:grpSp><dsp:nvGrpSpPr/><dsp:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext " + extent + "/><a:chOff x=\"0\" y=\"0\"/><a:chExt " + extent + "/></a:xfrm></dsp:grpSpPr><dsp:sp ")
                .Replace("</dsp:sp>", "</dsp:sp></dsp:grpSp>")));
        }
        WordNodeXml.Edit<DocumentFormat.OpenXml.Wordprocessing.Drawing>(document, smartArt.DrawingNode, drawing => {
            drawing.Inline!.Extent!.Cx = 100L * 12700L;
            drawing.Inline.Extent.Cy = 60L * 12700L;
        });
        var conversion = document.ConvertToPdfWithEvidence();
        Assert.Contains(conversion.Warnings, warning => warning.Code == "native-smart-art-persisted-layout");
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(conversion.ToBytes());
        var page = pdf.GetPage(1);
        var box = Assert.Single(page.Paths, path => path.IsFilled && path.FillColor?.ToRGBValues() == (1D, 0D, 0D)).GetBoundingRectangle()!.Value;
        Assert.Equal((100D, 50D), (Math.Round(box.Width, 1), Math.Round(box.Height, 1)));
        Assert.Equal(size, Assert.Single(page.GetWords(), word => word.Text == "Node0").Letters[0].PointSize, 1);
    }

    // Versions up to 4.1 wrote definitions without an algorithm, by which Word draws all items over each other.
    [Theory]
    [InlineData(WordSmartArtType.Cycle)]
    [InlineData(WordSmartArtType.ContinuousBlockProcess)]
    public void DiagramOfAnOlderVersionGetsTheCurrentLayoutWhenItIsEdited(object typeValue) {
        using WordDocument document = WordDocument.Create();
        WordSmartArt smartArt = document.AddParagraph().AddSmartArt((WordSmartArtType)typeValue);
        SetNodeLabels(smartArt);
        var layout = Assert.Single(WordPackageXml.Parts(document, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramLayout"));
        System.Xml.Linq.XDocument definition = WordPackageXml.XDocument(layout), current = new(definition);
        System.Xml.Linq.XNamespace dgm = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
        System.Xml.Linq.Extensions.Remove(definition.Descendants(dgm + "alg"));
        definition.Descendants(dgm + "cat").Single().SetAttributeValue("pri", "1000");
        WordPackageXml.Replace(layout, Encoding.UTF8.GetBytes(definition.ToString()));
        Assert.Contains(document.ConvertToPdfWithEvidence().Warnings, warning => warning.Code == "native-smart-art-layout-approximated");

        smartArt.SetNodeText(0, "Edited");
        Assert.True(System.Xml.Linq.XNode.DeepEquals(current.Root, WordPackageXml.XDocument(layout).Root));
    }

    // A diagram in a line of text is one drawing, whose text has no letter spacing.
    [Fact]
    public void StoredDiagramInALineOfTextReportsLetterSpacingOnce() {
        using WordDocument document = WordDocument.Create();
        AddStoredDiagram(document, document.AddParagraph("Before "));
        document.Paragraphs.Single(paragraph => paragraph.IsSmartArt).AddText("after");
        Assert.True(ReplaceInDiagram(document, "<a:rPr sz=\"1200\"/>", "<a:rPr sz=\"1200\" spc=\"600\"/>"));
        Assert.Single(document.ConvertToPdfWithEvidence().Warnings, warning => warning.Code == "native-smart-art-persisted-layout");
    }

    [Theory]
    [InlineData("all", 12D)]
    [InlineData("small", 9.5D)]
    public void StoredDiagramDrawsCapitals(string capitals, double size) {
        using WordDocument document = WordDocument.Create();
        AddStoredDiagram(document, document.AddParagraph("Before"));
        Assert.True(ReplaceInDiagram(document, "<a:rPr sz=\"1200\"/>", $"<a:rPr sz=\"1200\" cap=\"{capitals}\"/>"));
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ConvertToPdfWithEvidence().ToBytes());
        Assert.Equal((12D, size), (Letter("N"), Letter("D")));

        double Letter(string value) => Math.Round(Assert.Single(pdf.GetPage(1).Letters, letter => letter.Value == value).PointSize, 1);
    }

    // A cell, a text in columns and a line of text take a diagram as one drawing. Its text keeps its font there too.
    [Theory]
    [InlineData("cell")]
    [InlineData("columns")]
    [InlineData("line")]
    public void StoredDiagramDrawnAsOneObjectKeepsItsFont(string place) {
        using WordDocument document = WordDocument.Create();
        if (place == "columns") document.Sections[0].ColumnCount = 2;
        AddStoredDiagram(document, place == "cell" ? document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0] : document.AddParagraph("Before "));
        document.AddParagraph("Q").FontFamily = "Courier New";
        if (place == "line") document.Paragraphs.Single(paragraph => paragraph.IsSmartArt).AddText("after");
        Assert.True(ReplaceInDiagram(document, "<a:rPr sz=\"1200\"/>", "<a:rPr sz=\"1200\"><a:latin typeface=\"Courier New\"/></a:rPr>"));
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ConvertToPdfWithEvidence().ToBytes());
        // A computer without the font draws both in the same substitute.
        Assert.Equal(Font("Q"), Font("N"));

        string Font(string value) => Assert.Single(pdf.GetPage(1).Letters, letter => letter.Value == value).FontName!.Split('+').Last();
    }

    // The background of a diagram is in its data, and so is the relationship of a picture there.
    [Fact]
    public void StoredDiagramShowsTheBackgroundPictureOfItsData() {
        using WordDocument document = WordDocument.Create();
        AddStoredDiagram(document, document.AddParagraph("Before"));
        var data = Assert.Single(WordPackageXml.Parts(document, DiagramDataRelationshipType));
        byte[] picture = OfficePngWriter.Encode(new OfficeRasterImage(2, 2, OfficeColor.FromRgb(0, 0, 255)));
        string id = data.AddImagePart("image/png", picture);
        Assert.True(ReplaceInDiagram(document, "<dgm:bg/>", "<dgm:bg><a:blipFill><a:blip xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:embed=\"" + id + "\"/><a:stretch><a:fillRect/></a:stretch></a:blipFill></dgm:bg>"));
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ConvertToPdfWithEvidence().ToBytes());
        Assert.Single(pdf.GetPage(1).GetImages());
    }

    // Text that is taller than its frame in the diagram runs over it, on the sides that its anchor gives.
    [Theory]
    [InlineData("t", 0D)]
    [InlineData("ctr", 0.5D)]
    [InlineData("b", 1D)]
    public void StoredDiagramTextRunsOverAFrameThatIsTooSmall(string anchor, double share) {
        using WordDocument document = WordDocument.Create();
        WordSmartArt smartArt = AddStoredDiagram(document, document.AddParagraph("Before"));
        const string lines = "<a:t>Node0</a:t></a:r></a:p><a:p><a:r><a:rPr sz=\"1200\"/><a:t>Middle</a:t></a:r></a:p><a:p><a:r><a:rPr sz=\"1200\"/><a:t>Last</a:t>";
        smartArt.SetNodeText(0, "Node0 Middle Last");
        Assert.True(ReplaceInDiagram(document, "<a:t>Node0</a:t>", lines));
        Assert.True(ReplaceInDiagram(document, "<a:bodyPr/>", $"<a:bodyPr lIns=\"0\" tIns=\"0\" rIns=\"0\" bIns=\"0\" anchor=\"{anchor}\"/>"));
        // The frame is 10 points high and starts 40 points below the upper edge of the box.
        string extent = $"cx=\"{200 * 12700}\" cy=\"{100 * 12700}\"";
        Assert.True(ReplaceInDiagram(document, $"<dsp:txXfrm><a:off x=\"0\" y=\"0\"/><a:ext {extent}/>", $"<dsp:txXfrm><a:off x=\"0\" y=\"{40 * 12700}\"/><a:ext cx=\"{200 * 12700}\" cy=\"{10 * 12700}\"/>"));
        var conversion = document.ConvertToPdfWithEvidence();
        Assert.DoesNotContain(conversion.Warnings, warning => warning.Code.StartsWith("native-smart-art-", StringComparison.Ordinal));
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(conversion.ToBytes());
        var page = pdf.GetPage(1);
        double top = Assert.Single(page.Paths, path => path.IsFilled && path.FillColor?.ToRGBValues() == (1D, 0D, 0D)).GetBoundingRectangle()!.Value.Top;
        double[] baselines = new[] { "Node0", "Middle", "Last" }.Select(text => top - Assert.Single(page.GetWords(), word => word.Text == text).Letters[0].StartBaseLine.Y).ToArray();
        double height = (baselines[2] - baselines[0]) / 2D * 3D;
        Assert.True(height > 30D);
        // The first baseline lies about three quarters of its line below the top of the text.
        Assert.Equal(40D + (10D - height) * share + height / 4D, baselines[0], 3D);
        Assert.DoesNotContain(page.Operations, operation => operation is UglyToad.PdfPig.Graphics.Operations.PathConstruction.AppendRectangle { Height: > 9.9 and < 10.1 });
    }

    // Text of a diagram that is one drawing keeps lines that are far apart. Lines beyond the room of a drawing are reported.
    [Theory]
    [InlineData(300, 1, false)]
    [InlineData(300, 8, false)]
    [InlineData(1500, 8, true)]
    public void StoredDiagramDrawnAsOneObjectKeepsDistantLines(int spacing, int lines, bool cut) {
        using WordDocument document = WordDocument.Create();
        document.Sections[0].ColumnCount = 2;
        WordSmartArt smartArt = AddStoredDiagram(document, document.AddParagraph("Before"));
        string distance = $"<a:pPr><a:lnSpc><a:spcPts val=\"{spacing * 100}\"/></a:lnSpc></a:pPr>";
        string[] labels = Enumerable.Range(0, lines).Select(index => "L" + index).ToArray();
        smartArt.SetNodeText(0, string.Join(" ", labels));
        Assert.True(ReplaceInDiagram(document, "<a:p><a:r><a:rPr sz=\"1200\"/><a:t>Node0</a:t></a:r></a:p>",
            string.Concat(labels.Select(label => $"<a:p>{distance}<a:r><a:rPr sz=\"1200\"/><a:t>{label}</a:t></a:r></a:p>"))));

        var conversion = document.ConvertToPdfWithEvidence();

        Assert.Equal(cut, conversion.Warnings.Any(warning => warning.Code == "native-smart-art-persisted-layout"));
        string content = string.Concat(PdfReadDocument.Open(conversion.ToBytes()).Pages.SelectMany(page => page.GetTextSpans()).Select(span => span.Text));
        Assert.Contains("L0", content, StringComparison.Ordinal);
        Assert.Equal(!cut, content.Contains("L" + (lines - 1), StringComparison.Ordinal));
    }

    // A scaled or skewed shadow is reported for a diagram that is drawn from its stored drawing, also when a label was edited since.
    [Theory]
    [InlineData("", false, false)]
    [InlineData(" sx=\"50000\"", false, true)]
    [InlineData(" sx=\"50000\"", true, true)]
    public void StoredDiagramReportsAReshapedShadowItDraws(string attributes, bool edited, bool reported) {
        using WordDocument document = WordDocument.Create();
        WordSmartArt smartArt = AddStoredDiagram(document, document.AddParagraph("Before"));
        Assert.True(ReplaceInDiagram(document, "</dsp:spPr>", $"<a:effectLst><a:outerShdw dist=\"20000\" dir=\"5400000\"{attributes}><a:srgbClr val=\"000000\"/></a:outerShdw></a:effectLst></dsp:spPr>"));
        if (edited) smartArt.SetNodeText(0, "Other");
        var conversion = document.ConvertToPdfWithEvidence();
        Assert.Equal(edited, conversion.Warnings.Any(warning => warning.Code.StartsWith("native-smart-art-", StringComparison.Ordinal)));
        Assert.Equal(reported ? 1 : 0, conversion.Warnings.Count(warning => warning.Code == "content-approximated" && warning.Source == "shape shadows"));
    }

    // One shape can show several nodes, in the order in which the diagram connects them to it.
    [Theory]
    [InlineData("Node0", "Node1", false)]
    [InlineData("Node1", "Node0", true)]
    public void StoredDiagramShapeShowsItsNodesInTheirOrder(string first, string second, bool approximated) {
        using WordDocument document = WordDocument.Create();
        WordSmartArt smartArt = AddStoredDiagram(document, document.AddParagraph("Before"), more: "<a:p><a:r><a:rPr sz=\"1200\"/><a:t>Node1</a:t></a:r></a:p>");
        var part = Assert.Single(WordPackageXml.Parts(document, DiagramDataRelationshipType));
        System.Xml.Linq.XDocument data = WordPackageXml.XDocument(part);
        var connections = data.Descendants().Where(element => element.Name.LocalName == "cxn").ToList();
        // The nodes in their order, with the connection of each to the shape that shows it.
        var shown = connections.Where(connection => connection.Attribute("type") == null)
            .Select(node => connections.Single(connection => (string?)connection.Attribute("type") == "presOf" && (string?)connection.Attribute("srcId") == (string?)node.Attribute("destId"))).ToList();
        shown[1].SetAttributeValue("destId", (string?)shown[0].Attribute("destId"));
        shown[1].SetAttributeValue("destOrd", 1);
        shown[1].Remove();
        shown[0].AddBeforeSelf(shown[1]);
        WordPackageXml.Replace(part, Encoding.UTF8.GetBytes(data.ToString(System.Xml.Linq.SaveOptions.DisableFormatting)));
        smartArt.SetNodeText(0, first);
        smartArt.SetNodeText(1, second);
        var conversion = document.ConvertToPdfWithEvidence();
        Assert.Equal(approximated, conversion.Warnings.Any(warning => warning.Code.StartsWith("native-smart-art-", StringComparison.Ordinal)));
    }

    [Fact]
    public void DiagramLaidOutByItsDefinitionGivesEveryLabelItsOwnColor() {
        using WordDocument document = WordDocument.Create();
        WordSmartArt smartArt = AddStoredDiagram(document, document.AddParagraph("Before"));
        const string Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
        WordPackageXml.Replace(Assert.Single(WordPackageXml.Parts(document, Relationships + "diagramLayout")), Encoding.UTF8.GetBytes(
            $"<dgm:layoutDef xmlns:dgm=\"http://schemas.openxmlformats.org/drawingml/2006/diagram\" {DiagramNamespaces}><dgm:layoutNode name=\"root\"><dgm:alg type=\"lin\"/><dgm:shape/><dgm:presOf/><dgm:forEach axis=\"ch\" ptType=\"node\"><dgm:layoutNode name=\"item\" styleLbl=\"node1\">" +
            "<dgm:alg type=\"tx\"/><dgm:shape type=\"rect\"/><dgm:presOf axis=\"desOrSelf\" ptType=\"node\"/><dgm:constrLst><dgm:constr type=\"primFontSz\" val=\"10\"/></dgm:constrLst></dgm:layoutNode></dgm:forEach></dgm:layoutNode></dgm:layoutDef>"));
        WordPackageXml.Replace(Assert.Single(WordPackageXml.Parts(document, Relationships + "diagramColors")), Encoding.UTF8.GetBytes(
            $"<dgm:colorsDef xmlns:dgm=\"http://schemas.openxmlformats.org/drawingml/2006/diagram\" {DiagramNamespaces}><dgm:styleLbl name=\"node1\"><dgm:txFillClrLst meth=\"repeat\"><a:srgbClr val=\"FF0000\"/><a:srgbClr val=\"0000FF\"/></dgm:txFillClrLst></dgm:styleLbl></dgm:colorsDef>"));
        smartArt.SetNodeText(0, "One");
        smartArt.SetNodeText(1, "Two");

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToPdf().ToBytes());
        (double, double, double) ColorOf(string text) => pdf.GetPage(1).GetWords().Single(word => word.Text == text).Letters[0].Color.ToRGBValues();
        Assert.Equal((1D, 0D, 0D), ColorOf("One"));
        Assert.Equal((0D, 0D, 1D), ColorOf("Two"));
    }

    [Fact]
    public void PictureInADiagramStaysWhenItIsLaidOutByItsDefinition() {
        using var file = new MemoryStream();
        using (WordDocument created = WordDocument.Create()) {
            WordSmartArt smartArt = created.AddSmartArt(WordSmartArtType.CustomSmartArt1);
            for (int index = 0; index < smartArt.NodeCount; index++) smartArt.SetNodeText(index, "Node" + index);
            created.Save(file);
        }
        using (var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(file, true))
            DiagramPicture.AddToFirstBox(package.MainDocumentPart!.DiagramDataParts.Single());
        using WordDocument document = WordDocument.Load(new MemoryStream(file.ToArray()));

        var conversion = document.ConvertToPdfWithEvidence();

        Assert.DoesNotContain(conversion.Warnings, warning => warning.Code.StartsWith("native-smart-art-", StringComparison.Ordinal));
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(conversion.ToBytes());
        Assert.Single(pdf.GetPage(1).GetImages());
        Assert.Contains("Node4", pdf.GetPage(1).Text, StringComparison.Ordinal);
    }

    [Fact]
    public void EditedDiagramWithAnUnreadableLayoutKeepsItsStoredShapes() {
        using WordDocument document = WordDocument.Create();
        WordSmartArt smartArt = AddStoredDiagram(document, document.AddParagraph("Before"));
        var layout = Assert.Single(WordPackageXml.Parts(document, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramLayout"));
        WordPackageXml.Replace(layout, Encoding.UTF8.GetBytes("<dgm:layoutDef"));

        smartArt.SetNodeText(0, "Edited");

        var conversion = document.ConvertToPdfWithEvidence();
        Assert.Contains(conversion.Warnings, warning => warning.Code == "native-smart-art-persisted-layout");
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(conversion.ToBytes());
        Assert.Contains("Edited", pdf.GetPage(1).Text, StringComparison.Ordinal);
        Assert.Contains(pdf.GetPage(1).Paths, path => path.IsFilled && path.FillColor?.ToRGBValues() == (1D, 0D, 0D));
    }

    // The stored drawing can end its lines elsewhere than the node does. Any other space tells an edited label from the stored one.
    [Theory]
    [InlineData("Node0", "Node 0", null, true)]
    [InlineData("Node 0", "Node0", null, true)]
    [InlineData("Node 0", "Node  0", null, true)]
    [InlineData("Node 0", "Node 0", "<a:t>No</a:t></a:r><a:r><a:rPr sz=\"1200\"/><a:t>de 0</a:t>", false)]
    [InlineData("Node0", "Node 0", "<a:t>No</a:t></a:r><a:r><a:rPr sz=\"1200\"/><a:t>de0</a:t>", true)]
    [InlineData("Node 0", "Node 0", "<a:t>Node</a:t></a:r></a:p><a:p><a:r><a:rPr sz=\"1200\"/><a:t>0</a:t>", false)]
    [InlineData("Node 0", "Node 0", "<a:t>Node </a:t></a:r></a:p><a:p><a:r><a:rPr sz=\"1200\"/><a:t>0</a:t>", false)]
    public void StoredDiagramIsDrawnWhileItsLabelsKeepTheirSpaces(string stored, string label, string? runs, bool approximated) {
        using WordDocument document = WordDocument.Create();
        WordSmartArt smartArt = AddStoredDiagram(document, document.AddParagraph("Before"));
        var part = Assert.Single(WordPackageXml.Parts(document, DiagramDrawingRelationshipType));
        string drawing = WordPackageXml.XDocument(part).ToString(System.Xml.Linq.SaveOptions.DisableFormatting);
        WordPackageXml.Replace(part, Encoding.UTF8.GetBytes(drawing.Replace("<a:t>Node0</a:t>", runs ?? $"<a:t>{stored}</a:t>")));
        smartArt.SetNodeText(0, label);
        var conversion = document.ConvertToPdfWithEvidence();
        Assert.Equal(approximated, conversion.Warnings.Any(warning => warning.Code.StartsWith("native-smart-art-", StringComparison.Ordinal)));
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(conversion.ToBytes());
        if (approximated) Assert.Contains(label.Replace("  ", " "), string.Join(" ", pdf.GetPage(1).GetWords().Select(word => word.Text)) + pdf.GetPage(1).Text, StringComparison.Ordinal);
    }

    // Word gives a space between two differently formatted words a run of its own. It is part of the label and stays when another node is edited.
    [Fact]
    public void StoredDiagramLabelKeepsARunOfOneSpace() {
        const string runs = "<a:t>Two</a:t></a:r><a:r><a:t> </a:t></a:r><a:r><a:t>words</a:t>";
        using WordDocument document = WordDocument.Create();
        WordSmartArt smartArt = AddStoredDiagram(document, document.AddParagraph("Before"));
        foreach (string type in new[] { DiagramDrawingRelationshipType, DiagramDataRelationshipType }) {
            var part = Assert.Single(WordPackageXml.Parts(document, type));
            string xml = WordPackageXml.XDocument(part).ToString(System.Xml.Linq.SaveOptions.DisableFormatting);
            WordPackageXml.Replace(part, Encoding.UTF8.GetBytes(System.Text.RegularExpressions.Regex.Replace(xml, "<a:t[^>]*>Node0</a:t>", runs)));
        }
        smartArt.SetNodeText(1, string.Empty);
        Assert.Equal("Two words", smartArt.GetNodeText(0));
        var conversion = document.ConvertToPdfWithEvidence();
        Assert.DoesNotContain(conversion.Warnings, warning => warning.Code.StartsWith("native-smart-art-", StringComparison.Ordinal));
    }

    // A diagram does without a color set. One that cannot be read leaves the colors of the text unknown, and the diagram its approximate layout.
    [Theory]
    [InlineData(null, false)]
    [InlineData("<dgm:colorsDef", true)]
    [InlineData("", true)]
    public void StoredDiagramColorsAreOptional(string? colors, bool approximated) {
        using WordDocument document = WordDocument.Create();
        AddStoredDiagram(document, document.AddParagraph("Before"));
        var part = Assert.Single(WordPackageXml.Parts(document, DiagramColorsRelationshipType));
        if (colors == null) WordPackageXml.DeletePart(document, part);
        else WordPackageXml.Replace(part, Encoding.UTF8.GetBytes(colors));
        var conversion = document.ConvertToPdfWithEvidence();
        Assert.Equal(approximated, conversion.Warnings.Any(warning => warning.Code.StartsWith("native-smart-art-", StringComparison.Ordinal)));
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(conversion.ToBytes());
        Assert.Contains("Node0", pdf.GetPage(1).Text, StringComparison.Ordinal);
    }

    // A diagram whose paragraph also holds a text box is drawn from its stored drawing, once.
    [Theory]
    [InlineData(WordTextWrapping.InFrontOfText)]
    [InlineData(WordTextWrapping.InLineWithText)]
    public void StoredDiagramBesideATextBoxIsDrawnOnce(WordTextWrapping wrapping) {
        using WordDocument document = WordDocument.Create();
        AddStoredDiagram(document, document.AddParagraph("Before"));
        document.Paragraphs.Last(paragraph => paragraph.IsSmartArt).AddTextBox("Boxed", new WordTextBoxOptions { Wrapping = wrapping });
        var conversion = document.ConvertToPdfWithEvidence();
        Assert.DoesNotContain(conversion.Warnings, warning => warning.Code.StartsWith("native-smart-art-", StringComparison.Ordinal));
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(conversion.ToBytes());
        var page = pdf.GetPage(1);
        Assert.Single(page.Paths, path => path.IsFilled && path.FillColor?.ToRGBValues() == (1D, 0D, 0D));
        Assert.Single(page.GetWords(), word => word.Text == "Node0");
        Assert.Single(page.GetWords(), word => word.Text == "Boxed");
    }

    // A floating diagram whose place is not known here stands where its paragraph is instead of disappearing.
    [Fact]
    public void FloatingDiagramWithoutAKnownPlaceIsDrawn() {
        using WordDocument document = WordDocument.Create();
        WordSmartArt smartArt = AddStoredDiagram(document, document.AddParagraph("Before"));
        WordNodeXml.Edit<DocumentFormat.OpenXml.Wordprocessing.Drawing>(document, smartArt.DrawingNode, drawing => {
            DW.Inline inline = drawing.Inline!;
            var anchor = new DW.Anchor(new DW.SimplePosition { X = 0L, Y = 0L },
                new DW.HorizontalPosition(new DW.PositionOffset("0")) { RelativeFrom = DW.HorizontalRelativePositionValues.Character },
                new DW.VerticalPosition(new DW.PositionOffset("0")) { RelativeFrom = DW.VerticalRelativePositionValues.Paragraph },
                inline.Extent!.CloneNode(true), new DW.EffectExtent { LeftEdge = 0L, TopEdge = 0L, RightEdge = 0L, BottomEdge = 0L }, new DW.WrapTopBottom(),
                inline.DocProperties!.CloneNode(true), inline.GetFirstChild<DW.NonVisualGraphicFrameDrawingProperties>()?.CloneNode(true) ?? new DW.NonVisualGraphicFrameDrawingProperties(),
                inline.Graphic!.CloneNode(true)) {
                DistanceFromTop = 0U, DistanceFromBottom = 0U, DistanceFromLeft = 0U, DistanceFromRight = 0U, SimplePos = false,
                RelativeHeight = 1U, BehindDoc = false, Locked = false, LayoutInCell = true, AllowOverlap = true
            };
            inline.Remove();
            drawing.Append(anchor);
        });
        var conversion = document.ConvertToPdfWithEvidence();
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(conversion.ToBytes());
        Assert.Single(pdf.GetPage(1).Paths, path => path.IsFilled && path.FillColor?.ToRGBValues() == (1D, 0D, 0D));
        Assert.Contains("Node0", pdf.GetPage(1).Text, StringComparison.Ordinal);
    }

    // Each script of a label takes its own font of the text, or that of the theme fonts that the style of the shape names, although no other text uses it.
    [Theory]
    [InlineData("<a:latin typeface=\"Georgia\"/><a:ea typeface=\"SimSun\"/><a:cs typeface=\"Tahoma\"/>", "minor", "Georgia", "SimSun", "Tahoma")]
    [InlineData("<a:latin typeface=\"Georgia\"/>", "minor", "Georgia", "Malgun Gothic", "Courier New")]
    [InlineData("<a:ea typeface=\"+mn-ea\"/><a:cs typeface=\"+mn-cs\"/>", "major", "Verdana", "Malgun Gothic", "Courier New")]
    public void StoredDiagramTextUsesTheFontOfEachScript(string fonts, string theme, string latin, string eastAsian, string complexScript) {
        if (new[] { latin, eastAsian, complexScript }.Any(name => !PdfEmbeddedFontFamily.TryFromSystem(name, out _))) return;
        const string label = "Latin \u6F22\u5B57 \u0639\u0631\u0628\u064A";
        using WordDocument document = WordDocument.Create();
        AddStoredDiagram(document, document.AddParagraph("Before"));
        foreach (string type in new[] { DiagramDrawingRelationshipType, DiagramDataRelationshipType }) {
            var part = Assert.Single(WordPackageXml.Parts(document, type));
            string xml = WordPackageXml.XDocument(part).ToString(System.Xml.Linq.SaveOptions.DisableFormatting).Replace("Node0", label)
                .Replace("<a:rPr sz=\"1200\" />", $"<a:rPr sz=\"1200\">{fonts}</a:rPr>")
                .Replace("<dsp:txBody>", $"<dsp:style><a:lnRef idx=\"0\"/><a:fillRef idx=\"0\"/><a:effectRef idx=\"0\"/><a:fontRef idx=\"{theme}\"/></dsp:style><dsp:txBody>");
            WordPackageXml.Replace(part, Encoding.UTF8.GetBytes(xml));
        }
        var themePart = Assert.Single(WordPackageXml.Parts(document, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"));
        System.Xml.Linq.XDocument themeXml = WordPackageXml.XDocument(themePart);
        System.Xml.Linq.XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        foreach (var (collection, faces) in new[] { ("majorFont", new[] { "Verdana", "SimSun", "Tahoma" }), ("minorFont", new[] { "Calibri", "Malgun Gothic", "Courier New" }) }) {
            var element = Assert.Single(themeXml.Descendants(a + collection));
            foreach (var (name, face) in new[] { "latin", "ea", "cs" }.Zip(faces, (name, face) => (name, face))) element.Element(a + name)!.SetAttributeValue("typeface", face);
        }
        WordPackageXml.Replace(themePart, Encoding.UTF8.GetBytes(themeXml.ToString(System.Xml.Linq.SaveOptions.DisableFormatting)));
        var conversion = document.ConvertToPdfWithEvidence();
        Assert.DoesNotContain(conversion.Warnings, warning => warning.Code.StartsWith("native-smart-art-", StringComparison.Ordinal));
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(conversion.ToBytes());
        string Font(char value) => pdf.GetPage(1).Letters.First(letter => letter.Value.Contains(value)).FontName!.Split('+').Last().Split('-')[0];
        Assert.Equal(latin.Replace(" ", ""), Font('L'));
        Assert.Equal(eastAsian.Replace(" ", ""), Font('\u6F22'));
        Assert.Equal(complexScript.Replace(" ", ""), Font('\u0639'));
    }

    // A bullet of a symbol font shows that font's character. When the characters of the font are not known, the diagram keeps its approximate layout.
    [Theory]
    [InlineData("Wingdings", "\u25AA")]
    [InlineData("Wingdings 2", "\U0001F794")]
    [InlineData("Wingdings 3", null)]
    public void StoredDiagramBulletShowsTheCharacterOfItsSymbolFont(string font, string? expected) {
        using WordDocument document = WordDocument.Create();
        AddStoredDiagram(document, document.AddParagraph("Before"),
            $"<a:pPr marL=\"152400\" indent=\"-152400\"><a:buFont typeface=\"{font}\"/><a:buChar char=\"\u00A7\"/></a:pPr>");
        var conversion = document.ConvertToPdfWithEvidence();
        Assert.Equal(expected == null, conversion.Warnings.Any(warning => warning.Code.StartsWith("native-smart-art-", StringComparison.Ordinal)));
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(conversion.ToBytes());
        string text = pdf.GetPage(1).Text;
        Assert.DoesNotContain("\u00A7", text, StringComparison.Ordinal);
        if (expected != null) Assert.Contains(expected, text, StringComparison.Ordinal);
    }

    [Fact]
    public void SmartArtUsesNativePageFlowAndConservesFollowingText() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph(string.Join(" ", Enumerable.Repeat("Text before diagram.", 170)));
        WordSmartArt smartArt = document.AddSmartArt(WordSmartArtType.BasicProcess);
        while (smartArt.NodeCount < 3) smartArt.AddNode("Node");
        string[] labels = SetNodeLabels(smartArt);
        document.AddParagraph("AFTER_DIAGRAM");
        var conversion = document.ConvertToPdfWithEvidence();
        var read = PdfDocument.Load(new System.IO.MemoryStream(conversion.ToBytes()));
        Assert.True(read.Pages.Count > 1);
        int[] diagramPages = read.Pages.Select((page, index) => new { index,
            Text = string.Concat(page.GetTextSpans().Select(span => span.Text)) })
            .Where(page => labels.Any(label => page.Text.Contains(label, StringComparison.Ordinal)))
            .Select(page => page.index).ToArray();
        int diagramPage = Assert.Single(diagramPages);
        string diagramText = string.Concat(read.Pages[diagramPage].GetTextSpans().Select(span => span.Text));
        Assert.All(labels, label => Assert.Contains(label, diagramText, StringComparison.Ordinal));
        Assert.Contains("AFTER_DIAGRAM", string.Concat(read.Pages.Skip(diagramPage)
            .SelectMany(page => page.GetTextSpans()).Select(span => span.Text)), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(false, WordSmartArtType.BasicProcess)]
    [InlineData(true, WordSmartArtType.BasicProcess)]
    [InlineData(false, WordSmartArtType.CustomSmartArt1)]
    [InlineData(true, WordSmartArtType.CustomSmartArt1)]
    [InlineData(false, WordSmartArtType.CustomSmartArt2)]
    [InlineData(true, WordSmartArtType.CustomSmartArt2)]
    public void HeaderAndFooterSmartArtEnterSharedRunningContent(bool footer, object typeValue) {
        var type = (WordSmartArtType)typeValue;
        using WordDocument document = WordDocument.Create();
        WordHeaderFooter story = footer ? document.PageSetup.Footer : document.PageSetup.Header;
        WordSmartArt smartArt = story.AddParagraph().AddSmartArt(type);
        if (type == WordSmartArtType.BasicProcess)
            while (smartArt.NodeCount < 3) smartArt.AddNode("Node");
        string[] labels = SetNodeLabels(smartArt);
        WordNodeXml.Edit<DocumentFormat.OpenXml.Wordprocessing.Drawing>(document, smartArt.DrawingNode, drawing => {
            DW.Extent extent = drawing.Inline!.Extent!;
            extent.Cx = 2_743_200L;
            extent.Cy = 914_400L;
        });
        document.AddParagraph("Body page one");
        document.AddPageBreak();
        document.AddParagraph("Body page two");
        using WordDocument reopened = WordDocument.Load(new System.IO.MemoryStream(document.ToBytes()));
        var conversion = reopened.ConvertToPdfWithEvidence();
        Assert.DoesNotContain(conversion.Warnings, warning => warning.Code == "native-header-footer-smart-art-unsupported");
        // The new labels are laid out by the definition of the diagram.
        Assert.DoesNotContain(conversion.Warnings, warning => warning.Code.StartsWith("native-smart-art", StringComparison.Ordinal));
        var read = PdfReadDocument.Open(conversion.ToBytes());
        Assert.Equal(2, read.Pages.Count);
        Assert.All(read.Pages, page => {
            string text = string.Concat(page.GetTextSpans(includeArtifactText: true).Select(span => span.Text));
            Assert.All(labels, label => Assert.Contains(label, text, StringComparison.Ordinal));
        });
        Assert.All(reopened.CreateVisualSnapshots(), page => {
            string text = string.Concat(page.TextSpans.Select(span => span.Text));
            Assert.All(labels, label => Assert.Contains(label, text, StringComparison.Ordinal));
        });
        foreach (OfficeImageExportFormat format in new[] { OfficeImageExportFormat.Png, OfficeImageExportFormat.Svg }) {
            var expected = conversion.ToImages(new PdfImageExportOptions { Format = format, Scale = .5D });
            var actual = reopened.ToImages(new WordImageExportOptions { Format = format, Scale = .5D });
            Assert.Equal(expected.Count, actual.Count);
            for (int index = 0; index < expected.Count; index++) Assert.Equal(expected[index].Bytes, actual[index].Bytes);
        }
    }

    private static string[] SetNodeLabels(WordSmartArt smartArt) {
        string[] labels = Enumerable.Range(0, smartArt.NodeCount).Select(index => "Node" + index).ToArray();
        smartArt.ReplaceTexts(labels);
        return labels;
    }

    private static void AssertSharedSvgPages(WordDocument document, PdfDocumentConversionResult conversion,
        string[] labels, string? warningCode = null) {
        var expected = conversion.ToImages(new PdfImageExportOptions { Format = OfficeImageExportFormat.Svg, Scale = .5D });
        var actual = document.ToImages(new WordImageExportOptions { Format = OfficeImageExportFormat.Svg, Scale = .5D });
        Assert.Equal(expected.Count, actual.Count);
        for (int index = 0; index < expected.Count; index++) Assert.Equal(expected[index].Bytes, actual[index].Bytes);
        // SVG may paint glyph outlines or split runs at spaces. Its bytes must
        // match the PDF route; text recall comes from the actual page spans.
        string text = string.Concat(document.CreateVisualSnapshots().SelectMany(page => page.TextSpans).Select(span => span.Text));
        Assert.All(labels, label => Assert.Contains(label, text, StringComparison.Ordinal));
        if (warningCode != null) Assert.Contains(actual.SelectMany(image => image.Diagnostics), diagnostic => diagnostic.Code == warningCode &&
            diagnostic.LossKind == OfficeConversionLossKind.Approximation);
    }
}
