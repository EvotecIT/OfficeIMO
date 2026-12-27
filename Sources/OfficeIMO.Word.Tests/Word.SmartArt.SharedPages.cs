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
    [InlineData(WordSmartArtType.CustomSmartArt1, "persisted")]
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
        } else {
            Assert.True(nodes[labels[0]].X < nodes[labels[1]].X);
            Assert.True(nodes[labels[3]].Y > nodes[labels[0]].Y);
        }

        var conversion = document.ConvertToPdfWithEvidence();
        string warningCode = projection == "persisted" ? "native-smart-art-persisted-layout" : "native-smart-art-layout-approximated";
        Assert.Contains(conversion.Warnings, warning => warning.Code == warningCode &&
            warning.LossKind == OfficeConversionLossKind.Approximation);
        Assert.DoesNotContain(conversion.Warnings, warning => warning.Code == "native-body-smart-art-unsupported");
        AssertSharedSvgPages(document, conversion, labels.Concat(new[] { "Before diagram", "After diagram" }).ToArray(), warningCode);
    }

    [Fact]
    public void MappedSmartArtFallbackIsAllowedByStrictOmissionPolicy() {
        using WordDocument document = WordDocument.Create();
        WordSmartArt smartArt = document.AddSmartArt(WordSmartArtType.BasicProcess);
        while (smartArt.NodeCount < 3) smartArt.AddNode("Node");
        string[] labels = SetNodeLabels(smartArt);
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
        string modelId = smartArt.GetPersistedLayoutShapes().First(shape => shape.Text == labels[0]).ModelId;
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
        foreach (var shape in smartArt.GetPersistedLayoutShapes().Where(shape => shape.Text.Length > 0)) models[shape.Text] = shape.ModelId;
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

    /// <summary>Adds a diagram of 200 by 100 points whose stored drawing is one red box around the only text.</summary>
    private static WordSmartArt AddStoredDiagram(WordDocument document, WordParagraph paragraph, string paragraphProperties = "", string more = "") {
        WordSmartArt smartArt = paragraph.AddSmartArt(WordSmartArtType.CustomSmartArt1);
        for (int index = 0; index < smartArt.NodeCount; index++) smartArt.SetNodeText(index, index == 0 ? "Node0" : string.Empty);
        WordNodeXml.Edit<DocumentFormat.OpenXml.Wordprocessing.Drawing>(document, smartArt.DrawingNode, drawing => {
            drawing.Inline!.Extent!.Cx = 200L * 12700L;
            drawing.Inline.Extent.Cy = 100L * 12700L;
        });
        string model = smartArt.GetPersistedLayoutShapes().Single(shape => shape.Text == "Node0").ModelId;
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
        if (approximated) Assert.Contains(label, string.Join(" ", pdf.GetPage(1).GetWords().Select(word => word.Text)) + pdf.GetPage(1).Text, StringComparison.Ordinal);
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

    // A floating diagram in a column has no place of its own here, so it keeps its approximate layout instead of disappearing.
    [Fact]
    public void FloatingDiagramWithoutAKnownPlaceKeepsItsText() {
        using WordDocument document = WordDocument.Create();
        document.Sections[0].ColumnCount = 2;
        WordSmartArt smartArt = AddStoredDiagram(document, document.AddParagraph("Before"));
        WordNodeXml.Edit<DocumentFormat.OpenXml.Wordprocessing.Drawing>(document, smartArt.DrawingNode, drawing => {
            DW.Inline inline = drawing.Inline!;
            var anchor = new DW.Anchor(new DW.SimplePosition { X = 0L, Y = 0L },
                new DW.HorizontalPosition(new DW.PositionOffset("0")) { RelativeFrom = DW.HorizontalRelativePositionValues.Column },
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
        Assert.Contains(conversion.Warnings, warning => warning.Code.StartsWith("native-smart-art-", StringComparison.Ordinal));
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(conversion.ToBytes());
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
    [InlineData("Wingdings 2", null)]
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
    [InlineData(false, WordSmartArtType.BasicProcess, "native-smart-art-layout-approximated")]
    [InlineData(true, WordSmartArtType.BasicProcess, "native-smart-art-layout-approximated")]
    [InlineData(false, WordSmartArtType.CustomSmartArt1, "native-smart-art-persisted-layout")]
    [InlineData(true, WordSmartArtType.CustomSmartArt1, "native-smart-art-persisted-layout")]
    [InlineData(false, WordSmartArtType.CustomSmartArt2, "native-smart-art-persisted-layout")]
    [InlineData(true, WordSmartArtType.CustomSmartArt2, "native-smart-art-persisted-layout")]
    public void HeaderAndFooterSmartArtEnterSharedRunningContent(bool footer, object typeValue, string warningCode) {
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
        Assert.Contains(conversion.Warnings, warning => warning.Code == warningCode);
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
        string[] labels, string warningCode) {
        var expected = conversion.ToImages(new PdfImageExportOptions { Format = OfficeImageExportFormat.Svg, Scale = .5D });
        var actual = document.ToImages(new WordImageExportOptions { Format = OfficeImageExportFormat.Svg, Scale = .5D });
        Assert.Equal(expected.Count, actual.Count);
        for (int index = 0; index < expected.Count; index++) Assert.Equal(expected[index].Bytes, actual[index].Bytes);
        // SVG may paint glyph outlines or split runs at spaces. Its bytes must
        // match the PDF route; text recall comes from the actual page spans.
        string text = string.Concat(document.CreateVisualSnapshots().SelectMany(page => page.TextSpans).Select(span => span.Text));
        Assert.All(labels, label => Assert.Contains(label, text, StringComparison.Ordinal));
        Assert.Contains(actual.SelectMany(image => image.Diagnostics), diagnostic => diagnostic.Code == warningCode &&
            diagnostic.LossKind == OfficeConversionLossKind.Approximation);
    }
}
