using System.Xml.Linq;
using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class DrawingTests {
    private const string DiagramNamespaces = "xmlns:dgm=\"http://schemas.openxmlformats.org/drawingml/2006/diagram\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"";
    private const string ItemNode = "<dgm:layoutNode name=\"item\" styleLbl=\"node1\"><dgm:alg type=\"tx\"/><dgm:shape type=\"rect\"/><dgm:presOf axis=\"desOrSelf\" ptType=\"node\"/>"
        + "<dgm:ruleLst><dgm:rule type=\"primFontSz\" val=\"5\" fact=\"NaN\" max=\"NaN\"/></dgm:ruleLst></dgm:layoutNode>";
    private const string SpaceNode = "<dgm:forEach axis=\"followSib\" ptType=\"sibTrans\" cnt=\"1\"><dgm:layoutNode name=\"space\"><dgm:alg type=\"sp\"/><dgm:shape/><dgm:presOf/></dgm:layoutNode></dgm:forEach>";

    // The places follow from the constraints: three widths and two gaps of half a width fill 300 points, and so on.
    [Theory]
    [InlineData("lin", "", 300D, 100D, "<dgm:constr type=\"w\" for=\"ch\" forName=\"item\" refType=\"w\"/><dgm:constr type=\"h\" for=\"ch\" forName=\"item\" refType=\"h\" fact=\"0.4\"/><dgm:constr type=\"w\" for=\"ch\" forName=\"space\" refType=\"w\" refFor=\"ch\" refForName=\"item\" fact=\"0.5\"/>",
        "0,30,75,40 112.5,30,75,40 225,30,75,40")]
    [InlineData("lin", "<dgm:param type=\"linDir\" val=\"fromR\"/>", 300D, 100D, "<dgm:constr type=\"w\" for=\"ch\" forName=\"item\" refType=\"w\"/><dgm:constr type=\"h\" for=\"ch\" forName=\"item\" refType=\"h\" fact=\"0.4\"/><dgm:constr type=\"w\" for=\"ch\" forName=\"space\" refType=\"w\" refFor=\"ch\" refForName=\"item\" fact=\"0.5\"/>",
        "225,30,75,40 112.5,30,75,40 0,30,75,40")]
    [InlineData("snake", "<dgm:param type=\"grDir\" val=\"tL\"/><dgm:param type=\"flowDir\" val=\"row\"/><dgm:param type=\"off\" val=\"ctr\"/>", 200D, 100D, "<dgm:constr type=\"w\" for=\"ch\" forName=\"item\" refType=\"w\"/><dgm:constr type=\"h\" for=\"ch\" forName=\"item\" refType=\"w\" refFor=\"ch\" refForName=\"item\" fact=\"0.5\"/><dgm:constr type=\"w\" for=\"ch\" forName=\"space\"/><dgm:constr type=\"sp\"/>",
        "0,0,100,50 100,0,100,50 50,50,100,50")]
    [InlineData("composite", "", 200D, 100D, "<dgm:constr type=\"w\" for=\"ch\" forName=\"item\" refType=\"w\" fact=\"0.5\"/><dgm:constr type=\"h\" for=\"ch\" forName=\"item\" refType=\"h\" fact=\"0.5\"/><dgm:constr type=\"l\" for=\"ch\" forName=\"item\" refType=\"w\" fact=\"0.5\"/><dgm:constr type=\"t\" for=\"ch\" forName=\"item\" refType=\"h\" fact=\"0.5\"/>",
        "100,50,100,50 100,50,100,50 100,50,100,50")]
    public void DiagramLayout_PlacesShapesByTheConstraintsOfTheDefinition(string algorithm, string parameters, double width, double height, string constraints, string expected) {
        IReadOnlyList<OfficeDiagramLayoutShape> shapes = LayOut(Definition(algorithm, parameters, constraints, ItemNode + SpaceNode), new[] { "One", "Two", "Six" }, width, height);

        Assert.Equal(expected, string.Join(" ", shapes.Select(shape => FormattableString.Invariant($"{Math.Round(shape.X, 1) + 0D},{Math.Round(shape.Y, 1)},{Math.Round(shape.Width, 1)},{Math.Round(shape.Height, 1)}"))));
    }

    // Groups twice as wide as high are 200 by 100 points with gaps of 40, and half of that fits the frame.
    [Fact]
    public void DiagramLayout_KeepsTheProportionsOfGroupsWhenALineGetsSmaller() {
        XElement definition = Definition("lin", "<dgm:param type=\"linDir\" val=\"fromT\"/>",
            "<dgm:constr type=\"w\" for=\"ch\" forName=\"group\" refType=\"w\"/><dgm:constr type=\"h\" for=\"ch\" forName=\"group\" refType=\"h\"/><dgm:constr type=\"h\" for=\"ch\" forName=\"space\" refType=\"w\" refFor=\"ch\" refForName=\"group\" fact=\"0.2\"/>",
            "<dgm:layoutNode name=\"group\"><dgm:alg type=\"composite\"><dgm:param type=\"ar\" val=\"2\"/></dgm:alg><dgm:shape/><dgm:presOf/>" + ItemNode + "</dgm:layoutNode>" + SpaceNode);

        IReadOnlyList<OfficeDiagramLayoutShape> shapes = LayOut(definition, new[] { "One", "Two", "Six" }, 200D, 190D);

        Assert.Equal("50,0,100,50 50,70,100,50 50,140,100,50", string.Join(" ", shapes.Select(shape => FormattableString.Invariant($"{Math.Round(shape.X, 1)},{Math.Round(shape.Y, 1) + 0D},{Math.Round(shape.Width, 1)},{Math.Round(shape.Height, 1)}"))));
    }

    // "A" has two items below it and "B" none, so "B" moves in above the second one. The last three have all others below "A", by turns on both sides of a line.
    [Theory]
    [InlineData("tCtrCh", "fromL", "t", 2, 280D, 200D, "A 60,25 A1 0,125 A2 120,125 B 180,25")]
    [InlineData("tL", "fromT", "l", 2, 220D, 220D, "A 0,0 A1 25,100 A2 25,170 B 120,0")]
    [InlineData("tCtrCh", "fromL", "l", 3, 220D, 230D, "A 60,0 A1 0,100 A2 120,100 B 0,180")]
    [InlineData("tCtrCh", "fromR", "l", 3, 220D, 230D, "A 60,0 A1 120,100 A2 0,100 B 120,180")]
    [InlineData("lCtrCh", "fromT", "l", 3, 380D, 120D, "A 0,35 A1 150,0 A2 150,70 B 280,0")]
    public void DiagramLayout_PutsTheItemsOfAHierarchyAsCloseAsTheirBranchesAllow(string align, string direction, string childAlign, int below, double width, double height, string expected) {
        static string Distances(string scope) => $"<dgm:constr type=\"sibSp\" {scope} refType=\"w\" refFor=\"des\" refForName=\"box\" fact=\"0.2\"/><dgm:constr type=\"secSibSp\" {scope} refType=\"w\" refFor=\"des\" refForName=\"box\" fact=\"0.3\"/>";
        string sides = below == 3 ? "<dgm:param type=\"secLinDir\" val=\"" + (direction == "fromT" ? "fromL" : "fromT") + "\"/>" : string.Empty;
        XElement definition = XElement.Parse($"<dgm:layoutDef {DiagramNamespaces}><dgm:layoutNode name=\"root\"><dgm:alg type=\"hierChild\"/><dgm:shape/><dgm:presOf/><dgm:constrLst>"
            + "<dgm:constr type=\"w\" for=\"des\" forName=\"box\" refType=\"w\"/><dgm:constr type=\"h\" for=\"des\" forName=\"box\" refType=\"w\" refFor=\"des\" refForName=\"box\" fact=\"0.5\"/>" + Distances("") + Distances("for=\"des\" forName=\"below\"")
            + "<dgm:constr type=\"sp\" for=\"des\" forName=\"branch\" refType=\"w\" refFor=\"des\" refForName=\"box\" fact=\"0.5\"/></dgm:constrLst>"
            + $"<dgm:forEach name=\"again\" axis=\"ch\" ptType=\"node\"><dgm:layoutNode name=\"branch\"><dgm:alg type=\"hierRoot\"><dgm:param type=\"hierAlign\" val=\"{align}\"/></dgm:alg><dgm:shape/><dgm:presOf/><dgm:constrLst><dgm:constr type=\"alignOff\" val=\"0.25\"/></dgm:constrLst>"
            + "<dgm:layoutNode name=\"box\"><dgm:alg type=\"tx\"/><dgm:shape type=\"rect\"/><dgm:presOf axis=\"self\"/></dgm:layoutNode>"
            + $"<dgm:layoutNode name=\"below\"><dgm:alg type=\"hierChild\"><dgm:param type=\"linDir\" val=\"{direction}\"/><dgm:param type=\"chAlign\" val=\"{childAlign}\"/>{sides}</dgm:alg><dgm:shape/><dgm:presOf/><dgm:forEach ref=\"again\"/></dgm:layoutNode></dgm:layoutNode></dgm:forEach></dgm:layoutNode></dgm:layoutDef>");
        XElement data = DiagramData(new[] { "A", "A1", "A2", "B" });
        foreach (XElement connection in data.Descendants(XName.Get("cxn", "http://schemas.openxmlformats.org/drawingml/2006/diagram")).Skip(1).Take(below)) connection.SetAttributeValue("srcId", "1");

        Assert.True(OfficeDiagramLayoutEngine.TryLayout(data, definition, width, height, "Arial", out IReadOnlyList<OfficeDiagramLayoutShape> shapes, out string? reason), reason);
        Assert.Equal(expected, string.Join(" ", shapes.Select(shape => FormattableString.Invariant($"{shape.Paragraphs[0].Text} {Math.Round(shape.X, 1) + 0D},{Math.Round(shape.Y, 1) + 0D}"))));
        Assert.All(shapes, shape => Assert.Equal((100D, 50D), (Math.Round(shape.Width, 1), Math.Round(shape.Height, 1))));
    }

    // The assistants stand by turns on both sides below the first shape, and the other items below them.
    [Theory]
    [InlineData("1", "Lead 60,0 One 0,100 Two 0,200 Six 120,200")]
    [InlineData("1,2", "Lead 60,0 One 0,100 Two 120,100 Six 60,200")]
    [InlineData("1,2,3", "Lead 60,0 One 0,100 Two 120,100 Six 0,180")]
    public void DiagramLayout_PutsAssistantsBetweenAShapeAndItsOtherItems(string assistants, string expected) {
        static string Distance(string type, string scope, string share) => $"<dgm:constr type=\"{type}\" {scope} refType=\"w\" refFor=\"des\" refForName=\"box\" fact=\"{share}\"/>";
        static string Items(string name, string kind, string parameters) => $"<dgm:layoutNode name=\"{name}\"><dgm:alg type=\"hierChild\">{parameters}</dgm:alg><dgm:shape/><dgm:presOf/><dgm:forEach axis=\"ch\" ptType=\"{kind}\">"
            + "<dgm:layoutNode name=\"lower\"><dgm:alg type=\"hierRoot\"/><dgm:shape/><dgm:presOf/><dgm:layoutNode name=\"box\"><dgm:alg type=\"tx\"/><dgm:shape type=\"rect\"/><dgm:presOf axis=\"self\"/></dgm:layoutNode></dgm:layoutNode></dgm:forEach></dgm:layoutNode>";
        XElement definition = XElement.Parse($"<dgm:layoutDef {DiagramNamespaces}><dgm:layoutNode name=\"root\"><dgm:alg type=\"hierChild\"/><dgm:shape/><dgm:presOf/><dgm:constrLst>"
            + "<dgm:constr type=\"w\" for=\"des\" forName=\"box\" refType=\"w\"/><dgm:constr type=\"h\" for=\"des\" forName=\"box\" refType=\"w\" refFor=\"des\" refForName=\"box\" fact=\"0.5\"/>"
            + Distance("sibSp", "for=\"des\" forName=\"items\"", "0.2") + Distance("sibSp", "for=\"des\" forName=\"assistants\"", "0.2") + Distance("secSibSp", "for=\"des\" forName=\"assistants\"", "0.3") + Distance("sp", "for=\"des\" forName=\"branch\"", "0.5")
            + "</dgm:constrLst><dgm:forEach axis=\"ch\" ptType=\"node\"><dgm:layoutNode name=\"branch\"><dgm:alg type=\"hierRoot\"/><dgm:shape/><dgm:presOf/><dgm:layoutNode name=\"box\"><dgm:alg type=\"tx\"/><dgm:shape type=\"rect\"/><dgm:presOf axis=\"self\"/></dgm:layoutNode>"
            + Items("items", "nonAsst", string.Empty) + Items("assistants", "asst", "<dgm:param type=\"chAlign\" val=\"l\"/><dgm:param type=\"secLinDir\" val=\"fromT\"/><dgm:param type=\"secChAlign\" val=\"t\"/>") + "</dgm:layoutNode></dgm:forEach></dgm:layoutNode></dgm:layoutDef>");
        XElement data = DiagramData(new[] { "Lead", "One", "Two", "Six" });
        XNamespace dgm = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
        foreach (XElement connection in data.Descendants(dgm + "cxn").Skip(1)) connection.SetAttributeValue("srcId", "1");
        foreach (string index in assistants.Split(',')) data.Descendants(dgm + "pt").ElementAt(int.Parse(index, System.Globalization.CultureInfo.InvariantCulture) + 1).SetAttributeValue("type", "asst");
        double height = assistants.Length == 5 ? 230D : 250D;

        Assert.True(OfficeDiagramLayoutEngine.TryLayout(data, definition, 220D, height, "Arial", out IReadOnlyList<OfficeDiagramLayoutShape> shapes, out string? reason), reason);
        Assert.Equal(expected, string.Join(" ", shapes.Select(shape => FormattableString.Invariant($"{shape.Paragraphs[0].Text} {Math.Round(shape.X, 1) + 0D},{Math.Round(shape.Y, 1) + 0D}")).OrderBy(text => Array.IndexOf(new[] { "Lead", "One", "Two", "Six" }, text.Split(' ')[0]))));
    }

    // Half the width is the pyramid. The text beside a level starts where the slope of that level does.
    [Fact]
    public void DiagramLayout_StacksTheLevelsOfAPyramidBesideTheirTexts() {
        string item = "<dgm:layoutNode name=\"item\"><dgm:alg type=\"composite\"/><dgm:shape/><dgm:presOf/><dgm:layoutNode name=\"level\"><dgm:alg type=\"tx\"/><dgm:shape type=\"trapezoid\"/><dgm:presOf axis=\"self\"/></dgm:layoutNode>"
            + "<dgm:layoutNode name=\"text\"><dgm:alg type=\"tx\"/><dgm:shape type=\"nonIsoscelesTrapezoid\"/><dgm:presOf axis=\"self\"/></dgm:layoutNode></dgm:layoutNode>";
        IReadOnlyList<OfficeDiagramLayoutShape> shapes = LayOut(Definition("pyra", "<dgm:param type=\"linDir\" val=\"fromB\"/><dgm:param type=\"pyraLvlNode\" val=\"level\"/><dgm:param type=\"pyraAcctTxNode\" val=\"text\"/>",
            "<dgm:constr type=\"pyraAcctRatio\" val=\"0.5\"/>", item), new[] { "One", "Two" }, 200D, 100D);

        Assert.Equal("25,0,50,50,0 50,0,150,50,180 0,50,100,50,0 75,50,125,50,180",
            string.Join(" ", shapes.Select(shape => FormattableString.Invariant($"{Math.Round(shape.X, 1) + 0D},{Math.Round(shape.Y, 1) + 0D},{Math.Round(shape.Width, 1)},{Math.Round(shape.Height, 1)},{shape.Rotation}"))));
        Assert.All(shapes, shape => Assert.Equal(50000D, shape.Adjustments!.Values.Max()));
    }

    // Twice as high as the room there is, so everything in it is half as high, and the distances with it.
    [Theory]
    [InlineData("pyra", "25,0,50,50 50000|0,50,100,50 50000")]
    [InlineData("hierChild", "0,0,40,50|60,0,40,50")]
    public void DiagramLayout_KeepsTheShapesTogetherWhenTheirFrameIsMadeSmaller(string algorithm, string expected) {
        bool pyramid = algorithm == "pyra";
        string box = "<dgm:alg type=\"tx\"/><dgm:shape type=\"" + (pyramid ? "trapezoid" : "rect") + "\"/><dgm:presOf axis=\"self\"/></dgm:layoutNode>";
        string inner = "<dgm:layoutNode name=\"inner\"><dgm:alg type=\"" + algorithm + "\"><dgm:param type=\"pyraLvlNode\" val=\"level\"/></dgm:alg><dgm:shape/><dgm:presOf/><dgm:constrLst>"
            + (pyramid ? string.Empty : "<dgm:constr type=\"w\" for=\"ch\" forName=\"level\" refType=\"w\" fact=\"0.4\"/><dgm:constr type=\"h\" for=\"ch\" forName=\"level\" refType=\"h\"/><dgm:constr type=\"sibSp\" refType=\"w\" fact=\"0.2\"/>")
            + "</dgm:constrLst><dgm:forEach axis=\"root ch\" ptType=\"all node\">"
            + (pyramid ? "<dgm:layoutNode name=\"item\"><dgm:alg type=\"composite\"/><dgm:shape/><dgm:presOf/><dgm:layoutNode name=\"level\">" + box + "</dgm:layoutNode>" : "<dgm:layoutNode name=\"level\">" + box)
            + "</dgm:forEach></dgm:layoutNode>";
        XElement definition = XElement.Parse($"<dgm:layoutDef {DiagramNamespaces}><dgm:layoutNode name=\"root\"><dgm:alg type=\"composite\"/><dgm:shape/><dgm:presOf/><dgm:constrLst>"
            + "<dgm:constr type=\"w\" for=\"ch\" forName=\"inner\" refType=\"w\" fact=\"" + (pyramid ? "1" : "2") + "\"/><dgm:constr type=\"h\" for=\"ch\" forName=\"inner\" refType=\"h\" fact=\"2\"/></dgm:constrLst>" + inner + "</dgm:layoutNode></dgm:layoutDef>");
        IReadOnlyList<OfficeDiagramLayoutShape> shapes = LayOut(definition, new[] { "One", "Two" }, 100D, pyramid ? 100D : 50D);

        Assert.Equal(expected, string.Join("|", shapes.Select(shape => FormattableString.Invariant($"{Math.Round(shape.X, 1) + 0D},{Math.Round(shape.Y, 1) + 0D},{Math.Round(shape.Width, 1)},{Math.Round(shape.Height, 1)}") + string.Concat((shape.Adjustments ?? new Dictionary<string, double>()).Values.Select(value => " " + value)))));
    }

    // The shapes stand in a composite inside the one that is made smaller. The line bends below the first shape.
    [Theory]
    [InlineData("0.1", 10D)]
    [InlineData("0.2", 20D)]
    public void DiagramLayout_BendsALineNearerToItsShapeWhenTheirFrameIsMadeSmaller(string share, double expected) {
        static string Box(string name) => $"<dgm:layoutNode name=\"{name}\"><dgm:alg type=\"tx\"/><dgm:shape type=\"rect\"/><dgm:presOf/></dgm:layoutNode>";
        static string Place(string name, string type, string reference, string factor) => $"<dgm:constr type=\"{type}\" for=\"ch\" forName=\"{name}\" refType=\"{reference}\" fact=\"{factor}\"/>";
        XElement definition = XElement.Parse($"<dgm:layoutDef {DiagramNamespaces}><dgm:layoutNode name=\"root\"><dgm:alg type=\"composite\"/><dgm:shape/><dgm:presOf/><dgm:constrLst>" + Place("inner", "w", "w", "1") + Place("inner", "h", "h", "2")
            + "</dgm:constrLst><dgm:layoutNode name=\"inner\"><dgm:alg type=\"composite\"/><dgm:shape/><dgm:presOf/><dgm:constrLst>"
            + Place("a", "w", "w", "0.2") + Place("a", "h", "h", "0.2") + Place("b", "l", "w", "0.8") + Place("b", "t", "h", "0.8") + Place("b", "w", "w", "0.2") + Place("b", "h", "h", "0.2") + Place("line", "bendDist", "h", share)
            + "</dgm:constrLst>" + Box("a") + Box("b") + "<dgm:layoutNode name=\"line\"><dgm:alg type=\"conn\"><dgm:param type=\"srcNode\" val=\"a\"/><dgm:param type=\"dstNode\" val=\"b\"/><dgm:param type=\"dim\" val=\"1D\"/>"
            + "<dgm:param type=\"connRout\" val=\"bend\"/><dgm:param type=\"bendPt\" val=\"beg\"/><dgm:param type=\"begPts\" val=\"bCtr\"/><dgm:param type=\"endPts\" val=\"tCtr\"/></dgm:alg><dgm:shape type=\"conn\"/><dgm:presOf/></dgm:layoutNode></dgm:layoutNode></dgm:layoutNode></dgm:layoutDef>");

        OfficeDiagramLayoutShape line = Assert.Single(LayOut(definition, new[] { "One" }, 100D, 100D), shape => shape.Path != null);
        Assert.Equal(expected, Math.Round(line.Path![1].Y, 1));
    }

    [Fact]
    public void DiagramLayout_GivesTextTheLargestSizeThatFitsAllItsShapes() {
        const string Constraints = "<dgm:constr type=\"w\" for=\"ch\" forName=\"item\" refType=\"w\"/><dgm:constr type=\"h\" for=\"ch\" forName=\"item\" refType=\"h\"/><dgm:constr type=\"primFontSz\" for=\"ch\" forName=\"item\" op=\"equ\" val=\"40\"/>";
        double Size(params string[] texts) => Assert.Single(LayOut(Definition("lin", "", Constraints, ItemNode), texts, 300D, 100D).Select(shape => shape.FontSize).Distinct());

        double shorter = Size("One", "Two", "Six"), longer = Size("One", "Two", "A much longer label");
        Assert.InRange(longer, 5D, shorter - 1D);
        Assert.InRange(shorter, longer + 1D, 40D);
    }

    [Theory]
    [InlineData("<dgm:constr type=\"primFontSz\" for=\"ch\" forName=\"b\" val=\"40\"/><dgm:constr type=\"primFontSz\" for=\"ch\" forName=\"a\" refType=\"primFontSz\" refFor=\"ch\" refForName=\"b\" fact=\"0.5\"/>", "20 40 65")]
    [InlineData("<dgm:constr type=\"primFontSz\" for=\"ch\" forName=\"a\" val=\"10\"/><dgm:constr type=\"primFontSz\" for=\"ch\" forName=\"b\" val=\"30\"/><dgm:constr type=\"primFontSz\" for=\"ch\" forName=\"a\" refType=\"primFontSz\" refFor=\"ch\" refForName=\"b\" op=\"gte\"/>", "30 30 65")]
    [InlineData("<dgm:constr type=\"primFontSz\" for=\"ch\" forName=\"b\" val=\"40\"/><dgm:constr type=\"primFontSz\" for=\"ch\" forName=\"c\" val=\"10\"/><dgm:constr type=\"primFontSz\" for=\"ch\" forName=\"a\" refType=\"primFontSz\" refFor=\"ch\" refForName=\"b\"/><dgm:constr type=\"primFontSz\" for=\"ch\" forName=\"a\" refType=\"primFontSz\" refFor=\"ch\" refForName=\"c\" op=\"lte\"/>", "10 10 10")]
    public void DiagramLayout_KeepsTheRelationsBetweenTheSizesOfTexts(string constraints, string expected) {
        Assert.Equal(expected, string.Join(" ", LayOut(ThreeTexts(constraints), new[] { "A", "B", "C" }, 900D, 300D).Select(shape => FormattableString.Invariant($"{shape.FontSize}"))));
    }

    [Fact]
    public void DiagramLayout_MakesAShapeAsWideAsItsRaisedTextAsks() {
        OfficeDiagramLayoutShape shape = LayOut(ThreeTexts("<dgm:constr type=\"primFontSz\" for=\"ch\" forName=\"a\" val=\"10\"/><dgm:constr type=\"primFontSz\" for=\"ch\" forName=\"b\" val=\"30\"/>"
            + "<dgm:constr type=\"primFontSz\" for=\"ch\" forName=\"a\" refType=\"primFontSz\" refFor=\"ch\" refForName=\"b\" op=\"gte\"/><dgm:constr type=\"w\" for=\"ch\" forName=\"b\" val=\"50\"/><dgm:constr type=\"w\" for=\"ch\" forName=\"c\" val=\"50\"/>"
            + "<dgm:constr type=\"w\" for=\"ch\" forName=\"a\" refType=\"primFontSz\" refFor=\"ch\" refForName=\"a\" fact=\"2\"/>"), new[] { "A", "B", "C" }, 900D, 300D)[0];

        // Two millimeters for each point.
        Assert.Equal((30D, 170.1D), (shape.FontSize, Math.Round(shape.Width, 1)));
    }

    [Fact]
    public void DiagramLayout_GivesAReasonForTextThatGetsNoUsableSize() {
        XElement definition = ThreeTexts("<dgm:constr type=\"primFontSz\" for=\"ch\" forName=\"b\" refType=\"primFontSz\" refFor=\"ch\" refForName=\"a\" fact=\"1E-200\"/><dgm:constr type=\"primFontSz\" for=\"ch\" forName=\"c\" refType=\"primFontSz\" refFor=\"ch\" refForName=\"b\" fact=\"1E-200\"/>");

        Assert.False(OfficeDiagramLayoutEngine.TryLayout(DiagramData(new[] { "A", "B", "C" }), definition, 900D, 300D, "Arial", out _, out string? reason));
        Assert.Contains("no usable size", reason, StringComparison.Ordinal);
    }

    [Fact]
    public void DiagramLayout_FitsDrawnTextInTheFontThatReplacesAMissingOne() {
        // Wide and narrow letters, so that some of the words are wider in the replacement than the estimate says.
        string[] words = { "WWWWWWWW", "mmmmmmmm", "Illilllli", "@@@@@@@@" };
        OfficeTrueTypeFont.TryLoadDefault(out OfficeTrueTypeFont? replacement);

        foreach (string word in words) {
            Assert.True(OfficeDiagramLayoutEngine.TryLayout(DiagramData(new[] { word }), Definition("lin", "", "", ItemNode), 200D, 200D, "No Such Family", out IReadOnlyList<OfficeDiagramLayoutShape> shapes, out string? reason, drawn: true), reason);
            OfficeDiagramLayoutShape shape = Assert.Single(shapes);
            if (replacement != null) Assert.InRange(replacement.Measure(word, shape.FontSize), 1D, shape.Width - shape.Margins.Left - shape.Margins.Right);
        }
    }

    [Theory]
    [InlineData("downArrow", 0D, 28D)]
    [InlineData("upArrow", 28D, 0D)]
    [InlineData("rightArrow", 0D, 0D)]
    public void DiagramDrawing_KeepsArrowTextWhereTheHeadIsAsWideAsTheShaft(string arrow, double top, double bottom) {
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main", dsp = "http://schemas.microsoft.com/office/drawing/2008/diagram";
        string item = ItemNode.Replace("type=\"rect\"/>", $"type=\"{arrow}\"><dgm:adjLst><dgm:adj idx=\"1\" val=\"0.7\"/><dgm:adj idx=\"2\" val=\"0.4\"/></dgm:adjLst></dgm:shape>");

        Assert.True(OfficeDiagramLayoutDrawing.TryCreate(DiagramData(new[] { "One" }), Definition("lin", "", "", item), null, null, 200D, 100D, "Arial", null, out XDocument drawing, out string? reason), reason);

        double Read(XElement transform, string element, string name) => Math.Round((double)transform.Element(a + element)!.Attribute(name)! / 12700D, 1);
        XElement shape = Assert.Single(drawing.Descendants(a + "xfrm")), text = Assert.Single(drawing.Descendants(dsp + "txXfrm"));
        double height = Read(shape, "ext", "cy"), width = Read(shape, "ext", "cx");
        Assert.Equal((200D, 100D), (width, height));
        if (arrow == "rightArrow") Assert.Equal((0D, 15D, 172D, 70D), (Read(text, "off", "x"), Read(text, "off", "y"), Read(text, "ext", "cx"), Read(text, "ext", "cy")));
        else Assert.Equal((30D, top, 140D, 100D - top - bottom), (Read(text, "off", "x"), Read(text, "off", "y"), Read(text, "ext", "cx"), Read(text, "ext", "cy")));
    }

    [Fact]
    public void DiagramDrawing_DrawsConnectorsWithoutAStyleWithTheSecondLineOfTheTheme() {
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        string connector = "<dgm:forEach axis=\"followSib\" ptType=\"sibTrans\" cnt=\"1\"><dgm:layoutNode name=\"line\"><dgm:alg type=\"conn\"><dgm:param type=\"dim\" val=\"1D\"/><dgm:param type=\"endSty\" val=\"noArr\"/></dgm:alg><dgm:shape type=\"conn\"/><dgm:presOf/></dgm:layoutNode></dgm:forEach>";

        Assert.True(OfficeDiagramLayoutDrawing.TryCreate(DiagramData(new[] { "One", "Two" }), Definition("lin", "", "", ItemNode + connector), null, null, 300D, 100D, "Arial", null, out XDocument drawing, out string? reason), reason);

        Assert.Equal(new[] { "2", "2", "2" }, drawing.Descendants(a + "lnRef").Select(line => (string?)line.Attribute("idx")));
    }

    private static XElement ThreeTexts(string constraints) {
        string items = string.Concat(new[] { "a", "b", "c" }.Select((name, index) => $"<dgm:forEach axis=\"ch\" ptType=\"node\" st=\"{index + 1}\" cnt=\"1\"><dgm:layoutNode name=\"{name}\"><dgm:alg type=\"tx\"/><dgm:shape type=\"rect\"/><dgm:presOf axis=\"self\"/></dgm:layoutNode></dgm:forEach>"));
        return XElement.Parse($"<dgm:layoutDef {DiagramNamespaces}><dgm:layoutNode name=\"root\"><dgm:alg type=\"lin\"/><dgm:shape/><dgm:presOf/><dgm:constrLst>{constraints}</dgm:constrLst>{items}</dgm:layoutNode></dgm:layoutDef>");
    }

    [Fact]
    public void DiagramLayout_CountsTheWorkOfInheritedSizesAndRepeatedText() {
        const int Levels = 150;
        string rules = string.Concat(Enumerable.Range(1, 100).Select(index => $"<dgm:rule type=\"h\" val=\"NaN\" fact=\"{index}\"/>"));
        XElement deep = XElement.Parse($"<dgm:layoutDef {DiagramNamespaces}>" + string.Concat(Enumerable.Repeat("<dgm:layoutNode><dgm:alg type=\"composite\"/>", Levels))
            + $"<dgm:forEach axis=\"ch\" ptType=\"node\"><dgm:forEach axis=\"root des\" ptType=\"all node\"><dgm:layoutNode><dgm:alg type=\"tx\"/><dgm:presOf axis=\"self\"/><dgm:ruleLst>{rules}</dgm:ruleLst></dgm:layoutNode></dgm:forEach></dgm:forEach>"
            + string.Concat(Enumerable.Repeat("</dgm:layoutNode>", Levels)) + "</dgm:layoutDef>");
        XElement repeated = Definition("lin", "", "", "<dgm:layoutNode><dgm:alg type=\"tx\"/><dgm:presOf axis=\"root des\" ptType=\"all node\"/></dgm:layoutNode>");

        foreach ((XElement definition, string text) in new[] { (deep, "Averylongwordthatneverfits"), (repeated, new string('w', 20_000)) }) {
            Assert.False(OfficeDiagramLayoutEngine.TryLayout(DiagramData(Enumerable.Repeat(text, 100).ToArray()), definition, 100D, 100D, "Arial", out _, out string? reason));
            Assert.Contains("too much work", reason, StringComparison.Ordinal);
        }
    }

    [Fact]
    public void DiagramDrawing_KeepsWhatWasSetOnAShapeAndItsText() {
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main", dgm = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
        XElement data = DiagramData(new[] { "One" });
        data.Descendants(a + "p").Single().AddFirst(XElement.Parse($"<a:pPr {DiagramNamespaces}><a:defRPr sz=\"900\" b=\"1\"/></a:pPr>"));
        data.Element(dgm + "ptLst")!.Add(XElement.Parse($"<dgm:pt {DiagramNamespaces} modelId=\"9\" type=\"pres\"><dgm:prSet presAssocID=\"1\" presName=\"item\" custScaleX=\"100000\"/><dgm:spPr><a:solidFill><a:srgbClr val=\"123456\"/></a:solidFill></dgm:spPr></dgm:pt>"));
        XElement styles = XElement.Parse($"<dgm:styleDef {DiagramNamespaces}><dgm:styleLbl name=\"node1\"><dgm:style><a:fillRef idx=\"0\"/></dgm:style></dgm:styleLbl></dgm:styleDef>");
        bool Draw(out XDocument drawing, out string? reason) =>
            OfficeDiagramLayoutDrawing.TryCreate(data, Definition("lin", "", "", ItemNode), null, styles, 300D, 100D, "Arial", null, out drawing, out reason);

        Assert.True(Draw(out XDocument written, out string? why), why);
        Assert.Equal("123456", (string?)written.Descendants(a + "solidFill").Elements(a + "srgbClr").First().Attribute("val"));
        XElement defaults = Assert.Single(written.Descendants(a + "defRPr"));
        Assert.Equal(("1", null), ((string?)defaults.Attribute("b"), (string?)defaults.Attribute("sz")));

        XElement properties = data.Descendants(dgm + "prSet").Single(), paragraph = data.Descendants(a + "p").Single();
        properties.SetAttributeValue("custT", "1");
        paragraph.Element(a + "r")!.AddFirst(new XElement(a + "rPr", new XAttribute("sz", 4000)));
        Assert.True(Draw(out written, out why), why);
        Assert.Equal("4000", (string?)Assert.Single(written.Descendants(a + "rPr")).Attribute("sz"));
        paragraph.Add(new XElement(a + "r", new XElement(a + "rPr", new XAttribute("sz", 1200)), new XElement(a + "t", " small")));
        Assert.False(Draw(out _, out why));
        Assert.Contains("several sizes", why, StringComparison.Ordinal);

        properties.SetAttributeValue("custAng", "100000");
        Assert.False(Draw(out _, out why));
        Assert.Contains("by hand", why, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("<dgm:alg type=\"other\"/>", "'other'")]
    [InlineData("<dgm:alg type=\"hierChild\"><dgm:param type=\"secLinDir\" val=\"fromL\"/></dgm:alg><dgm:forEach axis=\"ch\" ptType=\"node\"><dgm:layoutNode name=\"item\"><dgm:alg type=\"tx\"/></dgm:layoutNode></dgm:forEach>", "both sides")]
    [InlineData("<dgm:alg type=\"composite\"/><dgm:choose><dgm:if func=\"later\" op=\"equ\" val=\"1\"/></dgm:choose>", "'later'")]
    [InlineData("<dgm:alg type=\"lin\"/><dgm:forEach name=\"again\" axis=\"self\"><dgm:layoutNode name=\"inner\"><dgm:forEach ref=\"again\"/></dgm:layoutNode></dgm:forEach>", "nested too deeply")]
    [InlineData("<dgm:alg type=\"lin\"/><dgm:forEach name=\"a\" axis=\"ch\"><dgm:forEach axis=\"root des\" ptType=\"all all\"><dgm:forEach axis=\"root des\" ptType=\"all all\"><dgm:forEach axis=\"root des\" ptType=\"all all\"/></dgm:forEach></dgm:forEach></dgm:forEach>", "too much work")]
    [InlineData("<dgm:alg type=\"lin\"/><dgm:forEach axis=\"des\"><dgm:forEach axis=\"root des\"><dgm:layoutNode name=\"many\"/></dgm:forEach></dgm:forEach>", "too many shapes")]
    public void DiagramLayout_GivesAReasonForADefinitionItCannotFollow(string content, string reason) {
        XElement definition = XElement.Parse($"<dgm:layoutDef {DiagramNamespaces}><dgm:layoutNode name=\"root\">{content}</dgm:layoutNode></dgm:layoutDef>");
        XElement data = DiagramData(Enumerable.Range(0, 200).Select(index => "Item " + index).ToArray());

        Assert.False(OfficeDiagramLayoutEngine.TryLayout(data, definition, 300D, 200D, "Arial", out _, out string? actual));
        Assert.Contains(reason, actual, StringComparison.Ordinal);
    }

    private static IReadOnlyList<OfficeDiagramLayoutShape> LayOut(XElement definition, string[] texts, double width, double height) {
        Assert.True(OfficeDiagramLayoutEngine.TryLayout(DiagramData(texts), definition, width, height, "Arial", out IReadOnlyList<OfficeDiagramLayoutShape> shapes, out string? reason), reason);
        return shapes;
    }

    private static XElement Definition(string algorithm, string parameters, string constraints, string item) => XElement.Parse(
        $"<dgm:layoutDef {DiagramNamespaces}><dgm:layoutNode name=\"root\"><dgm:alg type=\"{algorithm}\">{parameters}</dgm:alg><dgm:shape/><dgm:presOf/><dgm:constrLst>{constraints}</dgm:constrLst>"
        + $"<dgm:forEach axis=\"ch\" ptType=\"node\">{item}</dgm:forEach></dgm:layoutNode></dgm:layoutDef>");

    private static XElement DiagramData(string[] texts) => XElement.Parse($"<dgm:dataModel {DiagramNamespaces}><dgm:ptLst><dgm:pt modelId=\"0\" type=\"doc\"/>"
        + string.Concat(texts.Select((text, index) => $"<dgm:pt modelId=\"{index + 1}\"><dgm:t><a:bodyPr/><a:p><a:r><a:t>{text}</a:t></a:r></a:p></dgm:t></dgm:pt>")) + "</dgm:ptLst><dgm:cxnLst>"
        + string.Concat(texts.Select((_, index) => $"<dgm:cxn modelId=\"c{index}\" srcId=\"0\" destId=\"{index + 1}\" srcOrd=\"{index}\" destOrd=\"0\"/>")) + "</dgm:cxnLst></dgm:dataModel>");
}
