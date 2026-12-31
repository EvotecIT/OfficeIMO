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

    [Fact]
    public void DiagramLayout_GivesTextTheLargestSizeThatFitsAllItsShapes() {
        const string Constraints = "<dgm:constr type=\"w\" for=\"ch\" forName=\"item\" refType=\"w\"/><dgm:constr type=\"h\" for=\"ch\" forName=\"item\" refType=\"h\"/><dgm:constr type=\"primFontSz\" for=\"ch\" forName=\"item\" op=\"equ\" val=\"40\"/>";
        double Size(params string[] texts) => Assert.Single(LayOut(Definition("lin", "", Constraints, ItemNode), texts, 300D, 100D).Select(shape => shape.FontSize).Distinct());

        double shorter = Size("One", "Two", "Six"), longer = Size("One", "Two", "A much longer label");
        Assert.InRange(longer, 5D, shorter - 1D);
        Assert.InRange(shorter, longer + 1D, 40D);
    }

    [Theory]
    [InlineData("<dgm:alg type=\"hierChild\"/>", "'hierChild'")]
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
