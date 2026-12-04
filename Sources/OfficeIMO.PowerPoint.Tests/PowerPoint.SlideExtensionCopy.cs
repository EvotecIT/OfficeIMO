using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class PowerPointSlideExtensionCopyTests {
    private const string SlideName = "/ppt/slides/slide1.xml";
    private const string MicrosoftOffice = "http://schemas.microsoft.com/office/";
    private const string Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string ChartExRelationship = MicrosoftOffice + "2014/relationships/chartEx";
    private const string ChartExNamespace = MicrosoftOffice + "drawing/2014/chartex";
    private const string ChartExContentType = "application/vnd.ms-office.chartex+xml";
    private const string InkMarkup = "<ink xmlns='http://www.w3.org/2003/InkML'><trace>0 0, 10 10</trace></ink>";
    private const string WebExtensionMarkup = """
        <we:webextension xmlns:we="http://schemas.microsoft.com/office/webextensions/webextension/2010/11"
                         id="{B7D764D3-3CA3-47A3-92DD-1B3022B2D536}">
          <we:reference id="test" version="1.0" store="test" storeType="FileSystem"/>
        </we:webextension>
        """;

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CopyingASlidePreservesItsExtendedChartAndDependencies(bool duplicate) {
        using var authored = PowerPointDocument.Create();
        var data = new PowerPointChartData(new[] { "North", "South" },
            new[] { new PowerPointChartSeries("Sales", new[] { 3d, 8d }) });
        var slide = authored.AddSlide();
        slide.AddChart(data);

        using var fixture = OfficeOpcEditablePackage.Open(new MemoryStream(authored.ToBytes(), writable: false));
        var originalChart = slide.PartRef.RelatedPart(Relationships + "/chart");
        var workbook = originalChart.RelatedPart(Relationships + "/package");
        string workbookId = originalChart.RelationshipIdOf(workbook, Relationships + "/package")!;
        string chartId = slide.PartRef.RelationshipIdOf(originalChart, Relationships + "/chart")!;

        // Use the workbook and formatting from the authored chart with a native ChartEx graphic frame.
        fixture.SetOverride(originalChart.Name, ChartExContentType);
        ReplaceXml(fixture, originalChart.Name, XElement.Parse($"""
            <cx:chartSpace xmlns:cx="{ChartExNamespace}" xmlns:r="{Relationships}">
              <cx:chartData>
                <cx:externalData r:id="{workbookId}"/>
                <cx:data id="0"><cx:strDim type="cat"><cx:f>Sheet1!$A$2:$A$3</cx:f></cx:strDim></cx:data>
              </cx:chartData>
              <cx:chart><cx:plotArea><cx:plotAreaRegion/></cx:plotArea></cx:chart>
            </cx:chartSpace>
            """));
        RewriteXml(fixture, OfficeOpcPartNames.GetRelationshipsPartName(SlideName), root =>
            root.Elements().Single(edge => (string?)edge.Attribute("Id") == chartId).SetAttributeValue("Type", ChartExRelationship));
        RewriteXml(fixture, SlideName, root => {
            var graphic = root.Descendants(XName.Get("graphicData", "http://schemas.openxmlformats.org/drawingml/2006/main")).Single();
            graphic.SetAttributeValue("uri", ChartExNamespace);
            graphic.ReplaceNodes(new XElement(XName.Get("chart", ChartExNamespace),
                new XAttribute(XName.Get("id", Relationships), chartId)));
        });
        const string chartDrawingRelationship = Relationships + "/chartUserShapes";
        fixture.CreateBinaryPart("/ppt/charts/fixtureDrawing.xml",
            "application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml",
            Encoding.UTF8.GetBytes("<cdr:userShapes xmlns:cdr='http://schemas.openxmlformats.org/drawingml/2006/chartDrawing'/>"));
        fixture.AddRelationship(originalChart.Name, chartDrawingRelationship, "/ppt/charts/fixtureDrawing.xml", id: "rIdDrawing");

        using var source = OpenFixture(fixture);
        using var destination = PowerPointDocument.Create();
        destination.AddSlide();
        var sourceChart = source.Slides[0].PartRef.RelatedPart(ChartExRelationship);
        using var reopened = CopyAndReopen(source, destination, duplicate);
        var copiedSlide = reopened.Slides[1].PartRef;
        var copiedChart = copiedSlide.RelatedPart(ChartExRelationship);

        Assert.Equal(chartId, copiedSlide.RelationshipIdOf(copiedChart, ChartExRelationship));
        Assert.Equal(chartId, (string?)XElement.Parse(Encoding.UTF8.GetString(copiedSlide.ReadBytes()))
            .Descendants(XName.Get("chart", ChartExNamespace)).Single().Attribute(XName.Get("id", Relationships)));
        Assert.Equal(ChartExContentType, copiedChart.ContentType);
        Assert.Equal(sourceChart.ReadBytes(), copiedChart.ReadBytes());
        if (duplicate) Assert.NotEqual(sourceChart.Name, copiedChart.Name);

        foreach (string relationship in new[] {
            Relationships + "/package",
            MicrosoftOffice + "2011/relationships/chartStyle",
            MicrosoftOffice + "2011/relationships/chartColorStyle",
            chartDrawingRelationship
        }) {
            var original = sourceChart.RelatedPart(relationship);
            var copy = copiedChart.RelatedPart(relationship);
            Assert.Equal(original.ContentType, copy.ContentType);
            Assert.Equal(sourceChart.RelationshipIdOf(original, relationship), copiedChart.RelationshipIdOf(copy, relationship));
            Assert.Equal(original.ReadBytes(), copy.ReadBytes());
            if (duplicate) Assert.NotEqual(original.Name, copy.Name);
        }
    }

    [Theory]
    [InlineData(false, Relationships + "/customXml", "application/inkml+xml", "ink.xml", InkMarkup)]
    [InlineData(true, Relationships + "/customXml", "application/inkml+xml", "ink.xml", InkMarkup)]
    [InlineData(false, MicrosoftOffice + "2017/06/relationships/model3d", "model/gltf-binary", "model.glb", null)]
    [InlineData(true, MicrosoftOffice + "2017/06/relationships/model3d", "model/gltf-binary", "model.glb", null)]
    [InlineData(false, MicrosoftOffice + "2011/relationships/webextension", "application/vnd.ms-office.webextension+xml", "webextension.xml",
        WebExtensionMarkup)]
    [InlineData(true, MicrosoftOffice + "2011/relationships/webextension", "application/vnd.ms-office.webextension+xml", "webextension.xml",
        WebExtensionMarkup)]
    public void CopyingASlidePreservesItsExtensionPart(bool duplicate, string relationship, string contentType, string fileName, string? xml) {
        using var authored = PowerPointDocument.Create();
        authored.AddSlide();
        using var fixture = OfficeOpcEditablePackage.Open(new MemoryStream(authored.ToBytes(), writable: false));
        string partName = "/ppt/fixture/" + fileName;
        byte[] payload = xml == null ? CreateModel() : Encoding.UTF8.GetBytes(xml);
        fixture.CreateBinaryPart(partName, contentType, payload);
        fixture.AddRelationship(SlideName, relationship, partName, id: "rIdExtension");

        using var source = OpenFixture(fixture);
        using var destination = PowerPointDocument.Create();
        destination.AddSlide();
        using var reopened = CopyAndReopen(source, destination, duplicate);
        var copiedSlide = reopened.Slides[1].PartRef;
        var copiedPart = copiedSlide.RelatedPart(relationship);

        Assert.Equal("rIdExtension", copiedSlide.RelationshipIdOf(copiedPart, relationship));
        Assert.Equal(contentType, copiedPart.ContentType);
        Assert.Equal(payload, copiedPart.ReadBytes());
        if (duplicate) Assert.NotEqual(partName, copiedPart.Name);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CopyingASlidePreservesItsControlAndBinaryPersistencePart(bool duplicate) {
        const string controlRelationship = Relationships + "/control";
        const string binaryRelationship = MicrosoftOffice + "2006/relationships/activeXControlBinary";
        const string controlName = "/ppt/activeX/activeX1.xml";
        const string binaryName = "/ppt/activeX/activeX1.bin";
        const string binaryType = "application/vnd.ms-office.activeX";
        byte[] controlMarkup = Encoding.UTF8.GetBytes($$"""
            <ax:ocx xmlns:ax="http://schemas.microsoft.com/office/2006/activeX" xmlns:r="{{Relationships}}"
                    ax:classid="{00000000-0000-0000-0000-000000000000}" ax:persistence="persistStream" r:id="rIdBinary"/>
            """);
        byte[] persistence = { 2, 3, 5, 7 };
        using var authored = PowerPointDocument.Create();
        authored.AddSlide();
        using var fixture = OfficeOpcEditablePackage.Open(new MemoryStream(authored.ToBytes(), writable: false));
        fixture.CreateBinaryPart(controlName, "application/vnd.ms-office.activeX+xml", controlMarkup);
        fixture.CreateBinaryPart(binaryName, binaryType, persistence);
        fixture.AddRelationship(SlideName, controlRelationship, controlName, id: "rIdControl");
        fixture.AddRelationship(controlName, binaryRelationship, binaryName, id: "rIdBinary");

        using var source = OpenFixture(fixture);
        using var destination = PowerPointDocument.Create();
        destination.AddSlide();
        using var reopened = CopyAndReopen(source, destination, duplicate);
        var copiedSlide = reopened.Slides[1].PartRef;
        var copiedControl = copiedSlide.RelatedPart(controlRelationship);
        var copiedBinary = copiedControl.RelatedPart(binaryRelationship);

        Assert.Equal("rIdControl", copiedSlide.RelationshipIdOf(copiedControl, controlRelationship));
        Assert.Equal(controlMarkup, copiedControl.ReadBytes());
        Assert.Equal("rIdBinary", copiedControl.RelationshipIdOf(copiedBinary, binaryRelationship));
        Assert.Equal(binaryType, copiedBinary.ContentType);
        Assert.Equal(persistence, copiedBinary.ReadBytes());
        if (duplicate) {
            Assert.NotEqual(controlName, copiedControl.Name);
            Assert.NotEqual(binaryName, copiedBinary.Name);
        }
    }

    private static byte[] CreateModel() {
        byte[] json = Encoding.UTF8.GetBytes("""{"asset":{"version":"2.0"}} """);
        using var stream = new MemoryStream();
        using var writer = new BinaryWriter(stream);
        writer.Write(0x46546C67);
        writer.Write(2);
        writer.Write(20 + json.Length);
        writer.Write(json.Length);
        writer.Write(0x4E4F534A);
        writer.Write(json);
        return stream.ToArray();
    }

    private static PowerPointDocument OpenFixture(OfficeOpcEditablePackage fixture) {
        using var stream = new MemoryStream();
        fixture.Save(stream);
        return PowerPointDocument.Load(new MemoryStream(stream.ToArray(), writable: false));
    }

    private static PowerPointDocument CopyAndReopen(PowerPointDocument source, PowerPointDocument destination, bool duplicate) {
        if (duplicate) {
            source.DuplicateSlide(0);
        } else {
            destination.ImportSlide(source, 0);
        }

        return PowerPointDocument.Load(new MemoryStream((duplicate ? source : destination).ToBytes(), writable: false));
    }

    private static void RewriteXml(OfficeOpcEditablePackage fixture, string part, Action<XElement> edit) {
        XElement root = XElement.Parse(Encoding.UTF8.GetString(fixture.ReadPartBytes(part)));
        edit(root);
        ReplaceXml(fixture, part, root);
    }

    private static void ReplaceXml(OfficeOpcEditablePackage fixture, string part, XElement root) {
        byte[] bytes = Encoding.UTF8.GetBytes(root.ToString(SaveOptions.DisableFormatting));
        fixture.ReplacePart(part, bytes, bytes.Length);
    }
}
