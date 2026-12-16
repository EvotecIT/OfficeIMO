using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Visio;
using Xunit;

namespace OfficeIMO.Tests;

public class VisioShapeResizeTests {
    private static readonly XNamespace Legacy = "http://schemas.microsoft.com/visio/2003/core";
    private static readonly XNamespace Modern = "http://schemas.microsoft.com/office/visio/2012/main";

    [Theory]
    [InlineData("direct")]
    [InlineData("xml")]
    [InlineData("openxml")]
    public void ResizingAnEditedProducerGroupPreservesIdentitiesAndAttachedEndpoints(string route) {
        var document = VisioLegacyRoutes.LoadXml(Path.Combine(AppContext.BaseDirectory, "Fixtures/LegacyXml/nxbre-ie3.vsx")).Value;
        var master = document.GetMaster("Atom");
        var page = document.AddPage("Resize", OfficeLength.Inches(12), OfficeLength.Inches(12));
        var instance = page.AddShapeAtPin("group", master, OfficeLength.Inches(4), OfficeLength.Inches(4), master.Shape.Width, master.Shape.Height);
        instance.Angle = .4;
        var child = instance.Children[0];
        child.Text = "Edited relation"; child.SetUserCell("Review", "approved");
        child.TextStyle ??= new VisioTextStyle();
        child.TextStyle.TextWidth = OfficeLength.Inches(child.Width.ToInches() * .75); child.TextStyle.TextHeight = OfficeLength.Inches(child.Height.ToInches() * .8);
        child.TextStyle.TextPinX = OfficeLength.Inches(child.Width.ToInches() * .6); child.TextStyle.TextPinY = OfficeLength.Inches(child.Height.ToInches() * .4);
        child.TextStyle.TextLocPinX = OfficeLength.Inches(child.Width.ToInches() * .2); child.TextStyle.TextLocPinY = OfficeLength.Inches(child.Height.ToInches() * .3);
        child.TextStyle.FontSize = OfficeLength.Points(12); child.TextStyle.LeftMargin = OfficeLength.Inches(.04);
        var other = page.AddRectangleAtPin(OfficeLength.Inches(9), OfficeLength.Inches(4), OfficeLength.Inches(1), OfficeLength.Inches(1));
        var connector = page.AddConnector(child, other, ConnectorKind.Straight, VisioSide.Right, VisioSide.Left);
        connector.EndPoint = new OfficePoint(11, 4);
        connector.Waypoints.Add(new VisioConnectorWaypoint(8, 7));
        document = Reopen(document, route); page = document.Pages.Single(p => p.Name == "Resize");
        instance = page.GetShape("group")!; child = instance.Children[0]; connector = Assert.Single(page.Connectors);
        VisioConnectionPoint point = connector.FromConnectionPoint!; VisioTextStyle style = child.TextStyle!;
        double originalWidth = instance.Width.ToInches(), originalHeight = instance.Height.ToInches(), childWidth = child.Width.ToInches(), childPin = child.PinX.ToInches();
        double textWidth = style.TextWidth!.Value.ToInches(), textHeight = style.TextHeight!.Value.ToInches();
        OfficePoint before = connector.StartPoint;
        XElement sourceMaster = MasterPart(document);

        Assert.Same(instance, page.ResizeShape(instance, OfficeLength.Inches(originalWidth * 2), OfficeLength.Inches(originalHeight * .5)));
        Assert.Same(child, instance.Children[0]); Assert.Same(style, child.TextStyle); Assert.Same(point, connector.FromConnectionPoint);
        Assert.Equal(childWidth * 2, child.Width.ToInches(), 8); Assert.Equal(childPin * 2, child.PinX.ToInches(), 8);
        Assert.Equal(textWidth * 2, style.TextWidth!.Value.ToInches(), 8); Assert.Equal(textHeight * .5, style.TextHeight!.Value.ToInches(), 8);
        Assert.Equal(12, style.FontSize?.ToPoints()); Assert.Equal(.04, style.LeftMargin?.ToInches());
        Assert.Equal(4, instance.PinX.ToInches()); Assert.Equal(4, instance.PinY.ToInches()); Assert.Equal(.4, instance.Angle);
        double cosine = Math.Cos(instance.Angle), sine = Math.Sin(instance.Angle);
        double localX = (before.X - 4) * cosine + (before.Y - 4) * sine;
        double localY = -(before.X - 4) * sine + (before.Y - 4) * cosine;
        Assert.Equal(4 + 2 * localX * cosine - .5 * localY * sine, connector.StartPoint.X, 8);
        Assert.Equal(4 + 2 * localX * sine + .5 * localY * cosine, connector.StartPoint.Y, 8);
        Assert.Equal(new OfficePoint(11, 4), connector.EndPoint);
        Assert.Equal(8, Assert.Single(connector.Waypoints).X.ToInches()); Assert.Equal(7, connector.Waypoints[0].Y.ToInches());
        Assert.True(XNode.DeepEquals(sourceMaster, MasterPart(document)));
        foreach (var saved in new[] { document, Reopen(document, "xml"), Reopen(document, "openxml") }) {
            var savedPage = saved.Pages.Single(p => p.Name == "Resize");
            var savedChild = savedPage.GetShape(child.Id)!;
            Assert.Equal("Edited relation", savedChild.Text); Assert.Equal("approved", savedChild.GetUserCellValue("Review"));
            Assert.Equal(child.Width.ToInches(), savedChild.Width.ToInches(), 8); Assert.Equal(child.PinX.ToInches(), savedChild.PinX.ToInches(), 8);
            Assert.Equal(style.TextWidth!.Value.ToInches(), savedChild.TextStyle!.TextWidth!.Value.ToInches(), 8);
            Assert.Equal(connector.StartPoint.X, savedPage.Connectors[0].StartPoint.X, 8);
            Assert.Equal(connector.StartPoint.Y, savedPage.Connectors[0].StartPoint.Y, 8);
            Assert.Equal(child.Id, savedPage.Connectors[0].From!.Id);
            Assert.Null(savedPage.Connectors[0].To);
            Assert.True(XNode.DeepEquals(sourceMaster, MasterPart(saved)));
            Assert.Contains("Edited relation", savedPage.ToSvgText());
        }
    }

    [Fact]
    public void QuarterTurnChildAndTextFramesUseTheirOwnSwappedAxes() {
        var document = VisioDocument.Create(); var page = document.AddPage("Page");
        var group = new VisioShape("group", OfficeLength.Inches(4), OfficeLength.Inches(4), OfficeLength.Inches(4), OfficeLength.Inches(4), "") { Type = "Group" };
        var child = new VisioShape("child", OfficeLength.Inches(1), OfficeLength.Inches(2), OfficeLength.Inches(2), OfficeLength.Inches(1), "text") { Angle = Math.PI / 2,
            TextStyle = new VisioTextStyle { TextAngle = Math.PI / 2, TextPinX = OfficeLength.Inches(.3), TextPinY = OfficeLength.Inches(.4), TextLocPinX = OfficeLength.Inches(.2), TextLocPinY = OfficeLength.Inches(.1) } };
        group.ChildList.Add(child); page.ShapeList.Add(group);
        page.ResizeShape(group, OfficeLength.Inches(8), OfficeLength.Inches(2));
        Assert.Equal(2, child.PinX.ToInches()); Assert.Equal(1, child.PinY.ToInches());
        Assert.Equal(1, child.Width.ToInches()); Assert.Equal(2, child.Height.ToInches());
        Assert.Equal(.5, child.LocPinX.ToInches()); Assert.Equal(1, child.LocPinY.ToInches());
        Assert.Equal(.15, child.TextStyle!.TextPinX!.Value.ToInches(), 8); Assert.Equal(.8, child.TextStyle.TextPinY!.Value.ToInches(), 8);
        Assert.Equal(4, child.TextStyle.TextWidth?.ToInches()); Assert.Equal(.5, child.TextStyle.TextHeight?.ToInches());
        Assert.Equal(.4, child.TextStyle.TextLocPinX!.Value.ToInches(), 8); Assert.Equal(.05, child.TextStyle.TextLocPinY!.Value.ToInches(), 8);
        foreach (var reopened in new[] { Reopen(document, "xml"), Reopen(document, "openxml") }) {
            var saved = reopened.Pages[0].Shapes[0].Children[0];
            Assert.Equal(1, saved.Width.ToInches()); Assert.Equal(2, saved.Height.ToInches());
            Assert.Equal(4, saved.TextStyle!.TextWidth?.ToInches()); Assert.Equal(.5, saved.TextStyle.TextHeight?.ToInches());
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void InheritedArcGeometryIsMaterializedThroughNativeResizeAndReopening(bool relative) {
        VisioDocument document = ArcDocument(relative);
        var page = document.Pages.Single(p => p.Name == "Page"); var shape = page.Shapes[0];
        var expected = document.AddPage("Expected", OfficeLength.Inches(12), OfficeLength.Inches(12)).AddShapeAtPin("expected", document.GetMaster("Arc"), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(shape.PinX.ToInches(), VisioMeasurementUnit.Inches)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(shape.PinY.ToInches(), VisioMeasurementUnit.Inches)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, VisioMeasurementUnit.Inches)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(8, VisioMeasurementUnit.Inches)));
        page.ResizeShape(shape, OfficeLength.Inches(4), OfficeLength.Inches(8));
        Assert.Equal(PathData(expected.OwnerPage!), PathData(page));
        foreach (var reopened in relative ? new[] { Reopen(document, "openxml") } : new[] { Reopen(document, "xml"), Reopen(document, "openxml") }) {
            var resized = reopened.Pages.Single(p => p.Name == "Page");
            Assert.Equal(PathData(page), PathData(resized));
            using var zip = new ZipArchive(new MemoryStream(reopened.ToBytes()), ZipArchiveMode.Read);
            using var stream = zip.GetEntry("visio/pages/page1.xml")!.Open();
            Assert.Contains(XDocument.Load(stream).Descendants(Modern + "Row"), r => (string?)r.Attribute("T") == (relative ? "RelEllipticalArcTo" : "EllipticalArcTo"));
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void UnsupportedRotatedFramesLeaveTheEntireTreeUnchanged(bool textFrame) {
        var document = VisioDocument.Create(); var page = document.AddPage("Page");
        var root = new VisioShape("group", OfficeLength.Inches(4), OfficeLength.Inches(4), OfficeLength.Inches(4), OfficeLength.Inches(4), "") { Type = "Group" };
        root.ChildList.Add(new VisioShape("first", OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1), "valid"));
        var child = new VisioShape("second", OfficeLength.Inches(2), OfficeLength.Inches(2), OfficeLength.Inches(1), OfficeLength.Inches(1), "unsupported") { Angle = textFrame ? 0 : .3,
            TextStyle = new VisioTextStyle { TextAngle = textFrame ? .3 : 0, TextWidth = OfficeLength.Inches(.7) } };
        root.ChildList.Add(child); page.ShapeList.Add(root);
        byte[] before = document.ToVdx().Value;
        Assert.Throws<NotSupportedException>(() => page.ResizeShape(root, OfficeLength.Inches(8), OfficeLength.Inches(2)));
        Assert.Equal(before, document.ToVdx().Value);
        Assert.Same(child, root.Children[1]); Assert.Equal(.7, child.TextStyle!.TextWidth?.ToInches());
        // Uniform scaling supports arbitrary rotations.
        page.ResizeShape(root, OfficeLength.Inches(8), OfficeLength.Inches(8)); Assert.Equal(2, child.Width.ToInches()); Assert.Equal(1.4, child.TextStyle.TextWidth?.ToInches());
    }

    [Fact]
    public void StretchingAnAttachedClosedNativeConnectorRejectsResizeBeforeMutation() {
        const string source = "<VisioDocument xmlns='http://schemas.microsoft.com/visio/2003/core'><Pages><Page ID='0'><Shapes>" +
            "<Shape ID='1' Type='Group'><XForm><PinX>3</PinX><PinY>3</PinY><Width>4</Width><Height>4</Height><LocPinX>0</LocPinX><LocPinY>0</LocPinY></XForm><Shapes><Shape ID='2'><XForm><PinX>1</PinX><PinY>1</PinY><Width>1</Width><Height>1</Height><LocPinX>0</LocPinX><LocPinY>0</LocPinY></XForm></Shape></Shapes></Shape>" +
            "<Shape ID='3'><XForm><PinX>4</PinX><PinY>4</PinY><Width>0</Width><Height>0</Height><LocPinX>0</LocPinX><LocPinY>0</LocPinY></XForm><XForm1D><BeginX>4</BeginX><BeginY>4</BeginY><EndX>4</EndX><EndY>4</EndY></XForm1D><Geom IX='0'><NoFill>1</NoFill><MoveTo IX='1'><X>0</X><Y>0</Y></MoveTo><LineTo IX='2'><X>0</X><Y>0</Y></LineTo></Geom></Shape>" +
            "</Shapes><Connects><Connect FromSheet='3' FromCell='BeginX' ToSheet='2' ToCell='PinX'/></Connects></Page></Pages></VisioDocument>";
        var document = VisioLegacyRoutes.LoadXml(new MemoryStream(Encoding.UTF8.GetBytes(source))).Value;
        var page = document.Pages[0]; var root = page.Shapes[0];
        Assert.Same(root.Children[0], Assert.Single(page.Connectors).From);
        byte[] before = document.ToVdx().Value;
        Assert.Throws<NotSupportedException>(() => page.ResizeShape(root, OfficeLength.Inches(8), OfficeLength.Inches(4)));
        Assert.Equal(before, document.ToVdx().Value);
    }

    [Fact]
    public void ResizeUsesRequestedUnitsAndRejectsInvalidSizesWithoutChangingTheShape() {
        var document = VisioDocument.Create(); var page = document.AddPage("Page"); var shape = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)));
        page.ResizeShape(shape, OfficeLength.Centimeters(5.08), OfficeLength.Centimeters(2.54));
        Assert.Equal(2, shape.Width.ToInches(), 8); Assert.Equal(1, shape.Height.ToInches(), 8);
        foreach (double size in new[] { 0, -1, double.NaN, double.PositiveInfinity }) {
            Assert.Throws<ArgumentOutOfRangeException>(() => page.ResizeShape(shape, OfficeLength.Inches(size), OfficeLength.Inches(1)));
            Assert.Equal(2, shape.Width.ToInches(), 8); Assert.Equal(1, shape.Height.ToInches(), 8);
        }
        Assert.Throws<InvalidOperationException>(() => page.ResizeShape(new VisioShape("detached"), OfficeLength.Inches(1), OfficeLength.Inches(1)));
    }

    private static string PathData(VisioPage page) => XDocument.Parse(page.ToSvgText(new VisioImageExportOptions { Content = VisioImageContent.All & ~(VisioImageContent.ShapeText | VisioImageContent.StencilArtwork) })).Descendants()
        .Single(p => p.Name.LocalName == "path" && (string?)p.Attribute("data-officeimo-preserved-geometry") == "true").Attribute("d")!.Value;
    private static VisioDocument Reopen(VisioDocument document, string route) => route == "direct" ? document : route == "xml"
        ? VisioLegacyRoutes.LoadXml(new MemoryStream(document.ToVdx().Value), document.PackageType).Value : VisioDocument.Load(new MemoryStream(document.ToBytes()));
    private static XElement MasterPart(VisioDocument document) {
        using var zip = new ZipArchive(new MemoryStream(document.ToBytes()), ZipArchiveMode.Read);
        var masters = new XElement("Masters");
        foreach (var entry in zip.Entries.Where(e => e.FullName.StartsWith("visio/masters/master", StringComparison.Ordinal) &&
                     e.FullName.EndsWith(".xml", StringComparison.Ordinal) && e.FullName != "visio/masters/masters.xml")
                 .OrderBy(e => e.FullName, StringComparer.Ordinal)) {
            using var stream = entry.Open();
            masters.Add(new XElement("Part", new XAttribute("Name", entry.FullName), XDocument.Load(stream).Root!));
        }
        return masters;
    }
    private static VisioDocument ArcDocument(bool relative) {
        const string source = "<VisioDocument xmlns='http://schemas.microsoft.com/visio/2003/core'><Masters><Master ID='1' NameU='Arc'><Shapes><Shape ID='1'><XForm><Width>4</Width><Height>4</Height><LocPinX>0</LocPinX><LocPinY>0</LocPinY></XForm><Geom IX='0'><NoFill>1</NoFill><MoveTo IX='1'><X>0</X><Y>0</Y></MoveTo><EllipticalArcTo IX='2'><X>3</X><Y>0</Y><A>1.5</A><B>-0.8</B><C>0</C><D>1</D></EllipticalArcTo></Geom></Shape></Shapes></Master></Masters><Pages><Page ID='0' Name='Page'><PageSheet><PageProps><PageWidth>12</PageWidth><PageHeight>12</PageHeight></PageProps></PageSheet><Shapes><Shape ID='2' Master='1'><XForm><PinX>4</PinX><PinY>4</PinY><Width>8</Width><Height>2</Height><LocPinX>0</LocPinX><LocPinY>0</LocPinY></XForm></Shape></Shapes></Page></Pages></VisioDocument>";
        var document = VisioLegacyRoutes.LoadXml(new MemoryStream(Encoding.UTF8.GetBytes(source))).Value;
        if (!relative) return document;
        using var bytes = new MemoryStream();
        byte[] packageBytes = document.ToBytes();
        bytes.Write(packageBytes, 0, packageBytes.Length);
        using (var zip = new ZipArchive(bytes, ZipArchiveMode.Update, true)) {
            var entry = zip.GetEntry("visio/masters/master1.xml")!; XDocument xml; using (var stream = entry.Open()) xml = XDocument.Load(stream);
            foreach (var row in xml.Descendants(Modern + "Row")) {
                row.SetAttributeValue("T", "Rel" + (string)row.Attribute("T")!);
                foreach (var cell in row.Elements(Modern + "Cell").Where(c => (string?)c.Attribute("N") is "X" or "Y" or "A" or "B"))
                    cell.SetAttributeValue("V", ((double)cell.Attribute("V")! / 4).ToString("R", CultureInfo.InvariantCulture));
            }
            entry.Delete(); using var output = zip.CreateEntry("visio/masters/master1.xml").Open(); xml.Save(output);
        }
        bytes.Position = 0; return VisioDocument.Load(bytes);
    }
}
