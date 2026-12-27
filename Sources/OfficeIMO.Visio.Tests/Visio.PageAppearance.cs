using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Visio;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Checks what Visio leaves to masters, styles and defaults when it stores a page.</summary>
public sealed class VisioPageAppearanceTests {
    private const string Namespace = "http://schemas.microsoft.com/office/visio/2012/main";
    private static readonly XNamespace Svg = "http://www.w3.org/2000/svg";
    private const string Frame = "<Cell N='PinX' V='2'/><Cell N='PinY' V='2'/><Cell N='Width' V='2'/><Cell N='Height' V='1'/><Cell N='LocPinX' V='1'/><Cell N='LocPinY' V='0.5'/>";
    private const string Outline = "<Section N='Geometry' IX='0'><Row T='RelMoveTo' IX='1'><Cell N='X' V='0'/><Cell N='Y' V='0'/></Row>" +
        "<Row T='RelLineTo' IX='2'><Cell N='X' V='1'/><Cell N='Y' V='0'/></Row><Row T='RelLineTo' IX='3'><Cell N='X' V='1'/><Cell N='Y' V='1'/></Row>" +
        "<Row T='RelLineTo' IX='4'><Cell N='X' V='0'/><Cell N='Y' V='0'/></Row></Section>";

    [Theory]
    [InlineData("", true)]
    [InlineData("<Cell N='DisplayMode' V='1'/>", false)]
    public void GroupsDrawTheirTextOverTheirMembersUnlessTheyAskOtherwise(string displayMode, bool over) {
        XElement svg = Render(Open($"<Shape ID='1' Type='Group'>{Frame}{displayMode}<Text>Caption</Text><Shapes>" +
            $"<Shape ID='2' Type='Shape'>{Frame}<Cell N='FillForegnd' V='#112233'/><Cell N='FillPattern' V='1'/>{Outline}</Shape></Shapes></Shape>"));

        List<XElement> drawn = svg.Descendants().ToList();
        int caption = drawn.FindIndex(element => element.Name == Svg + "text"), member = drawn.FindIndex(element => (string?)element.Attribute("fill") == "#112233");
        Assert.True(caption >= 0 && member >= 0);
        Assert.Equal(over, caption > member);
    }

    [Fact]
    public void TextKeepsItsLeadingSpacesSeparatedLinesAndTheMarginsOfItsStyle() {
        const string paragraph = "<Section N='Character'><Row IX='0'><Cell N='Size' V='0.1666666666666667'/></Row></Section><Section N='Paragraph'><Row IX='0'><Cell N='HorzAlign' V='0'/></Row></Section>";
        XElement svg = Render(Open($"<Shape ID='1' Type='Shape' TextStyle='9'>{Frame}{paragraph}<Text>Plain</Text></Shape>" +
            $"<Shape ID='2' Type='Shape' TextStyle='9'>{Frame}{paragraph}<Text>    Moved\u2028below</Text></Shape>",
            style: "<StyleSheet ID='9' NameU='Wide margin' LineStyle='0' FillStyle='0' TextStyle='0'><Cell N='LeftMargin' V='0.25'/></StyleSheet>"));

        // The shape starts one inch from the page's left edge; the drawing has 96 pixels per inch.
        double plain = X(svg, "1", "Plain");
        Assert.Equal(96D * 1.25D, plain, 1);
        Assert.Equal(plain, X(svg, "2", "below"), 1);
        XElement moved = Texts(svg, "2").First(text => text.Value.Contains("Moved", StringComparison.Ordinal));
        Assert.True(moved.Value.StartsWith("    ", StringComparison.Ordinal) || X(moved) > plain + 8D);
    }

    [Fact]
    public void WordsBreakAfterAHyphenAndNotWhereTheirStyleChanges() {
        const string rows = "<Section N='Character'><Row IX='0'><Cell N='Size' V='0.1666666666666667'/></Row><Row IX='1'><Cell N='Size' V='0.1666666666666667'/><Cell N='Color' V='#aa0000'/></Row></Section><Section N='Paragraph'><Row IX='0'><Cell N='HorzAlign' V='0'/></Row></Section>";
        XElement svg = Render(Open($"<Shape ID='1' Type='Shape' TextStyle='9'>{Frame}<Cell N='TxtWidth' V='1.1'/>{rows}<Text>Browser-defined</Text></Shape>" +
            $"<Shape ID='2' Type='Shape' TextStyle='9'>{Frame}<Cell N='TxtWidth' V='1.1'/>{rows}<Text>Storage a<cp IX='1'/>ccount</Text></Shape>",
            style: "<StyleSheet ID='9' NameU='Body' LineStyle='0' FillStyle='0' TextStyle='0'><Cell N='LeftMargin' V='0'/></StyleSheet>"));

        Assert.Equal(new[] { "Browser-", "defined" }, Lines(svg, "1"));
        Assert.Equal(new[] { "Storage", "account" }, Lines(svg, "2"));
    }

    [Fact]
    public void ResizedInstanceUsesTheMastersValueWhereVisioStoredNoneOfItsOwn() {
        string master = $"<Shape ID='5' Type='Shape'>{Frame}<Cell N='TxtWidth' V='1.5' F='MAX(LEN(TheText),Width)'/>{Outline}<Text>Name</Text></Shape>";
        // Visio marks the pin it derived from the new width as inherited, and stores only the row that differs.
        VisioDocument document = Open("<Shape ID='1' Type='Shape' Master='7'><Cell N='PinX' V='2'/><Cell N='PinY' V='2'/><Cell N='Width' V='1'/><Cell N='LocPinX' V='0.5' F='Inh'/>" +
            "<Section N='Geometry' IX='0'><Row T='RelLineTo' IX='2'><Cell N='X' V='0.5'/></Row></Section></Shape>", master);

        Assert.Equal(1.5D, document.Pages[0].Shapes.Single().TextStyle!.TextWidth!.Value.ToInches(), 6);
        string path = Render(document).Descendants(Svg + "path").First(element => element.Attribute("data-officeimo-preserved-geometry") != null).Attribute("d")!.Value;
        // Page height 4 inches: the outline starts at 1.5 in, turns at half the width and ends at the top right corner.
        Assert.StartsWith("M 144 240 L 192 240 L 240 144", path, StringComparison.Ordinal);
    }

    [Fact]
    public void MemberDeletedFromAnInstanceStaysDeletedAfterSaving() {
        string Member(int id, string color) => $"<Shape ID='{id}' Type='Shape'>{Frame}<Cell N='FillForegnd' V='{color}'/><Cell N='FillPattern' V='1'/>{Outline}</Shape>";
        VisioDocument document = Open($"<Shape ID='1' Type='Group' Master='7'>{Frame}<Shapes><Shape ID='2' MasterShape='6'/><Shape ID='3' MasterShape='8' Del='1'/></Shapes></Shape>",
            $"<Shape ID='5' Type='Group'>{Frame}<Shapes>{Member(6, "#112233")}{Member(8, "#445566")}</Shapes></Shape>");

        foreach (VisioDocument candidate in new[] { document, VisioDocument.Load(new MemoryStream(document.ToBytes())) }) {
            string svg = candidate.Pages[0].ToSvgText();
            Assert.Contains("#112233", svg, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("#445566", svg, StringComparison.OrdinalIgnoreCase);
        }
    }

    [Fact]
    public void GradientStopThatVisioLeavesOutIsWhite() {
        XElement svg = Render(Open($"<Shape ID='1' Type='Shape'>{Frame}<Cell N='FillPattern' V='1'/><Cell N='FillGradientEnabled' V='1'/>" +
            $"<Section N='FillGradient'><Row IX='1'><Cell N='GradientStopColor' V='#ebebeb'/><Cell N='GradientStopPosition' V='1'/></Row></Section>{Outline}</Shape>"));

        Assert.Equal(new[] { "#FFFFFF", "#EBEBEB" }, svg.Descendants(Svg + "stop").Select(stop => ((string?)stop.Attribute("stop-color"))!.ToUpperInvariant()));
    }

    [Fact]
    public void BitmapWhosePixelOffsetLeavesOutItsColorMasksIsRead() {
        byte[] bitmap = new byte[70];
        void Put(int at, params byte[] bytes) => bytes.CopyTo(bitmap, at);
        Put(0, (byte)'B', (byte)'M', 70); Put(10, 54); Put(14, 40); Put(18, 1); Put(22, 1); Put(26, 1, 0, 32, 0, 3); Put(34, 4);
        Put(54, 0, 0, 0xFF, 0, 0, 0xFF, 0, 0, 0xFF); Put(66, 0x33, 0x22, 0x11, 0xFF);

        Assert.True(OfficeBmpReader.TryDecode(bitmap, out OfficeRasterImage? image));
        Assert.Equal(OfficeColor.FromRgb(0x11, 0x22, 0x33), image!.GetPixel(0, 0));
    }

    private static XElement Render(VisioDocument document) => XDocument.Parse(document.Pages[0].ToSvgText()).Root!;

    private static IEnumerable<XElement> Texts(XElement svg, string shapeId) => svg.Descendants(Svg + "g")
        .Single(group => (string?)group.Attribute("data-visio-shape-id") == shapeId).Descendants(Svg + "text");

    private static string[] Lines(XElement svg, string shapeId) => Texts(svg, shapeId).GroupBy(text => (string?)text.Attribute("y"))
        .Select(line => string.Concat(line.Select(text => text.Value)).Trim()).ToArray();

    private static double X(XElement text) => double.Parse(text.Attribute("x")!.Value, System.Globalization.CultureInfo.InvariantCulture);
    private static double X(XElement svg, string shapeId, string value) => X(Texts(svg, shapeId).First(text => text.Value == value));

    /// <summary>Opens a one-page file with the given shapes, and optionally the shape of master 7 and a style sheet.</summary>
    private static VisioDocument Open(string shapes, string? master = null, string? style = null) {
        VisioDocument source = VisioDocument.Create();
        source.AddPage("Page", OfficeLength.Inches(4), OfficeLength.Inches(4));
        using var stream = new MemoryStream();
        stream.Write(source.ToBytes());
        using (var package = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true)) {
            string page = package.Entries.Single(entry => entry.FullName.EndsWith("/page1.xml", StringComparison.Ordinal)).FullName;
            Write(page, $"<PageContents xmlns='{Namespace}' xml:space='preserve'><Shapes>{shapes}</Shapes></PageContents>");
            if (style != null) Change("visio/document.xml", document => document.Descendants(XName.Get("StyleSheets", Namespace)).Single().Add(Parse(style)));
            if (master != null) {
                const string relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships", types = "http://schemas.microsoft.com/visio/2010/relationships/";
                const string package2006 = "http://schemas.openxmlformats.org/package/2006/relationships";
                Write("visio/masters/masters.xml", $"<Masters xmlns='{Namespace}' xmlns:r='{relationships}'><Master ID='7' NameU='Sample'><PageSheet/><Rel r:id='rId1'/></Master></Masters>");
                Write("visio/masters/master1.xml", $"<MasterContents xmlns='{Namespace}'><Shapes>{master}</Shapes></MasterContents>");
                Write("visio/masters/_rels/masters.xml.rels", $"<Relationships xmlns='{package2006}'><Relationship Id='rId1' Type='{types}master' Target='master1.xml'/></Relationships>");
                Write(page.Replace("pages/", "pages/_rels/") + ".rels", $"<Relationships xmlns='{package2006}'><Relationship Id='rId1' Type='{types}master' Target='../masters/master1.xml'/></Relationships>");
                Change("visio/_rels/document.xml.rels", document => {
                    document.Root!.Elements().Where(relation => ((string)relation.Attribute("Type")!).EndsWith("/masters", StringComparison.Ordinal)).Remove();
                    document.Root.Add(new XElement(XName.Get("Relationship", package2006), new XAttribute("Id", "rIdMasters"), new XAttribute("Type", types + "masters"), new XAttribute("Target", "masters/masters.xml")));
                });
                Change("[Content_Types].xml", document => {
                    foreach (string part in new[] { "masters", "master1" }) {
                        document.Root!.Elements().Where(type => (string?)type.Attribute("PartName") == $"/visio/masters/{part}.xml").Remove();
                        document.Root.Add(new XElement(document.Root.Name.Namespace + "Override", new XAttribute("PartName", $"/visio/masters/{part}.xml"),
                            new XAttribute("ContentType", $"application/vnd.ms-visio.{part.TrimEnd('1')}+xml")));
                    }
                });
            }

            void Write(string name, string xml) {
                package.GetEntry(name)?.Delete();
                using Stream part = package.CreateEntry(name).Open();
                XDocument.Parse(xml, LoadOptions.PreserveWhitespace).Save(part, SaveOptions.DisableFormatting);
            }
            void Change(string name, Action<XDocument> change) {
                XDocument document;
                using (Stream part = package.GetEntry(name)!.Open()) document = XDocument.Load(part);
                change(document);
                Write(name, document.ToString(SaveOptions.DisableFormatting));
            }
        }
        stream.Position = 0;
        return VisioDocument.Load(stream);
    }

    private static XElement Parse(string xml) {
        XElement element = XElement.Parse(xml);
        foreach (XElement item in element.DescendantsAndSelf()) item.Name = XName.Get(item.Name.LocalName, Namespace);
        return element;
    }
}
