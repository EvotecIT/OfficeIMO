using System.Xml.Linq;
using OfficeIMO.TestSupport;
using OfficeIMO.Visio;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>A row on a shape that changes only some cells of its master's row, as Visio writes it.</summary>
public class VisioInheritedSectionRows {
    private static readonly XNamespace Ns = "http://schemas.microsoft.com/office/visio/2012/main";
    private const string PagePart = "visio/pages/page1.xml";

    private static readonly XElement[] MasterSections = {
        Section("Connection", Row(new XAttribute("IX", 0), Cell("X", "0", "Width*0"), Cell("Y", "0.5", "Height*0.5"), Cell("DirX", "1"), Cell("DirY", "0")),
            Row(new XAttribute("IX", 1), Cell("X", "2", "Width*1"), Cell("Y", "0.5", "Height*0.5"), Cell("DirX", "-1"), Cell("DirY", "0.25"))),
        Section("Property", Row(new XAttribute("N", "Cost"), Cell("Value", "10"), Cell("Label", "Unit cost"), Cell("Prompt", "In EUR"),
            Cell("Type", "2"), Cell("Format", "0.00"), Cell("Invisible", "1"))),
        Section("User", Row(new XAttribute("N", "State"), Cell("Value", "Draft"), Cell("Prompt", "Review state"))),
        Section("Hyperlink", Row(new XAttribute("N", "Row_1"), Cell("Description", "Manual"), Cell("Address", "https://example.org/"), Cell("NewWindow", "1")))
    };

    private static readonly XElement[] LocalSections = {
        Section("Connection", Row(new XAttribute("IX", 1), Cell("Y", "0.75"))),
        Section("Property", Row(new XAttribute("N", "Cost"), Cell("Value", "25"))),
        Section("User", Row(new XAttribute("N", "State"), Cell("Prompt", "Local prompt"))),
        Section("Hyperlink", Row(new XAttribute("N", "Row_1"), Cell("Address", "https://example.com/")))
    };

    [Fact]
    public void RowsReadTheCellsTheyLeaveToTheMaster() {
        VisioShape shape = Load(CreateDrawing()).Pages[0].Shapes.Single(candidate => candidate.Id == "1");

        // The shape is twice as wide as its master, and the master's X follows the width.
        VisioConnectionPoint point = Assert.Single(shape.ConnectionPoints);
        Assert.Equal((4d, 0.75, -1d, 0.25), (point.X.ToInches(), point.Y.ToInches(), point.DirX, point.DirY));

        VisioShapeDataRow row = Assert.Single(shape.ShapeData);
        Assert.Equal(("25", "Unit cost", "In EUR", "0.00"), (row.Value, row.Label, row.Prompt, row.Format));
        Assert.Equal(VisioShapeDataType.Number, row.Type);
        Assert.True(row.Invisible);

        VisioUserCell user = shape.UserCells.Single(cell => cell.Name == "State");
        Assert.Equal(("Draft", "Local prompt"), (user.Value, user.Prompt));

        VisioHyperlink link = Assert.Single(shape.Hyperlinks);
        Assert.Equal(("https://example.com/", "Manual", true), (link.Address, link.Description, link.NewWindow));
    }

    [Fact]
    public void SavingWritesOnlyTheCellsARowHadOrGained() {
        byte[] drawing = CreateDrawing();
        VisioDocument document = Load(drawing);
        // An edit elsewhere on the shape makes the page be written from the model.
        document.Pages[0].Shapes.Single(candidate => candidate.Id == "1").Text = "Edited";
        Assert.Equal(LocalSections.Select(Cells), LocalSections.Select(section => Cells(Saved(document, section))));

        document = Load(drawing);
        VisioShape shape = document.Pages[0].Shapes.Single(candidate => candidate.Id == "1");
        shape.ConnectionPoints[0].DirX = 1;
        shape.ShapeData[0].Label = "Price";
        shape.UserCells.Single(cell => cell.Name == "State").Value = "Final";
        shape.Hyperlinks[0].NewWindow = false;
        Assert.Equal(new[] { "DirX=1,Y=0.75", "Label=Price,Value=25", "Prompt=Local prompt,Value=Final", "Address=https://example.com/,NewWindow=0" },
            LocalSections.Select(section => Cells(Saved(document, section))));
    }

    [Fact]
    public void RowsKeepTheirValuesWhenTheShapeLeavesTheMaster() {
        VisioDocument document = Load(CreateDrawing());
        VisioShape shape = document.Pages[0].Shapes.Single(candidate => candidate.Id == "1");
        shape.ShapeData[0].Prompt = null;
        shape.UserCells.Single(cell => cell.Name == "State").Prompt = null;
        shape.Master = null;
        shape.ShapeData[0].Format = null;
        // Another master may have the same rows, so a cleared cell is written empty.
        Assert.Contains("Prompt=", Cells(Saved(document, LocalSections[1])).Split(','));
        Assert.Contains("Format=", Cells(Saved(document, LocalSections[1])).Split(','));
        Assert.Contains("Prompt=", Cells(Saved(document, LocalSections[2])).Split(','));

        shape = Load(document.ToBytes()).Pages[0].Shapes.Single(candidate => candidate.Id == "1");
        Assert.Equal((-1d, 0.25), (shape.ConnectionPoints[0].DirX, shape.ConnectionPoints[0].DirY));
        Assert.Equal("Unit cost", shape.ShapeData[0].Label);
        Assert.Equal("Draft", shape.UserCells.Single(cell => cell.Name == "State").Value);
        Assert.Equal("Manual", shape.Hyperlinks[0].Description);
    }

    [Fact]
    public void ClearedCellsHideTheMastersAndCopiedRowsStayInherited() {
        VisioDocument document = Load(CreateDrawing());
        VisioShape shape = document.Pages[0].Shapes.Single(candidate => candidate.Id == "1");
        VisioShape copy = document.Pages[0].DuplicateShapes(new[] { shape }).Single();
        shape.ShapeData[0].Label = null;
        shape.UserCells.Single(cell => cell.Name == "State").Value = null;
        shape.ShapeData[0].Invisible = true;
        shape.Hyperlinks[0].RowName = "Renamed";

        VisioPage page = Load(document.ToBytes()).Pages[0];
        VisioShape saved = page.Shapes.Single(candidate => candidate.Id == "1");
        Assert.True(string.IsNullOrEmpty(saved.ShapeData[0].Label));
        Assert.True(string.IsNullOrEmpty(saved.UserCells.Single(cell => cell.Name == "State").Value));
        // The master has no row with the new name to take these from.
        Assert.Equal(("Manual", true), (saved.Hyperlinks[0].Description, saved.Hyperlinks[0].NewWindow));
        Assert.Equal("Invisible=1,Label=,Value=25", Cells(Saved(document, LocalSections[1])));
        Assert.Equal("Value=25", Cells(PackageEntries.ReadXml(document.ToBytes(), PagePart).Descendants(Ns + "Shape")
            .Single(candidate => (string?)candidate.Attribute("ID") == copy.Id).Elements(Ns + "Section")
            .Single(section => (string?)section.Attribute("N") == "Property")));
    }

    [Fact]
    public void ARowSharedWithAnotherShapeIsWrittenInFullOnlyThere() {
        VisioDocument document = Load(CreateDrawing());
        VisioShape shape = document.Pages[0].Shapes.Single(candidate => candidate.Id == "1");
        VisioShape other = document.Pages[0].Shapes.First(candidate => candidate.Id != "1");
        other.AddShapeData(shape.ShapeData[0]);
        VisioShape copy = document.Pages[0].DuplicateShapes(new[] { other }).Single();

        Assert.Equal("Value=25", Cells(Saved(document, LocalSections[1])));
        VisioPage page = Load(document.ToBytes()).Pages[0];
        foreach (string id in new[] { other.Id, copy.Id })
            Assert.Equal("Unit cost", page.Shapes.Single(candidate => candidate.Id == id).ShapeData.Single(row => row.Name == "Cost").Label);
    }

    [Theory]
    [InlineData("Width+1", "3", 5, 9)]
    [InlineData("Width*0.5", "1", 2, 4)]
    [InlineData("GUARD(Height*2)", "2", 2, 4)]
    [InlineData("LocPinX*0+Width", "2", 4, 8)]
    [InlineData("LocPinX", "1", 2, 4)]
    [InlineData(null, "1.5", 1.5, 3)]
    public void ConnectionPointPositionsFollowTheMastersFormula(string? formula, string masterX, double expected, double resized) {
        byte[] drawing = Edit(CreateDrawing(), "visio/masters/master1.xml", shape => {
            XElement cell = shape.Descendants(Ns + "Row").Where(row => (string?)row.Attribute("IX") == "1").Elements(Ns + "Cell").First();
            cell.SetAttributeValue("V", masterX);
            cell.SetAttributeValue("F", formula);
        });
        VisioDocument document = Load(drawing);
        VisioShape shape = document.Pages[0].Shapes.Single(candidate => candidate.Id == "1");
        Assert.Equal(expected, shape.ConnectionPoints[0].X.ToInches(), 9);

        document.Pages[0].ResizeShape(shape, OfficeLength.Inches(8), OfficeLength.Inches(2));
        Assert.Equal(resized, shape.ConnectionPoints[0].X.ToInches(), 9);
        Assert.Equal(resized, Load(document.ToBytes()).Pages[0].Shapes.Single(candidate => candidate.Id == "1").ConnectionPoints[0].X.ToInches(), 9);
    }

    private static XElement Section(string name, params XElement[] rows) => new(Ns + "Section", new XAttribute("N", name), rows);

    private static XElement Row(XAttribute identity, params XElement[] cells) => new(Ns + "Row", identity, cells);

    private static XElement Cell(string name, string value, string? formula = null) => new(Ns + "Cell", new XAttribute("N", name), new XAttribute("V", value),
        formula == null ? null : new XAttribute("F", formula));

    private static string Cells(XElement section) => string.Join(",", section.Elements(Ns + "Row").Elements(Ns + "Cell")
        .Select(cell => (string?)cell.Attribute("N") + "=" + (string?)cell.Attribute("V")).OrderBy(cell => cell, StringComparer.Ordinal));

    private static VisioDocument Load(byte[] drawing) => VisioDocument.Load(new MemoryStream(drawing));

    private static XElement Saved(VisioDocument document, XElement section) => PackageEntries.ReadXml(document.ToBytes(), PagePart)
        .Descendants(Ns + "Shape").Single(shape => (string?)shape.Attribute("ID") == "1").Elements(Ns + "Section").Single(candidate => (string?)candidate.Attribute("N") == (string?)section.Attribute("N"));

    private static byte[] CreateDrawing() {
        byte[] drawing = File.ReadAllBytes(Path.Combine(RepositoryTestPaths.Find(), "Assets", "VisioTemplates", "DrawingWithShapes.vsdx"));
        drawing = Edit(drawing, "visio/masters/master1.xml", shape => {
            SetCell(shape, "Width", "2");
            SetCell(shape, "Height", "1");
            SetCell(shape, "LocPinX", "1");
            Replace(shape, MasterSections);
        });
        return Edit(drawing, PagePart, shape => {
            SetCell(shape, "Width", "4");
            SetCell(shape, "LocPinX", "2");
            Replace(shape, LocalSections);
        });
    }

    private static byte[] Edit(byte[] drawing, string part, Action<XElement> change) {
        XDocument content = PackageEntries.ReadXml(drawing, part, LoadOptions.PreserveWhitespace);
        change(content.Descendants(Ns + "Shape").First());
        return PackageEntries.Replace(drawing, part, content.ToString(SaveOptions.DisableFormatting));
    }

    private static void SetCell(XElement shape, string name, string value) {
        XElement? cell = shape.Elements(Ns + "Cell").SingleOrDefault(candidate => (string?)candidate.Attribute("N") == name);
        if (cell == null) shape.AddFirst(cell = Cell(name, value));
        cell.SetAttributeValue("V", value);
    }

    private static void Replace(XElement shape, XElement[] sections) {
        shape.Elements(Ns + "Section").Where(section => (string?)section.Attribute("N") != "Geometry").Remove();
        shape.Elements(Ns + "Cell").Last().AddAfterSelf(sections.Cast<object>().ToArray());
    }
}
