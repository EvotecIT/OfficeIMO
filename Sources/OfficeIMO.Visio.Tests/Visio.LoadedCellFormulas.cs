using System.Globalization;
using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Visio;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class VisioLoadedCellFormulaTests {
    private static readonly XNamespace V = "http://schemas.microsoft.com/office/visio/2012/main";

    private static readonly HashSet<string> FrameCells = new(StringComparer.Ordinal) {
        "PinX", "PinY", "Width", "Height", "LocPinX", "LocPinY", "Angle",
        "TxtPinX", "TxtPinY", "TxtWidth", "TxtHeight", "TxtLocPinX", "TxtLocPinY", "TxtAngle"
    };

    [Theory]
    [InlineData("DrawingWithShapes.vsdx")]
    [InlineData("VisioAdvancedRoadmap.vsdx")]
    public void LoadAndSaveKeepsConnectionRowsAndFrameCellFormulas(string template) {
        string path = Template(template);
        XDocument source = ReadPage(File.ReadAllBytes(path));
        XDocument saved = ReadPage(VisioDocument.Load(path).ToBytes());

        int rows = 0;
        int formulas = 0;
        foreach (XElement original in source.Descendants(V + "Shape")) {
            XElement written = FindShape(saved, (string)original.Attribute("ID")!);

            // Whole rows: formulas on X/Y/DirX/DirY, the Type, AutoGen and Prompt cells, and no added DirX/DirY.
            XElement[] originalRows = ConnectionRows(original);
            XElement[] writtenRows = ConnectionRows(written);
            Assert.Equal(originalRows.Length, writtenRows.Length);
            for (int i = 0; i < originalRows.Length; i++) {
                Assert.Equal(Xml(originalRows[i]), Xml(writtenRows[i]));
                rows++;
            }

            foreach (XElement cell in original.Elements(V + "Cell").Where(_ => _.Attribute("F") != null && FrameCells.Contains((string)_.Attribute("N")!))) {
                XElement writtenCell = Cell(written, (string)cell.Attribute("N")!);
                Assert.Equal((string?)cell.Attribute("F"), (string?)writtenCell.Attribute("F"));
                Assert.Equal((string?)cell.Attribute("U"), (string?)writtenCell.Attribute("U"));
                Assert.Equal(Value(cell), Value(writtenCell), 12);
                formulas++;
            }
        }

        Assert.True(rows > 0);
        Assert.True(formulas > 0);
    }

    [Theory]
    [InlineData("DrawingWithShapes.vsdx")]
    [InlineData("VisioAdvancedRoadmap.vsdx")]
    public void LoadAndSaveKeepsTheStylesOfAVisioFile(string template) {
        string path = Template(template);

        string[] source = ReadStyles(File.ReadAllBytes(path));

        Assert.NotEmpty(source);
        Assert.Equal(source, ReadStyles(VisioDocument.Load(path).ToBytes()));

        static string[] ReadStyles(byte[] package) {
            using var archive = new ZipArchive(new MemoryStream(package), ZipArchiveMode.Read);
            using Stream stream = archive.GetEntry("visio/document.xml")!.Open();
            return XDocument.Load(stream).Descendants(V + "StyleSheet").Select(Xml).ToArray();
        }
    }

    [Fact]
    public void ConnectionPointEditReplacesOnlyTheChangedCells() {
        VisioDocument document = VisioDocument.Load(Template("VisioAdvancedRoadmap.vsdx"));
        VisioShape shape = document.Pages[0].Shapes.Single(_ => _.Id == "4");
        shape.ConnectionPoints[0].X = OfficeLength.Inches(0.25);
        shape.ConnectionPoints[0].DirX = -1;

        XElement[] rows = ConnectionRows(FindShape(ReadPage(document.ToBytes()), "4"));

        Assert.Equal(2, rows.Length);
        AssertCell(rows[0], "X", 0.25, null);
        AssertCell(rows[0], "DirX", -1, null);
        AssertCell(rows[0], "Y", 0.43, "Height*0.5");
        AssertCell(rows[0], "DirY", 0, "No Formula");
        AssertCell(rows[0], "Type", 0, "No Formula");
        AssertCell(rows[0], "AutoGen", 1, null);
        Assert.Equal("No Formula", (string?)Cell(rows[0], "Prompt").Attribute("F"));
        AssertCell(rows[1], "X", 2.05, "Width*1");
    }

    [Fact]
    public void AnInheritedConnectionDirectionSetToZeroIsWritten() {
        VisioDocument document = VisioDocument.Load(Template("DrawingWithShapes.vsdx"));
        VisioShape circle = document.Pages[0].Shapes.Single(_ => _.Id == "3");
        circle.ConnectionPoints[0].DirY = 0;

        XElement[] rows = ConnectionRows(FindShape(ReadPage(document.ToBytes()), "3"));

        AssertCell(rows[0], "DirY", 0, null);
        Assert.DoesNotContain(rows[1].Elements(V + "Cell"), _ => (string?)_.Attribute("N") == "DirY");
    }

    [Fact]
    public void ConnectionPointEditAddsAnInheritedCellInRowOrder() {
        VisioDocument document = VisioDocument.Load(Template("DrawingWithShapes.vsdx"));
        VisioShape circle = document.Pages[0].Shapes.Single(_ => _.Id == "3");
        circle.ConnectionPoints[0].DirY = -1;

        XElement row = ConnectionRows(FindShape(ReadPage(document.ToBytes()), "3"))[0];

        // The circle's rows inherit DirX and DirY from the master; only the edited cell becomes local.
        Assert.Equal(new[] { "X", "Y", "DirY" }, row.Elements(V + "Cell").Select(_ => (string?)_.Attribute("N")));
        AssertCell(row, "X", 0.3149606501157195, "Inh");
        AssertCell(row, "Y", 0.629921300231439, "Inh");
        AssertCell(row, "DirY", -1, null);
    }

    [Fact]
    public void ResizeWritesNewValuesAndKeepsFormulasOfUnchangedCells() {
        VisioDocument document = VisioDocument.Load(Template("VisioAdvancedRoadmap.vsdx"));
        VisioPage page = document.Pages[0];
        VisioShape shape = page.Shapes.Single(_ => _.Id == "4");
        page.ResizeShape(shape, OfficeLength.Inches(4.1), OfficeLength.Inches(0.86));

        XElement written = FindShape(ReadPage(document.ToBytes()), "4");

        AssertCell(written, "Width", 4.1, null);
        AssertCell(written, "LocPinX", 2.05, null);
        AssertCell(written, "LocPinY", 0.43, "Height*0.5");
        XElement[] rows = ConnectionRows(written);
        AssertCell(rows[0], "X", 0, "Width*0");
        AssertCell(rows[1], "X", 4.1, null);
        AssertCell(rows[1], "Y", 0.43, "Height*0.5");
        AssertCell(rows[1], "Type", 0, "No Formula");
        AssertCell(rows[1], "AutoGen", 1, null);
    }

    [Fact]
    public void TextBlockEditsReplaceOnlyTheChangedCells() {
        VisioDocument document = VisioDocument.Load(Template("DrawingWithShapes.vsdx"));
        VisioPage page = document.Pages[0];
        VisioShape circle = page.Shapes.Single(_ => _.Id == "3");
        circle.TextStyle!.TextPinX = OfficeLength.Inches(0.5);
        page.Connectors.Single(_ => _.Id == "4").PlaceLabelAt(OfficeLength.Inches(3), OfficeLength.Inches(7));

        XDocument saved = ReadPage(document.ToBytes());

        XElement writtenCircle = FindShape(saved, "3");
        AssertCell(writtenCircle, "TxtPinX", 0.5, null);
        AssertCell(writtenCircle, "TxtPinY", 0.3149606501157195, "Inh");
        AssertCell(writtenCircle, "LocPinX", 0.3149606501157195, "Inh");
        XElement moved = FindShape(saved, "4");
        Assert.Null(Cell(moved, "TxtPinX").Attribute("F"));
        Assert.Null(Cell(moved, "TxtPinY").Attribute("F"));
        XElement untouched = FindShape(saved, "5");
        Assert.Equal("Inh", (string?)Cell(untouched, "TxtPinX").Attribute("F"));
        Assert.Equal("Inh", (string?)Cell(untouched, "TxtPinY").Attribute("F"));
    }

    [Fact]
    public void ReplacingTheMasterDoesNotKeepCellsInheritedFromTheOldOne() {
        VisioDocument document = VisioDocument.Load(Template("DrawingWithShapes.vsdx"));
        VisioPage page = document.Pages[0];
        VisioShape circle = page.Shapes.Single(_ => _.Id == "3");
        VisioMaster other = page.Shapes.First(_ => _.Master != null && _.Master != circle.Master && _.Children.Count == 0).Master!;
        VisioConnectionPoint removed = circle.ConnectionPoints[0];
        circle.RemoveConnectionPoint(removed);
        page.ReplaceMaster(circle, other, resizeToMaster: false);
        circle.AddConnectionPoint(removed, 0);

        XElement written = FindShape(ReadPage(document.ToBytes()), "3");

        AssertCell(written, "LocPinX", 0.3149606501157195, null);
        Assert.DoesNotContain(ConnectionRows(written).Elements(V + "Cell"), _ => (string?)_.Attribute("F") == "Inh");
    }

    [Theory]
    [InlineData("Width*2")]
    [InlineData("LocPinX*2")]
    public void ResizeDropsAnUnchangedCellsFormulaThatUsesAResizedCell(string formula) {
        using MemoryStream package = EditPage("VisioAdvancedRoadmap.vsdx", page => {
            Cell(FindShape(page, "4"), "PinX").SetAttributeValue("F", formula);
            Cell(FindShape(page, "4"), "PinY").SetAttributeValue("F", "Sheet.1!Width*2");
        });
        VisioDocument document = VisioDocument.Load(package);
        VisioShape shape = document.Pages[0].Shapes.Single(_ => _.Id == "4");
        double pinX = shape.PinXInches, pinY = shape.PinYInches;
        document.Pages[0].ResizeShape(shape, OfficeLength.Inches(4.1), OfficeLength.Inches(0.86));

        XElement written = FindShape(ReadPage(document.ToBytes()), "4");

        AssertCell(written, "PinX", pinX, null);
        AssertCell(written, "PinY", pinY, "Sheet.1!Width*2");
    }

    [Fact]
    public void AFormulaWhoseResultEqualsTheMasterSizeIsKept() {
        VisioShape rectangle = VisioDocument.Load(Template("DrawingWithShapes.vsdx")).Pages[0].Shapes.Single(_ => _.Id == "1");
        using MemoryStream package = EditPage("DrawingWithShapes.vsdx", page =>
            Cell(FindShape(page, "1"), "PinY").AddAfterSelf(new XElement(V + "Cell", new XAttribute("N", "Width"),
                new XAttribute("V", rectangle.WidthInches.ToString("R", CultureInfo.InvariantCulture)), new XAttribute("F", "Height*1"))));

        XElement written = FindShape(ReadPage(VisioDocument.Load(package).ToBytes()), "1");

        AssertCell(written, "Width", rectangle.WidthInches, "Height*1");
        Assert.DoesNotContain(written.Elements(V + "Cell"), _ => (string?)_.Attribute("N") == "Height");
    }

    [Fact]
    public void AConnectionPointAddedToAnotherShapeTakesOnlyItsValues() {
        VisioDocument document = VisioDocument.Load(Template("VisioAdvancedRoadmap.vsdx"));
        VisioShape source = document.Pages[0].Shapes.Single(_ => _.Id == "4");
        document.Pages[0].Shapes.Single(_ => _.Id == "1").AddConnectionPoint(source.ConnectionPoints[1]);

        XDocument saved = ReadPage(document.ToBytes());

        AssertCell(ConnectionRows(FindShape(saved, "1")).Last(), "X", 2.05, null);
        AssertCell(ConnectionRows(FindShape(saved, "4"))[1], "X", 2.05, "Width*1");
    }

    private static MemoryStream EditPage(string template, Action<XDocument> edit) {
        MemoryStream package = new();
        byte[] bytes = File.ReadAllBytes(Template(template));
        package.Write(bytes, 0, bytes.Length);
        using (ZipArchive archive = new(package, ZipArchiveMode.Update, leaveOpen: true)) {
            using Stream stream = archive.GetEntry("visio/pages/page1.xml")!.Open();
            XDocument page = XDocument.Load(stream);
            edit(page);
            stream.SetLength(0);
            page.Save(stream);
        }
        package.Position = 0;
        return package;
    }

    private static string Template(string name) =>
        Path.Combine(RepositoryTestPaths.Find(), "Assets", "VisioTemplates", name);

    private static XDocument ReadPage(byte[] package) {
        using ZipArchive archive = new(new MemoryStream(package), ZipArchiveMode.Read);
        using Stream stream = archive.GetEntry("visio/pages/page1.xml")!.Open();
        return XDocument.Load(stream);
    }

    private static XElement FindShape(XDocument page, string id) =>
        page.Descendants(V + "Shape").Single(_ => (string?)_.Attribute("ID") == id);

    private static XElement[] ConnectionRows(XElement shape) =>
        shape.Elements(V + "Section")
            .Where(_ => (string?)_.Attribute("N") == "Connection")
            .Elements(V + "Row")
            .ToArray();

    private static XElement Cell(XElement parent, string name) =>
        parent.Elements(V + "Cell").Single(_ => (string?)_.Attribute("N") == name);

    private static void AssertCell(XElement parent, string name, double value, string? formula) {
        XElement cell = Cell(parent, name);
        Assert.Equal(value, Value(cell), 12);
        Assert.Equal(formula, (string?)cell.Attribute("F"));
    }

    private static double Value(XElement cell) => double.Parse((string)cell.Attribute("V")!, CultureInfo.InvariantCulture);

    private static string Xml(XElement element) => element.ToString(SaveOptions.DisableFormatting);
}
