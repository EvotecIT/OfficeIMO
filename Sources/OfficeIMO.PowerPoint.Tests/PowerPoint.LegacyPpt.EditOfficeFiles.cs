using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.Drawing.Binary;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.LegacyPpt;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Write;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Editing PPT files that PowerPoint wrote changes only the records that belong to the edit.</summary>
public class PowerPointLegacyPptEditOfficeFilesTests {
    private const ushort ClientAnchor = 0xF010;
    private const ushort ChildAnchor = 0xF00F;
    private const ushort TextCharacters = 0x0FA0;
    private const ushort TextStyle = 0x0FA1;
    private const ushort TextBookmark = 0x0FA7;
    private const ushort TextBytes = 0x0FA8;
    private const ushort TextSpecialInfo = 0x0FAA;
    private const ushort ShapeProperties = 0xF00B;
    private const ushort MoreShapeProperties = 0xF122;
    private const ushort Document = 0x03E8;
    private const ushort Slide = 0x03EE;

    // PowerPoint 2007 and later store their own theme in such a record.
    [Fact]
    public void ARecordThatHoldsAPackageIsNotReadAsRecords() {
        byte[] theme = { 0x0F, 0, 0x0E, 0x04, 8, 0, 0, 0, (byte)'P', (byte)'K', 3, 4, 0x14, 0, 6, 0 };

        LegacyPptRecord record = LegacyPptRecordReader.ReadSingle(theme, 0, new LegacyPptImportOptions());

        Assert.Empty(record.Children);
        Assert.Equal(8, record.PayloadLength);
    }

    private static readonly string[] Desktop = { "DesktopLegacyOracle", "Workshop.ppt" };
    private static readonly string[] Extended = { "ExtendedDesktopLegacy", "FieldGuide.ppt" };
    private static readonly string[] Basic = { "LegacyPptCorpus", "BasicPowerPoint.ppt" };
    private static readonly string[] Adjusted = { "LegacyPptCorpus", "AdjustedShapesPowerPoint.ppt" };
    private static readonly string[] RichText = { "LegacyPptCorpus", "RichTextPowerPoint.ppt" };
    private static readonly string[] Outline = { "LegacyPptCorpus", "apache-poi-testdata", "bug61881.ppt" };

    public static TheoryData<string[]> Decks => new() { Desktop, Extended, Basic, Adjusted, RichText, Outline };

    [Theory]
    [MemberData(nameof(Decks))]
    public void MovingAndResizingAShapeChangesOnlyItsAnchor(string[] path) {
        byte[] source = Read(path);
        using PowerPointDocument deck = Load(source);
        PowerPointShape shape = deck.Slides[0].Shapes[0];
        shape.Left += OfficeLength.Points(10);
        shape.Width += OfficeLength.Points(12);

        byte[] saved = Save(deck);

        AssertOnlyChanged(source, saved, Slide, ClientAnchor);
        using PowerPointDocument reloaded = Load(saved);
        PowerPointShape moved = reloaded.Slides[0].Shapes[0];
        Assert.Equal(shape.Left.ToPoints(), moved.Left.ToPoints(), 0.2);
        Assert.Equal(shape.Width.ToPoints(), moved.Width.ToPoints(), 0.2);
    }

    [Theory]
    [MemberData(nameof(Decks))]
    public void ChangingTextChangesOnlyTheRecordsOfThatText(string[] path) {
        byte[] source = Read(path);
        using PowerPointDocument deck = Load(source);
        int index = deck.Slides[0].Shapes.ToList().FindIndex(shape => shape is PowerPointTextBox { Text.Length: > 0 });
        var box = (PowerPointTextBox)deck.Slides[0].Shapes[index];
        string formatting = Formatting(box);
        box.Text = "Zażółć a longer text than before";

        byte[] saved = Save(deck);

        AssertOnlyChanged(source, saved, path.Contains("bug61881.ppt") ? Document : Slide,
            TextCharacters, TextBytes, TextStyle, TextSpecialInfo);
        using PowerPointDocument reloaded = Load(saved);
        var changed = (PowerPointTextBox)reloaded.Slides[0].Shapes[index];
        Assert.Equal(box.Text, changed.Text);
        Assert.Equal(formatting, Formatting(changed));
    }

    [Fact]
    public void ChangingOutlineTextKeepsItsBookmark() {
        byte[] source = Read(Outline);
        using PowerPointDocument deck = Load(source);
        var body = (PowerPointTextBox)deck.Slides[13].Shapes[1];
        body.Text = "One\nTwo";

        byte[] saved = Save(deck);

        AssertOnlyChanged(source, saved, Document, TextCharacters, TextStyle, TextBookmark, TextSpecialInfo);
        using PowerPointDocument reloaded = Load(saved);
        Assert.Equal(body.Text, ((PowerPointTextBox)reloaded.Slides[13].Shapes[1]).Text);
    }

    [Fact]
    public void TextTypedIntoAnEmptyParagraphTakesTheFormattingOfThatParagraph() {
        using PowerPointDocument created = PowerPointDocument.Create();
        PowerPointTextBox box = created.AddSlide(PowerPointSlideLayoutType.Blank).AddTextBox("First");
        box.AddParagraph(string.Empty).Alignment = OfficeAlignment.Center;
        box.AddParagraph("Last").Alignment = OfficeAlignment.Right;
        using PowerPointDocument deck = Load(Save(created));
        PowerPointTextBox loaded = deck.Slides[0].TextBoxes.Single();
        Assert.Single(loaded.Paragraphs[1].Runs).Text = "Typed";

        using PowerPointDocument reloaded = Load(Save(deck));

        IReadOnlyList<PowerPointParagraph> paragraphs = reloaded.Slides[0].TextBoxes.Single().Paragraphs;
        Assert.Equal(new[] { "First", "Typed", "Last" }, paragraphs.Select(paragraph => paragraph.Text));
        Assert.Equal(OfficeAlignment.Center, paragraphs[1].Alignment);
        Assert.Equal(OfficeAlignment.Right, paragraphs[2].Alignment);
    }

    [Fact]
    public void MovingATableChangesOnlyItsFrame() {
        byte[] source = Read(Desktop);
        using PowerPointDocument deck = Load(source);
        PowerPointTable table = deck.Slides[0].Tables.Single();
        table.Top += OfficeLength.Points(20);

        byte[] saved = Save(deck);

        AssertOnlyChanged(source, saved, Slide, ClientAnchor, ChildAnchor, MoreShapeProperties);
        using PowerPointDocument reloaded = Load(saved);
        Assert.Equal(table.Top.ToPoints(), reloaded.Slides[0].Tables.Single().Top.ToPoints(), 0.2);
    }

    [Fact]
    public void ChangingACellChangesOnlyTheShapeOfThatCell() {
        byte[] source = Read(Desktop);
        using PowerPointDocument deck = Load(source);
        PowerPointTable table = deck.Slides[0].Tables.Single();
        string untouched = table.GetCell(1, 1).Text;
        PowerPointTableCell cell = table.GetCell(1, 0);
        cell.Text = "Zażółć";
        cell.Runs[0].Bold = true;
        cell.Runs[0].Color = OfficeColor.FromRgb(192, 0, 0);
        cell.FillColor = OfficeColor.FromRgb(255, 242, 204);
        cell.PaddingLeft = OfficeLength.Points(18);

        byte[] saved = Save(deck);

        AssertOnlyChanged(source, saved, Slide, ShapeProperties, MoreShapeProperties, TextCharacters, TextBytes, TextStyle, TextSpecialInfo);
        using PowerPointDocument reloaded = Load(saved);
        PowerPointTable changed = reloaded.Slides[0].Tables.Single();
        PowerPointTableCell result = changed.GetCell(1, 0);
        Assert.Equal("Zażółć", result.Text);
        Assert.True(result.Runs[0].Bold);
        Assert.Equal(OfficeColor.FromRgb(192, 0, 0), result.Runs[0].Color);
        Assert.Equal(OfficeColor.FromRgb(255, 242, 204), result.FillColor);
        Assert.Equal(18D, result.PaddingLeft!.Value.ToPoints(), 0.1);
        Assert.Equal(untouched, changed.GetCell(1, 1).Text);

        // Apart from the slide itself, only one shape has other bytes. The Open XML copies are left out here, because a changed cell outdates them.
        byte[][] before = CellShapes(source), after = CellShapes(saved);
        Assert.Equal(before.Length, after.Length);
        Assert.Single(Enumerable.Range(0, before.Length), index => !before[index].AsSpan().SequenceEqual(after[index]));

        static byte[][] CellShapes(byte[] file) {
            LegacyPptPackage package = LegacyPptDocument.Load(file).Package;
            return package.PersistObjects.Values.Select(item => Parse(item.RecordBytes)).Where(record => record.Type == Slide)
                .SelectMany(record => record.DescendantsAndSelf()).Where(record => record.Type == 0xF004)
                .Select(record => record.Children.Where(child => child.Type != MoreShapeProperties).SelectMany(child => child.CopyRecordBytes()).ToArray()).ToArray();
        }
    }

    public static TheoryData<string[]> DecksWithTables => new() { Desktop, Extended };

    [Theory]
    [MemberData(nameof(DecksWithTables))]
    public void TheOpenXmlCopyOfATableStatesTheSameAsItsShapes(string[] path) {
        byte[] source = Read(path);
        using PowerPointDocument deck = Load(source);
        PowerPointTable table = deck.Slides[0].Tables.Single();
        int last = table.RowCount - 1;
        PowerPointTableCell cell = table.GetCell(last, 0);
        cell.FillColor = OfficeColor.FromRgb(255, 242, 204);
        cell.PaddingLeft = OfficeLength.Points(24);
        cell.VerticalAlignment = OfficeTextVerticalAlignment.Bottom;
        cell.Text = "Zażółć";
        cell.Runs[0].Bold = false;
        cell.Runs[0].Hyperlink = new Uri("https://example.com/guide");
        cell.Runs[0].HyperlinkUsesTextColor = true;
        cell.Element.Child(LegacyPptXml.A, "tcPr").SetAttribute("anchorCtr", "1");
        cell.SetBorders(PowerPointTableCellBorders.Bottom, OfficeColor.FromRgb(192, 0, 0), OfficeLength.Points(4));
        table.GetCell(last, 1).HideBorders(PowerPointTableCellBorders.Right);
        table.Left += OfficeLength.Points(36);
        table.Width *= 1.5;

        byte[] saved = Save(deck);

        using PowerPointDocument reloaded = Load(saved);
        PowerPointTable binary = reloaded.Slides[0].Tables.Single();
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XElement before = TableCopy(source), after = TableCopy(saved);
        XElement[][] cells = Cells(after), originals = Cells(before);
        XElement properties = cells[last][0].Element(a + "tcPr")!;
        Assert.Equal("FFF2CC", (string?)properties.Element(a + "solidFill")!.Element(a + "srgbClr")!.Attribute("val"));
        Assert.Equal(binary.GetCell(last, 0).FillColor, OfficeColor.Parse((string)properties.Element(a + "solidFill")!.Element(a + "srgbClr")!.Attribute("val")!));
        Assert.Equal(binary.GetCell(last, 0).PaddingLeft!.Value.ToEmus(), (long)properties.Attribute("marL")!);
        Assert.Equal("b", (string?)properties.Attribute("anchor"));
        Assert.Equal(OfficeTextVerticalAlignment.Bottom, binary.GetCell(last, 0).VerticalAlignment);
        Assert.Equal(("1", "1"), ((string?)properties.Attribute("anchorCtr"), binary.GetCell(last, 0).Element.Child(LegacyPptXml.A, "tcPr").Attribute("anchorCtr")));
        // The shapes have no color for a link of its own, and the line keeps what the edit doesn't touch.
        Assert.DoesNotContain(after.Descendants(), element => element.Name.LocalName == "hlinkClr");
        if (originals[last][0].Element(a + "tcPr")?.Element(a + "lnB") is { } line && line.Element(a + "noFill") == null) {
            Assert.Equal(line.Elements().Skip(1).Select(part => part.ToString()), properties.Element(a + "lnB")!.Elements().Skip(1).Select(part => part.ToString()));
        }
        Assert.Equal(Border(binary.GetCell(last, 0), "lnB"), (string)properties.Element(a + "lnB")!.Attribute("w")! + " "
            + (string)properties.Element(a + "lnB")!.Element(a + "solidFill")!.Element(a + "srgbClr")!.Attribute("val")!);
        Assert.NotNull(cells[last][1].Element(a + "tcPr")!.Element(a + "lnR")!.Element(a + "noFill"));
        for (int row = 0; row <= last; row++) {
            for (int column = 0; column < cells[row].Length; column++) {
                Assert.Equal(binary.GetCell(row, column).Text, string.Concat(cells[row][column].Descendants(a + "t").Select(text => text.Value)));
                if (row != last) Assert.Equal(originals[row][column].ToString(), cells[row][column].ToString());
            }
        }
        Assert.Equal("0", (string?)cells[last][0].Descendants(a + "rPr").First().Attribute("b"));
        string link = after.Descendants(a + "hlinkClick").Single().Attributes().Single(attribute => attribute.Name.LocalName == "id").Value;
        XElement relationship = TableCopy(saved, "drs/_rels/e2oDoc.xml.rels").Elements().Single();
        Assert.Equal((link, "https://example.com/guide", "External"),
            ((string)relationship.Attribute("Id")!, (string)relationship.Attribute("Target")!, (string)relationship.Attribute("TargetMode")!));
        Assert.Equal(before.Descendants(a + "tableStyleId").Single().Value, after.Descendants(a + "tableStyleId").Single().Value);
        XElement frame = after.Elements().Single(element => element.Name.LocalName == "xfrm");
        Assert.Equal(binary.Left.ToPoints(), (long)frame.Element(a + "off")!.Attribute("x")! / 12700D, 0.2);
        Assert.Equal(binary.Width.ToPoints(), (long)frame.Element(a + "ext")!.Attribute("cx")! / 12700D, 0.2);
        Assert.Equal(binary.Columns.Select(column => Math.Round(column.Width!.Value.ToPoints())),
            after.Descendants(a + "gridCol").Select(column => Math.Round((long)column.Attribute("w")! / 12700D)));

        XElement[][] Cells(XElement copy) => copy.Descendants(a + "tr").Select(row => row.Elements(a + "tc").ToArray()).ToArray();
    }

    [Theory]
    [MemberData(nameof(DecksWithTables))]
    public void RowsColumnsAndMergedCellsChangeInTheShapesAndTheCopy(string[] path) {
        byte[] source = Read(path);
        using PowerPointDocument deck = Load(source);
        string[] others = Others(deck);
        PowerPointTable table = deck.Slides[0].Tables.Single();
        table.AddRowFromTemplate(table.RowCount - 1);
        table.AddRow();
        table.AddColumnFromTemplate(0, 1);
        int last = table.RowCount - 1;
        for (int row = 0; row <= last; row++) table.GetCell(row, 1).Text = "New " + row;
        table.Rows[0].Height = OfficeLength.Points(80);
        table.Columns[0].Width = OfficeLength.Points(90);
        table.MergeCells(last, 0, last, 1);
        table.GetCell(last, 0).Text = "Total";
        table.GetCell(last, 0).SetBorders(PowerPointTableCellBorders.Bottom, OfficeColor.FromRgb(192, 0, 0), OfficeLength.Points(3), OfficeStrokeDashStyle.LongDashDot);

        byte[] saved = Save(deck);

        using PowerPointDocument reloaded = Load(saved);
        PowerPointTable binary = reloaded.Slides[0].Tables.Single();
        Assert.Equal(Describe(table), Describe(binary));
        Assert.Equal(table.Columns.Select(column => Math.Round(column.Width!.Value.ToPoints())), binary.Columns.Select(column => Math.Round(column.Width!.Value.ToPoints())));
        Assert.All(Enumerable.Range(0, last + 1), row => Assert.InRange(binary.Rows[row].Height!.Value.ToPoints(), table.Rows[row].Height!.Value.ToPoints() - 0.2D, double.MaxValue));
        Assert.Equal(80D, binary.Rows[0].Height!.Value.ToPoints(), 0.2);
        Assert.Equal(binary.Rows.Sum(row => row.Height!.Value.ToPoints()), binary.Height.ToPoints(), 0.3);
        Assert.Equal("lgDashDot", binary.GetCell(last, 0).Element.Child(LegacyPptXml.A, "tcPr").Child(LegacyPptXml.A, "lnB").Child(LegacyPptXml.A, "prstDash").Attribute("val"));
        Assert.Equal(others, Others(reloaded));
        AssertShapesHaveTheirOwnIds(saved);

        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XElement copy = TableCopy(saved);
        XElement[] rows = copy.Descendants(a + "tr").ToArray();
        Assert.Equal(binary.Columns.Select(column => Math.Round(column.Width!.Value.ToPoints())), copy.Descendants(a + "gridCol").Select(column => Math.Round((long)column.Attribute("w")! / 12700D)));
        Assert.Equal(binary.Rows.Select(row => Math.Round(row.Height!.Value.ToPoints())), rows.Select(row => Math.Round((long)row.Attribute("h")! / 12700D)));
        Assert.Equal(Describe(binary), string.Join("\n", rows.Select(row => string.Join("|", row.Elements(a + "tc").Select(cell =>
            (string?)cell.Attribute("hMerge") == "1" ? "^" : string.Concat(cell.Descendants(a + "t").Select(text => text.Value)) + " " + ((string?)cell.Attribute("gridSpan") ?? "1"))))));
        Assert.Equal("lgDashDot", (string?)rows[last].Elements(a + "tc").First().Element(a + "tcPr")!.Element(a + "lnB")!.Element(a + "prstDash")!.Attribute("val"));
        // PowerPoint drops the copy, and with it the table style, when its checksum is of other row heights. An empty one is fine.
        Assert.Equal(string.Empty, (string?)TableCopy(saved, "drs/downrev.xml").Attribute("shapeCheckSum"));
        // Rows and columns have identifiers that no two of them share.
        string[] identifiers = copy.Descendants().Where(element => element.Name.LocalName is "rowId" or "colId").Select(element => element.Name.LocalName + (string)element.Attribute("val")!).ToArray();
        Assert.Equal(identifiers.Length, identifiers.Distinct().Count());

        static string Describe(PowerPointTable table) => string.Join("\n", Enumerable.Range(0, table.RowCount).Select(row => string.Join("|",
            Enumerable.Range(0, table.ColumnCount).Select(column => table.GetCell(row, column)).Select(cell => cell.IsMergedCell ? "^" : cell.Text + " " + cell.ColumnSpan))));
        static string[] Others(PowerPointDocument document) => document.Slides[0].Shapes.Where(shape => shape is not PowerPointTable)
            .Select(shape => $"{shape.Name} {shape.Left} {shape.Top} {shape.Width} {shape.Height} {(shape as PowerPointTextBox)?.Text}").ToArray();
    }

    [Fact]
    public void TheCellsThatStayKeepWhatTheyHaveWhenOthersGo() {
        using PowerPointDocument created = PowerPointDocument.Create();
        PowerPointTable table = created.AddSlide().AddTable(5, 4);
        for (int row = 0; row < 5; row++) {
            for (int column = 0; column < 4; column++) {
                PowerPointTableCell cell = table.GetCell(row, column);
                cell.Text = $"{row} {column}";
                cell.FillColor = OfficeColor.FromRgb((byte)(40 * row), (byte)(40 * column), 200);
                cell.SetBorders(PowerPointTableCellBorders.All, OfficeColor.FromRgb(90, 90, 90), OfficeLength.Points(1));
            }
        }
        table.MergeCells(3, 0, 4, 1);
        byte[] file = Save(created);
        // The cell in the second row, which goes, is the only one that says how its text fits.
        int text = file.AsSpan().IndexOf(System.Text.Encoding.Unicode.GetBytes("1 2"));
        int shape = file.AsSpan(0, text).LastIndexOf(new byte[] { 0xBF, 0x00, 0x04, 0x00, 0x04, 0x00 });
        Assert.True(shape >= 0);
        new byte[] { 0x00, 0x40, 0x00, 0x00 }.CopyTo(file, shape + 2);
        using PowerPointDocument deck = Load(file);
        PowerPointTable edited = deck.Slides[0].Tables.Single();
        Assert.True(edited.GetCell(1, 2).Element.Child(OfficeXmlNamespaces.DrawingML, "txBody").Child(OfficeXmlNamespaces.DrawingML, "bodyPr")
            .Child(OfficeXmlNamespaces.DrawingML, "noAutofit").Exists);
        edited.RemoveRow(1);
        edited.RemoveColumn(2);

        byte[] saved = Save(deck);

        using PowerPointDocument reloaded = Load(saved);
        PowerPointTable smaller = reloaded.Slides[0].Tables.Single();
        Assert.Equal((4, 3), (smaller.RowCount, smaller.ColumnCount));
        foreach ((int row, int oldRow) in new[] { (0, 0), (1, 2), (2, 3), (3, 4) }) {
            foreach ((int column, int oldColumn) in new[] { (0, 0), (1, 1), (2, 3) }) {
                PowerPointTableCell cell = smaller.GetCell(row, column);
                if (row >= 2 && column < 2) {
                    Assert.Equal((row, column) != (2, 0), cell.IsMergedCell);
                    if (cell.IsMergedCell) continue;
                }
                Assert.Equal(($"{oldRow} {oldColumn}", OfficeColor.FromRgb((byte)(40 * oldRow), (byte)(40 * oldColumn), 200)), (cell.Text, cell.FillColor!.Value));
                Assert.All(new[] { "lnL", "lnT", "lnR", "lnB" }, side => Assert.Equal("12700 5A5A5A", Border(cell, side)));
            }
        }
        Assert.Equal((2, 2), (smaller.GetCell(2, 0).RowSpan, smaller.GetCell(2, 0).ColumnSpan));
        AssertShapesHaveTheirOwnIds(saved);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AColumnUnderAMergedHeadingCanBeFormatted(bool changesRows) {
        using PowerPointDocument source = Load(Read(new[] { "DesktopLegacyOracle", "Workshop.ppt" }));
        source.Slides[0].Tables.Single().MergeCells(0, 0, 0, 1);
        using PowerPointDocument deck = Load(Save(source));
        PowerPointTable table = deck.Slides[0].Tables.Single();
        if (changesRows) {
            table.AddRowFromTemplate(1);
            table.GetCell(2, 1).Text = "New";
        }
        for (int row = 0; row < table.RowCount; row++) {
            table.GetCell(row, 1).FillColor = OfficeColor.FromRgb(192, 0, 0);
            table.GetCell(row, 1).HorizontalAlignment = OfficeAlignment.Right;
        }

        byte[] saved = Save(deck);

        using PowerPointDocument reloaded = Load(saved);
        PowerPointTable binary = reloaded.Slides[0].Tables.Single();
        Assert.True(binary.GetCell(0, 1).IsMergedCell);
        Assert.NotEqual(OfficeColor.FromRgb(192, 0, 0), binary.GetCell(0, 0).FillColor);
        Assert.All(Enumerable.Range(1, table.RowCount - 1), row => Assert.Equal((OfficeColor.FromRgb(192, 0, 0), OfficeAlignment.Right),
            (binary.GetCell(row, 1).FillColor!.Value, binary.GetCell(row, 1).HorizontalAlignment!.Value)));
        // The copy has the hidden cell too, which shows again when PowerPoint splits the heading.
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XElement hidden = TableCopy(saved).Descendants(a + "tr").First().Elements(a + "tc").Last();
        Assert.Equal(("1", "C00000", "r"), ((string?)hidden.Attribute("hMerge"), (string?)hidden.Element(a + "tcPr")!.Element(a + "solidFill")!.Element(a + "srgbClr")!.Attribute("val"),
            (string?)hidden.Descendants(a + "pPr").Single().Attribute("algn")));

        table.GetCell(0, 1).Text = "Hidden";
        Assert.Contains("still has text", Assert.Throws<OfficeConversionException>(() => Save(deck)).Message);
    }

    [Fact]
    public void ARemovedRowIsToldFromOneWithTheSameTextByItsFormat() {
        using PowerPointDocument created = PowerPointDocument.Create();
        PowerPointTable table = created.AddSlide().AddTable(3, 2);
        for (int index = 0; index < 4; index++) table.GetCell(1 + index / 2, index % 2).Text = "Same";
        table.GetCell(1, 0).PaddingLeft = OfficeLength.Points(20);
        using PowerPointDocument deck = Load(Save(created));
        uint[] ids = CellIds(Save(deck));
        deck.Slides[0].Tables.Single().RemoveRow(1);

        Assert.Equal(ids.Take(2).Concat(ids.Skip(4)), CellIds(Save(deck)));

        static uint[] CellIds(byte[] file) => LegacyPptDocument.Load(file).Slides[0].Shapes.Single(shape => shape.Table != null).Table!.Cells.Select(cell => cell.SourceShape.ShapeId).ToArray();
    }

    [Fact]
    public void AMergedRowKeepsTheColumnsOfATableWithoutBorders() {
        using PowerPointDocument created = PowerPointDocument.Create();
        created.AddSlide().AddTable(1, 2).GetCell(0, 0).Text = "Wide";
        byte[] file = Save(created);
        // Another program can leave out the lines.
        RemoveTableLines(file);
        LegacyPptDocument original = LegacyPptDocument.Load(file);
        Assert.False(original.Slides[0].Shapes.Single(shape => shape.Table != null).Table!.HasExplicitGridLines);
        using PowerPointDocument deck = Load(file);
        deck.Slides[0].Tables.Single().MergeCells(0, 0, 0, 1);

        var saved = LegacyPptDocument.Load(Save(deck)).Slides[0].Shapes.Single(shape => shape.Table != null).Table!;

        Assert.Equal(original.Slides[0].Shapes.Single(shape => shape.Table != null).Table!.ColumnWidths, saved.ColumnWidths);
        Assert.Equal(2, Assert.Single(saved.Cells).ColumnSpan);
    }

    [Fact]
    public void ABorderOfANewRowIsNotLostWhenTheCellsHaveOutlines() {
        using PowerPointDocument created = PowerPointDocument.Create();
        created.AddSlide().AddTable(2, 2).GetCell(1, 0).Text = "Last";
        byte[] file = Save(created);
        // Another program can draw the borders as outlines of the cells.
        RemoveTableLines(file);
        byte[] plain = { 0xD6, 0x01, 0x01, 0x00, 0x00, 0x00, 0xFF, 0x01, 0x00, 0x00, 0x09, 0x00 }, outlined = { 0xC0, 0x01, 0x00, 0x80, 0x00, 0x00, 0xFF, 0x01, 0x08, 0x00, 0x09, 0x00 };
        for (int at = file.AsSpan().IndexOf(plain); at >= 0; at = file.AsSpan().IndexOf(plain)) outlined.CopyTo(file, at);
        using PowerPointDocument deck = Load(file);
        PowerPointTable table = deck.Slides[0].Tables.Single();
        Assert.Equal(OfficeColor.FromRgb(0, 128, 0), table.GetCell(1, 0).BorderColor);
        table.AddRow();
        table.AddRowFromTemplate(1);
        using (PowerPointDocument reloaded = Load(Save(deck))) Assert.Equal(OfficeColor.FromRgb(0, 128, 0), reloaded.Slides[0].Tables.Single().GetCell(3, 0).BorderColor);

        table.GetCell(3, 0).SetBorders(PowerPointTableCellBorders.Bottom, OfficeColor.FromRgb(192, 0, 0), OfficeLength.Points(3));

        Assert.Contains("outlines of its cells", Assert.Throws<OfficeConversionException>(() => Save(deck)).Message);
    }

    // A line shape that readers don't know is as good as none.
    private static void RemoveTableLines(byte[] file) {
        byte[] line = { 0x42, 0x01, 0x0A, 0xF0, 0x08, 0x00, 0x00, 0x00 };
        int lines = 0;
        for (int at = file.AsSpan().IndexOf(line); at >= 0; at = file.AsSpan().IndexOf(line), lines++) {
            file[at - 6] = 0xFF;
            file[at] = 0x52;
        }
        Assert.NotEqual(0, lines);
    }

    private static void AssertShapesHaveTheirOwnIds(byte[] file) {
        uint[] ids = LegacyPptDocument.Load(file).Package.PersistObjects.Values.Select(item => Parse(item.RecordBytes)).Where(record => record.Type == Slide)
            .SelectMany(record => record.DescendantsAndSelf()).Where(record => record.Type == 0xF00A).Select(record => record.ReadUInt32(0)).ToArray();
        Assert.Equal(ids.Length, ids.Distinct().Count());
    }

    [Fact]
    public void RowsGrowWithTheirTextInTheShapesAndTheCopy() {
        byte[] source = Read(Desktop);
        using PowerPointDocument deck = Load(source);
        PowerPointTable table = deck.Slides[0].Tables.Single();
        double[] before = table.Rows.Select(row => row.Height!.Value.ToPoints()).ToArray();
        string below = table.GetCell(1, 1).Text;
        for (int line = 0; line < 6; line++) table.GetCell(0, 0).AddParagraph("Line");

        byte[] saved = Save(deck);

        using PowerPointDocument reloaded = Load(saved);
        PowerPointTable grown = reloaded.Slides[0].Tables.Single();
        double[] after = grown.Rows.Select(row => row.Height!.Value.ToPoints()).ToArray();
        // Otherwise PowerPoint shrinks the table and its letters to the height in the file.
        Assert.True(after[0] >= 7 * 18D * 1.2D);
        Assert.Equal(before[1], after[1], 0.3);
        Assert.Equal(after.Sum(), grown.Height.ToPoints(), 0.3);
        Assert.Equal(below, grown.GetCell(1, 1).Text);
        XElement copy = TableCopy(saved);
        Assert.Equal(after.Select(height => Math.Round(height)), copy.Descendants().Where(element => element.Name.LocalName == "tr").Select(row => Math.Round((long)row.Attribute("h")! / 12700D)));
        Assert.Equal(grown.Height.ToPoints(), (long)copy.Descendants().First(element => element.Name.LocalName == "ext").Attribute("cy")! / 12700D, 0.2);
        // PowerPoint leaves the copy of the table aside when a cell has one of its own that no longer matches.
        LegacyPptRecord group = LegacyPptDocument.Load(saved).Package.PersistObjects.Values.Select(item => Parse(item.RecordBytes))
            .Where(record => record.Type == Slide).SelectMany(record => record.DescendantsAndSelf())
            .First(record => record.Type == 0xF003 && record.Children.Count(child => child.Type == 0xF004) > 4);
        Assert.Single(group.DescendantsAndSelf().Where(record => record.Type == MoreShapeProperties),
            record => OfficeArtPropertyTableReader.Read(record.CopyRecordBytes(), 8, record.PayloadLength, record.Instance).Any(property => property.PropertyId == 0x03A9));
    }

    [Fact]
    public void RowsKeepTheirHeightInATableWithCoarseUnits() {
        using PowerPointDocument deck = Load(CoarseTable(Read(Desktop)));
        PowerPointTable table = deck.Slides[0].Tables.Single();
        double[] before = table.Rows.Select(row => row.Height!.Value.ToPoints()).ToArray();
        for (int line = 0; line < 6; line++) table.GetCell(0, 0).AddParagraph("Line");

        using PowerPointDocument reloaded = Load(Save(deck));

        double[] after = reloaded.Slides[0].Tables.Single().Rows.Select(row => row.Height!.Value.ToPoints()).ToArray();
        Assert.True(after[0] >= 7 * 18D * 1.2D);
        Assert.All(Enumerable.Range(1, before.Length - 1), row => Assert.Equal(before[row], after[row], 0.3));

        // Counts the height of the group in rows instead of slide units.
        static byte[] CoarseTable(byte[] file) {
            LegacyPptRecord group = LegacyPptDocument.Load(file).Package.PersistObjects.Values.Select(item => Parse(item.RecordBytes))
                .Where(record => record.Type == Slide).SelectMany(record => record.DescendantsAndSelf())
                .First(record => record.Type == 0xF003 && record.Children.Count(child => child.Type == 0xF004) > 4);
            LegacyPptRecord[] places = group.Children.SelectMany(shape => shape.Children).Where(record => record.Type is 0xF009 or ChildAnchor).ToArray();
            int[] edges = places.SelectMany(place => new[] { place.ReadInt32(4), place.ReadInt32(12) }).Distinct().OrderBy(edge => edge).ToArray();
            int position = 0;
            foreach (LegacyPptRecord place in places) {
                int found = file.AsSpan(position).IndexOf(place.CopyRecordBytes());
                Assert.True(found >= 0);
                position += found;
                foreach (int side in new[] { 4, 12 }) BitConverter.GetBytes(Array.IndexOf(edges, place.ReadInt32(side))).CopyTo(file, position + 8 + side);
                position += 24;
            }
            return file;
        }
    }

    [Fact]
    public void TheCopyOfATableStatesALinkToASlideWithItsNumber() {
        using PowerPointDocument deck = Load(Read(Desktop));
        deck.Slides[0].Tables.Single().GetCell(0, 0).Runs[0].Hyperlink = new Uri("#slide-1", UriKind.Relative);

        byte[] saved = Save(deck);

        using PowerPointDocument reloaded = Load(saved);
        Assert.Equal("#slide-1", reloaded.Slides[0].Tables.Single().GetCell(0, 0).Runs[0].Hyperlink?.OriginalString);
        // PowerPoint shows the copy instead of the cells, and writes such links in it with the number of the slide.
        XElement link = TableCopy(saved).Descendants().Single(element => element.Name.LocalName == "hlinkClick");
        Assert.Equal(("", "ppaction://hlinksldjump?num=1"),
            (link.Attributes().Single(attribute => attribute.Name.LocalName == "id").Value, (string?)link.Attribute("action")));
    }

    [Fact]
    public void AParagraphCanBeAddedToTheTextOfACell() {
        using PowerPointDocument deck = Load(Read(Desktop));
        PowerPointTableCell cell = deck.Slides[0].Tables.Single().GetCell(1, 0);
        string before = cell.Text;
        cell.AddParagraph("Added");

        using PowerPointDocument reloaded = Load(Save(deck));

        Assert.Equal(new[] { before, "Added" }, reloaded.Slides[0].Tables.Single().GetCell(1, 0).Paragraphs.Select(paragraph => paragraph.Text));
    }

    [Fact]
    public void ABorderOfOneCellLeavesTheRestOfItsLineAsItWas() {
        byte[] source = Read(Desktop);
        using PowerPointDocument deck = Load(source);
        PowerPointTable table = deck.Slides[0].Tables.Single();
        string neighbor = Border(table.GetCell(0, 1), "lnB"), other = Border(table.GetCell(0, 0), "lnT");
        table.GetCell(0, 0).SetBorders(PowerPointTableCellBorders.Bottom, OfficeColor.FromRgb(192, 0, 0), OfficeLength.Points(4));

        byte[] saved = Save(deck);

        using PowerPointDocument reloaded = Load(saved);
        PowerPointTable changed = reloaded.Slides[0].Tables.Single();
        Assert.Contains("C00000", Border(changed.GetCell(0, 0), "lnB"), StringComparison.OrdinalIgnoreCase);
        Assert.Contains("50800", Border(changed.GetCell(0, 0), "lnB"));
        Assert.Equal(neighbor, Border(changed.GetCell(0, 1), "lnB"));
        Assert.Equal(other, Border(changed.GetCell(0, 0), "lnT"));
        AssertShapesHaveTheirOwnIds(saved);
    }

    [Fact]
    public void FormattingBodyTextChangesOnlyItsStyles() {
        byte[] source = Read(Outline);
        using PowerPointDocument deck = Load(source);
        PowerPointTextRun run = FirstRun(deck);
        string text = run.Text;
        bool bold = run.Bold;
        run.Bold = !bold;

        byte[] saved = Save(deck);

        AssertOnlyChanged(source, saved, Document, TextStyle);
        using PowerPointDocument reloaded = Load(saved);
        Assert.Equal(!bold, FirstRun(reloaded).Bold);
        Assert.Equal(text, FirstRun(reloaded).Text);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ALinkCanBeSetOnBodyTextAndInACell(bool cell) {
        using PowerPointDocument deck = Load(Read(cell ? Desktop : Outline));
        PowerPointTextRun Find(PowerPointDocument document) => cell
            ? document.Slides[0].Tables.Single().GetCell(0, 0).Runs.First(run => run.Text.Length > 0) : FirstRun(document);
        var target = new Uri("https://example.com/guide");
        string text = Find(deck).Text;
        Find(deck).Hyperlink = target;

        using PowerPointDocument linked = Load(Save(deck));
        Assert.Equal(target, Find(linked).Hyperlink);
        Assert.Equal(text, Find(linked).Text);
        Find(linked).ClearHyperlink();
        using PowerPointDocument cleared = Load(Save(linked));

        Assert.Null(Find(cleared).Hyperlink);
        Assert.Equal(text, Find(cleared).Text);
    }

    [Fact]
    public void AnEditThatWouldLoseContentNamesTheSlideAndTheTable() {
        using PowerPointDocument deck = Load(Read(Desktop));
        PowerPointTable table = deck.Slides[0].Tables.Single();
        // The cells of a binary table have no place for text that a merged cell hides.
        table.MergeCells(0, 0, 0, 1, clearMergedContent: false);

        var exception = Assert.Throws<OfficeConversionException>(() =>
            deck.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));

        Assert.Contains("lide 1", exception.Message);
        Assert.Contains(table.Name!, exception.Message);
    }

    [Fact]
    public void LettersKeepTheirPlaceWhenBothEndsOfALongParagraphChange() {
        string middle = string.Concat(Enumerable.Repeat("Quarterly results ", 300));
        var map = new LegacyPptTextCorrespondence("A" + middle + "Z\rLast", "New " + middle + "end\rLast");
        Assert.True(map.IsComplete);
        for (int index = 0; index < middle.Length; index++) Assert.Equal((1 + index, true), (map.Source(4 + index), map.IsKept(4 + index)));
        Assert.False(new LegacyPptTextCorrespondence(new string('a', 20000), new string('b', 20000)).IsComplete);
    }

    [Fact]
    public void ChangedCellPropertiesAreNotHiddenAndKeepTheOthers() {
        // A gradient whose stated length leaves out the six bytes of its header, and a width that the other table states again.
        byte[] stops = { 2, 0, 2, 0, 8, 0, 1, 2, 3, 0, 0, 0, 0, 0, 4, 5, 6, 0, 0, 0, 1, 0 };
        byte[] first = new byte[] { 0x97, 0x81, 16, 0, 0, 0, 0xCB, 0x01, 0x35, 0x25, 0, 0 }.Concat(stops).ToArray();
        byte[] second = { 0xCB, 0x01, 0x35, 0x25, 0, 0, 0xFF, 0x01, 0x18, 0, 0x18, 0 };
        var patch = new LegacyPptWriter.ShapePropertyPatch();
        patch.Set(0x01CB, new LegacyPptWriter.LegacyPptWriterFoptProperty(0x01CB, 50800U));
        patch.SetFlags(0x01FF, 0x00080008U, 0x00080000U);

        IReadOnlyList<OfficeArtProperty> changed = Properties(patch.Apply(Table(0xF00B, first)));
        Assert.Equal(stops, changed.Single(property => property.PropertyId == 0x0197).CopyComplexData());
        Assert.Equal(50800U, changed.Single(property => property.PropertyId == 0x01CB).Value);
        OfficeArtProperty rest = Assert.Single(Properties(patch.Apply(Table(0xF122, second))));
        Assert.Equal((0x01FF, 0x00100010U), ((int)rest.PropertyId, rest.Value));
        Assert.Equal(new[] { (0x01CB, 50800U), (0x01FF, 0x00080000U) },
            Properties(patch.Apply(null)).Select(property => ((int)property.PropertyId, property.Value)));

        static LegacyPptRecord Table(ushort type, byte[] payload) =>
            Parse(new byte[] { 0x23, 0, (byte)type, (byte)(type >> 8), (byte)payload.Length, 0, 0, 0 }.Concat(payload).ToArray());
        static IReadOnlyList<OfficeArtProperty> Properties(byte[] record) =>
            OfficeArtPropertyTableReader.Read(record, 8, record.Length - 8, (ushort)((record[0] | record[1] << 8) >> 4));
    }

    /// <summary>Reads the Open XML copy that PowerPoint keeps with the group of a table.</summary>
    private static XElement TableCopy(byte[] file, string part = "drs/e2oDoc.xml") {
        foreach (LegacyPptRecord table in LegacyPptDocument.Load(file).Package.PersistObjects.Values.Select(item => Parse(item.RecordBytes))
            .Where(record => record.Type == Slide).SelectMany(record => record.DescendantsAndSelf()).Where(record => record.Type == MoreShapeProperties)) {
            OfficeArtProperty? copy = OfficeArtPropertyTableReader.Read(table.CopyRecordBytes(), 8, table.PayloadLength, table.Instance)
                .SingleOrDefault(property => property.PropertyId == 0x03A9);
            if (copy == null) continue;
            using var archive = new ZipArchive(new MemoryStream(copy.CopyComplexData()!));
            if (archive.GetEntry("drs/e2oDoc.xml") is not { } entry) continue;
            using Stream content = entry.Open();
            XElement frame = XElement.Load(content);
            if (!frame.Descendants().Any(element => element.Name.LocalName == "tbl")) continue;
            if (part == "drs/e2oDoc.xml") return frame;
            using Stream other = archive.GetEntry(part)!.Open();
            return XElement.Load(other);
        }
        throw new InvalidOperationException("The file has no copy of a table.");
    }

    private static PowerPointTextRun FirstRun(PowerPointDocument deck) =>
        ((PowerPointTextBox)deck.Slides[13].Shapes[1]).Paragraphs.SelectMany(paragraph => paragraph.Runs).First(run => run.Text.Trim().Length > 0);

    private static string Border(PowerPointTableCell cell, string name) {
        var line = cell.Element.Child(LegacyPptXml.A, "tcPr").Child(LegacyPptXml.A, name);
        return line.IsNone ? string.Empty : line.Attribute("w") + " " + line.Child(LegacyPptXml.A, "solidFill").Child(LegacyPptXml.A, "srgbClr").Attribute("val");
    }

    private static byte[] Read(string[] path) =>
        File.ReadAllBytes(Path.Combine(new[] { AppContext.BaseDirectory, "Documents" }.Concat(path).ToArray()));

    private static PowerPointDocument Load(byte[] bytes) => PowerPointDocument.Load(new MemoryStream(bytes, writable: false));

    private static byte[] Save(PowerPointDocument deck) => deck.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });

    private static string Formatting(PowerPointTextBox box) {
        PowerPointTextRun run = box.Paragraphs[0].Runs.First(item => item.Text.Length > 0);
        return $"{run.Bold} {run.Italic} {run.FontSize} {run.Color}";
    }

    private static void AssertOnlyChanged(byte[] source, byte[] saved, ushort persistObject, params ushort[] recordTypes) {
        LegacyPptPackage before = LegacyPptDocument.Load(source).Package;
        LegacyPptPackage after = LegacyPptDocument.Load(saved).Package;
        Assert.True(after.DocumentStream.AsSpan(0, before.DocumentStream.Length).SequenceEqual(before.DocumentStream));
        Assert.Equal(before.PersistObjects.Keys.OrderBy(id => id), after.PersistObjects.Keys.OrderBy(id => id));
        uint changed = Assert.Single(before.PersistObjects.Keys, id =>
            !before.PersistObjects[id].RecordBytes.AsSpan().SequenceEqual(after.PersistObjects[id].RecordBytes));
        LegacyPptRecord original = Parse(before.PersistObjects[changed].RecordBytes);
        Assert.Equal(persistObject, original.Type);
        var differences = new List<ushort>();
        Compare(original, Parse(after.PersistObjects[changed].RecordBytes), differences);
        Assert.NotEmpty(differences);
        Assert.All(differences, type => Assert.Contains(type, recordTypes));
    }

    private static LegacyPptRecord Parse(byte[] bytes) =>
        LegacyPptRecordReader.ReadSingle(bytes, 0, new LegacyPptImportOptions());

    private static void Compare(LegacyPptRecord before, LegacyPptRecord after, List<ushort> differences) {
        if (before.CopyRecordBytes().AsSpan().SequenceEqual(after.CopyRecordBytes())) return;
        if (before.Children.Count == 0 || before.Children.Count != after.Children.Count) {
            differences.Add(before.Type);
            return;
        }
        for (int index = 0; index < before.Children.Count; index++) {
            Compare(before.Children[index], after.Children[index], differences);
        }
    }
}
