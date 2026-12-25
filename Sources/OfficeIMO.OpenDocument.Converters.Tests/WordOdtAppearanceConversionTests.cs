using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenDocument;
using Xunit;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.OpenDocument.Converters.Tests;

public sealed class WordOdtAppearanceConversionTests {
    private static readonly XNamespace Style = OdfNamespaces.Style, Fo = OdfNamespaces.Fo, Text = OdfNamespaces.Text, Table = OdfNamespaces.Table;

    [Fact]
    public void WordStylesAndTableLayoutReachOdt() {
        using WordDocument source = WordDocument.Create();
        source.AddParagraph("Chapter").Style = WordParagraphStyle.Heading1;
        WordTable table = source.AddTable(3, 2);
        table.Rows[0].RepeatHeaderRow = true;
        for (int row = 0; row < 3; row++) for (int column = 0; column < 2; column++) table.Rows[row].Cells[column].Paragraphs[0].Text = "Cell";
        table.Rows[1].Cells[0].FillColor = OfficeColor.FromRgb(0xFF, 0xEE, 0xCC);

        OdtDocument odt = source.ConvertToOdtWithEvidence().Value;
        XDocument content = odt.Package.GetXml("content.xml"), styles = odt.Package.GetXml("styles.xml");

        string? heading = (string?)content.Descendants(Text + "h").Single().Attribute(Text + "style-name");
        XElement named = styles.Descendants(Style + "style").Single(style => (string?)style.Attribute(Style + "name") == heading);
        Assert.Equal("Heading 1", (string?)named.Attribute(Style + "display-name"));
        Assert.NotNull(named.Element(Style + "text-properties")?.Attribute(Fo + "font-size"));
        Assert.Single(content.Descendants(Table + "table-header-rows").Elements(Table + "table-row"));
        XElement[] cellStyles = content.Descendants(Style + "table-cell-properties").ToArray();
        Assert.All(cellStyles, cell => Assert.Contains("solid", (string?)cell.Attribute(Fo + "border-left")));
        Assert.Contains(cellStyles, cell => string.Equals((string?)cell.Attribute(Fo + "background-color"), "#FFEECC", StringComparison.OrdinalIgnoreCase));
        // Cells that look the same share their paragraph style.
        Assert.Single(content.Descendants(Table + "table-cell").Elements(Text + "p").Select(paragraph => (string?)paragraph.Attribute(Text + "style-name")).Distinct());
    }

    [Fact]
    public void APageBreakStaysOnItsOwnParagraphWhenOthersLookTheSame() {
        using WordDocument source = WordDocument.Create();
        for (int index = 0; index < 3; index++) {
            WordParagraph paragraph = source.AddParagraph("Paragraph " + index);
            paragraph.Alignment = OfficeAlignment.Center;
            if (index == 0) paragraph.PageBreakBefore = true;
        }

        OdtDocument odt = source.ConvertToOdtWithEvidence().Value;

        Assert.Equal(new[] { true, false, false }, odt.Paragraphs.Select(paragraph => paragraph.PageBreakBefore));
        Assert.All(odt.Paragraphs, paragraph => Assert.Equal(OfficeAlignment.Center, paragraph.Alignment));
    }

    [Fact]
    public void WordChartsAndCommentsReachOdtAndComeBack() {
        using WordDocument source = WordDocument.Create();
        source.AddParagraph("Reviewed text").AddComment("Please check", "Ann Example", "AE");
        source.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "North", "South" },
            new[] { new OfficeSeries("2025", new double[] { 12, 34 }) }), new OfficeChartOptions { Title = "Revenue" });

        OdtDocument odt = source.ConvertToOdtWithEvidence().Value;

        string description = odt.Package.GetXml("content.xml").Descendants(OdfNamespaces.Svg + "desc").Single().Value;
        Assert.Contains("North 12", description);
        using WordDocument restored = odt.ConvertToWordWithEvidence().Value;
        WordComment comment = Assert.Single(restored.Comments);
        Assert.Equal(("Please check", "Ann Example"), (comment.Text, comment.Author));
        Assert.Contains(restored.Images, image => image.AltText?.Contains("South 34", StringComparison.Ordinal) == true);
    }

    [Fact]
    public void OdtLooksLikeItsOwnDefaultsInWord() {
        OdtDocument source = OdtDocument.Create();
        OdfStyle defaults = source.Styles.GetOrCreateDefault(OdfStyleFamily.Paragraph);
        defaults.FontFamily = "Liberation Serif";
        defaults.FontSize = OfficeLength.Points(12);
        source.AddParagraph("Plain text");

        using WordDocument target = source.ConvertToWordWithEvidence().Value;
        using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(target.ToBytes()), false);
        W.DocDefaults written = package.MainDocumentPart!.StyleDefinitionsPart!.Styles!.DocDefaults!;

        Assert.Equal("Liberation Serif", written.Descendants<W.RunFonts>().Single().Ascii?.Value);
        Assert.Equal("24", written.Descendants<W.FontSize>().Single().Val?.Value);
        // Word's own template adds a text color and space after each paragraph, which the ODT does not ask for.
        Assert.Empty(written.Descendants<W.Color>());
        Assert.DoesNotContain(written.Descendants<W.SpacingBetweenLines>(), spacing => spacing.After is { Value: not "0" });
    }

    [Fact]
    public void OdtHeadingNumbersFromTheOutlineBecomeWordNumbers() {
        OdtDocument source = OdtDocument.Create();
        source.AddHeading("First", 1);
        source.AddHeading("Detail", 2);
        source.AddHeading("Second", 1);
        XElement container = source.Package.GetXml("styles.xml").Root!.Element(OdfNamespaces.Office + "styles")!;
        container.Add(new XElement(Text + "outline-style", new XAttribute(Style + "name", "Outline"),
            Level(1, 1), Level(2, 2)));
        source.Package.MarkXmlDirty("styles.xml");

        using WordDocument target = source.ConvertToWordWithEvidence().Value;

        Assert.Equal(new[] { "1", "1.1", "2" }, target.Inspect().Sections.Single().Elements.OfType<WordParagraphInfo>().Select(paragraph => paragraph.ListMarker));
        Assert.All(target.Paragraphs, paragraph => Assert.StartsWith("Heading", paragraph.StyleId));

        static XElement Level(int level, int shown) => new(Text + "outline-level-style", new XAttribute(Text + "level", level),
            new XAttribute(Style + "num-format", "1"), new XAttribute(Text + "display-levels", shown));
    }

    [Fact]
    public void BulletsOfInnerLevelsKeepTheirSign() {
        using WordDocument source = WordDocument.Create();
        WordList list = source.AddList(WordListStyle.Bulleted);
        list.AddItem("Outer");
        list.AddItem("Inner", 1);
        list.Numbering.Levels.Single(level => level.LevelIndex == 1).LevelText = "\u2022";

        using WordDocument restored = source.ConvertToOdtWithEvidence().Value.ConvertToWordWithEvidence().Value;

        Assert.Equal(new[] { "\u2022", "\u2022" }, restored.Inspect().Sections.Single().Elements.OfType<WordParagraphInfo>().Select(paragraph => paragraph.ListMarker));
    }

    [Fact]
    public void OdtTableFormattingReachesWord() {
        OdtDocument source = OdtDocument.Create();
        OdtTable table = source.AddTable(2, 2);
        table.Cell(0, 0).AddParagraph("Cell");
        OdfStyle style = source.Styles.CreateAutomatic(OdfStyleFamily.TableCell, "cell");
        XName properties = Style + "table-cell-properties";
        style.SetProperty(properties, Fo + "border", "1pt solid #ff0000");
        style.SetProperty(properties, Fo + "background-color", "#ffeecc");
        style.SetProperty(properties, Style + "vertical-align", "middle");
        XElement cell = source.Package.GetXml("content.xml").Descendants(Table + "table-cell").First();
        cell.SetAttributeValue(Table + "style-name", style.Name);
        source.Package.MarkXmlDirty("content.xml");

        using WordDocument target = source.ConvertToWordWithEvidence().Value;
        using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(target.ToBytes()), false);
        W.TableCellProperties written = package.MainDocumentPart!.Document!.Descendants<W.TableCell>().First().TableCellProperties!;

        Assert.Equal("FF0000", written.TableCellBorders?.TopBorder?.Color?.Value?.ToUpperInvariant());
        Assert.Equal("FFEECC", written.Shading?.Fill?.Value?.ToUpperInvariant());
        Assert.Equal(W.TableVerticalAlignmentValues.Center, written.TableCellVerticalAlignment?.Val?.Value);
        Assert.Empty(target.ValidateDocument());
    }
}
