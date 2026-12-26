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
    public void AStyleThatTurnsOffStrikeAndCapitalsConvertsOnEmptyParagraphsAndLinks() {
        OdtDocument source = OdtDocument.Create();
        source.AddParagraph("Text");
        source.AddParagraph("");
        source.AddParagraph("").AddHyperlink("Link", "https://example.com/");
        OdfStyle plain = source.Styles.CreateAutomatic(OdfStyleFamily.Paragraph);
        plain.Element.Add(new XElement(Style + "text-properties", new XAttribute(Style + "text-line-through-style", "none"),
            new XAttribute(Fo + "text-transform", "none"), new XAttribute(Fo + "font-variant", "normal")));
        foreach (XElement paragraph in source.GetXml("content.xml").Descendants(Text + "p")) paragraph.SetAttributeValue(Text + "style-name", plain.Name);
        source.Package.MarkXmlDirty("content.xml");

        using WordDocument word = source.ConvertToWordWithEvidence().Value;

        Assert.Empty(word.ValidateDocument());
        Assert.Equal(new[] { "Text", "Link" }, word.Paragraphs.Select(paragraph => paragraph.Text).Where(text => text.Length > 0));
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
    public void AFieldResultWithSeveralFormatsIsReported() {
        using WordDocument source = WordDocument.Create();
        source.AddParagraph().Edit(xml => xml.Append(new W.SimpleField(
            new W.Run(new W.Text("May ") { Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve }),
            new W.Run(new W.RunProperties(new W.Bold()), new W.Text("2026"))) { Instruction = " DATE " }));

        Assert.Contains(source.ConvertToOdtWithEvidence().Report.Mappings, mapping => mapping.Feature == "fields" && mapping.Status == OdfConversionMappingStatus.Approximated);
        Assert.Throws<OdfConversionLossException>(() => source.ConvertToOdtWithEvidence(new WordOdtExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
    }

    [Fact]
    public void AFieldResultWithATabKeepsItsOrder() {
        using WordDocument source = WordDocument.Create();
        source.AddParagraph().Edit(xml => xml.Append(
            new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.Begin, FieldLock = true }),
            new W.Run(new W.FieldCode(" PAGE ")),
            new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.Separate }),
            new W.Run(new W.Text("1")), new W.Run(new W.TabChar()), new W.Run(new W.Text("2")),
            new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.End })));

        OdfConversionResult<OdtDocument> result = source.ConvertToOdtWithEvidence();

        Assert.Equal("1\t2", Assert.Single(result.Value.Paragraphs).Text);
        Assert.Contains(result.Report.Mappings, mapping => mapping.Feature == "fields" && mapping.Status == OdfConversionMappingStatus.Unsupported);
    }

    [Fact]
    public void WordStyleRulesThatOdfLacksAreResolved() {
        using var stream = new MemoryStream();
        using (WordDocument source = WordDocument.Create()) {
            source.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text = "Cell";
            source.AddParagraph("Turned");
            source.Save(stream);
        }
        using (WordprocessingDocument package = WordprocessingDocument.Open(stream, true)) {
            W.Styles styles = package.MainDocumentPart!.StyleDefinitionsPart!.Styles!;
            styles.Append(new W.Style(new W.StyleName { Val = "Bold Table" }, new W.StyleRunProperties(new W.Bold())) { Type = W.StyleValues.Table, StyleId = "BoldTable", CustomStyle = true });
            styles.Append(new W.Style(new W.StyleName { Val = "Strong Line" }, new W.StyleRunProperties(new W.Bold())) { Type = W.StyleValues.Paragraph, StyleId = "StrongLine", CustomStyle = true });
            styles.Append(new W.Style(new W.StyleName { Val = "From Right" }, new W.StyleParagraphProperties(new W.BiDi(), new W.Justification { Val = W.JustificationValues.Left })) { Type = W.StyleValues.Paragraph, StyleId = "FromRight", CustomStyle = true });
            W.Body body = package.MainDocumentPart.Document!.Body!;
            body.Descendants<W.TableStyle>().Single().Val = "BoldTable";
            Find("Cell").ParagraphProperties = new W.ParagraphProperties(new W.ParagraphStyleId { Val = "StrongLine" });
            Find("Turned").ParagraphProperties = new W.ParagraphProperties(new W.ParagraphStyleId { Val = "FromRight" }, new W.BiDi { Val = false });

            W.Paragraph Find(string text) => body.Descendants<W.Paragraph>().Single(paragraph => paragraph.InnerText == text);
        }
        stream.Position = 0;
        using WordDocument loaded = WordDocument.Load(stream);

        OdtDocument odt = loaded.ConvertToOdtWithEvidence().Value;

        // Bold in the table style and in the paragraph style is not bold in Word.
        XDocument content = odt.Package.GetXml("content.xml");
        string? cell = (string?)content.Descendants(Table + "table-cell").Elements(Text + "p").Single().Attribute(Text + "style-name");
        Assert.Equal("normal", (string?)content.Descendants(Style + "style").Single(style => (string?)style.Attribute(Style + "name") == cell)
            .Element(Style + "text-properties")?.Attribute(Fo + "font-weight"));
        Assert.Equal(OfficeAlignment.Left, odt.Paragraphs.Single(paragraph => paragraph.Text == "Turned").Alignment);
    }

    [Fact]
    public void AnOdtStyleCanTurnOffWhatItsParentShows() {
        OdtDocument source = OdtDocument.Create();
        source.Styles.CreateNamed("Normal", OdfStyleFamily.Paragraph).GetProperties(Style + "paragraph-properties").SetAttributeValue(Fo + "border", "1pt solid #0000ff");
        source.AddParagraph("Own").StyleName = "Normal";
        source.Styles.CreateNamed("Box", OdfStyleFamily.Paragraph).GetProperties(Style + "paragraph-properties").SetAttributeValue(Fo + "border", "1pt solid #ff0000");
        OdfStyle open = source.Styles.CreateAutomatic(OdfStyleFamily.Paragraph, "P", "Box");
        open.GetProperties(Style + "paragraph-properties").SetAttributeValue(Fo + "border", "none");
        source.AddParagraph("Framed").StyleName = "Box";
        source.AddParagraph("Open").StyleName = open.Name;
        source.AddParagraph("Plain");

        using WordDocument target = source.ConvertToWordWithEvidence().Value;
        using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(target.ToBytes()), false);

        W.Paragraph[] paragraphs = package.MainDocumentPart!.Document!.Descendants<W.Paragraph>().ToArray();
        Assert.All(paragraphs.Single(paragraph => paragraph.InnerText == "Open").Descendants<W.ParagraphBorders>().Single().Elements<W.BorderType>(),
            border => Assert.Equal(W.BorderValues.Nil, border.Val!.Value));
        Assert.Single(paragraphs.Single(paragraph => paragraph.InnerText == "Own").Descendants<W.ParagraphBorders>());
        // Text without a style does not take the frame of a style that is only called Normal.
        Assert.Empty(package.MainDocumentPart.StyleDefinitionsPart!.Styles!.Elements<W.Style>().Single(style => style.StyleId == "Normal").Descendants<W.ParagraphBorders>());
    }

    [Fact]
    public void OdtTextCanTurnOffTheFormattingOfItsStyle() {
        OdtDocument source = OdtDocument.Create();
        OdfStyle loud = source.Styles.CreateNamed("Loud", OdfStyleFamily.Paragraph);
        Write(loud, "solid", "uppercase", "small-caps", "#ffee00");
        OdfStyle quiet = source.Styles.CreateAutomatic(OdfStyleFamily.Paragraph, "P", "Loud");
        Write(quiet, "none", "none", "normal", "transparent");
        source.AddParagraph("Quiet").StyleName = quiet.Name;

        using WordDocument target = source.ConvertToWordWithEvidence().Value;

        WordParagraph text = target.Paragraphs.Single(paragraph => paragraph.Text == "Quiet");
        Assert.False(text.EffectiveFormatting.Underline);
        Assert.False(text.EffectiveFormatting.Strikethrough);
        Assert.Equal(OfficeCapitalization.None, text.EffectiveFormatting.Capitalization);
        using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(target.ToBytes()), false);
        Assert.Equal("auto", package.MainDocumentPart!.Document!.Descendants<W.ParagraphProperties>().Single(properties => properties.Shading != null).Shading!.Fill?.Value);

        static void Write(OdfStyle style, string line, string letters, string variant, string background) {
            XElement text = style.GetProperties(Style + "text-properties");
            text.SetAttributeValue(Style + "text-underline-style", line);
            text.SetAttributeValue(Style + "text-line-through-style", line);
            text.SetAttributeValue(Fo + "text-transform", letters);
            text.SetAttributeValue(Fo + "font-variant", variant);
            style.GetProperties(Style + "paragraph-properties").SetAttributeValue(Fo + "background-color", background);
        }
    }

    [Fact]
    public void AMergedTitleRowKeepsTheColumnWidthsOfAnOdtTable() {
        OdtDocument source = OdtDocument.Create();
        OdtTable table = source.AddTable(2, 2);
        XElement[] plain = table.Element.Elements(Table + "table-column").ToArray();
        plain[0].AddBeforeSelf(Column("72pt"), Column("144pt"));
        foreach (XElement column in plain) column.Remove();
        OdfStyle layout = source.Styles.CreateAutomatic(OdfStyleFamily.Table, "T");
        layout.GetProperties(Style + "table-properties").SetAttributeValue(Table + "align", "left");
        layout.GetProperties(Style + "table-properties").SetAttributeValue(Style + "width", "216pt");
        table.Element.SetAttributeValue(Table + "style-name", layout.Name);
        table.MergeCells(0, 0, 1, 2);

        using WordDocument target = source.ConvertToWordWithEvidence().Value;
        using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(target.ToBytes()), false);

        Assert.Equal(new[] { "1440", "2880" }, package.MainDocumentPart!.Document!.Descendants<W.GridColumn>().Select(column => column.Width!.Value!));

        XElement Column(string width) {
            OdfStyle style = source.Styles.CreateAutomatic(OdfStyleFamily.TableColumn, "C");
            style.GetProperties(Style + "table-column-properties").SetAttributeValue(Style + "column-width", width);
            return new XElement(Table + "table-column", new XAttribute(Table + "style-name", style.Name));
        }
    }

    [Fact]
    public void StrikethroughAndCapitalsOfTwoStylesCancelEachOtherInOdt() {
        using var stream = new MemoryStream();
        using (WordDocument source = WordDocument.Create()) {
            source.AddParagraph("Plain");
            source.Save(stream);
        }
        using (WordprocessingDocument package = WordprocessingDocument.Open(stream, true)) {
            W.Styles styles = package.MainDocumentPart!.StyleDefinitionsPart!.Styles!;
            styles.Append(new W.Style(new W.StyleName { Val = "Struck" }, new W.StyleRunProperties(new W.Caps(), new W.Strike())) { Type = W.StyleValues.Paragraph, StyleId = "Struck", CustomStyle = true });
            styles.Append(new W.Style(new W.StyleName { Val = "Struck Text" }, new W.StyleRunProperties(new W.Caps(), new W.Strike())) { Type = W.StyleValues.Character, StyleId = "StruckText", CustomStyle = true });
            W.Paragraph paragraph = package.MainDocumentPart.Document!.Descendants<W.Paragraph>().First(item => item.InnerText == "Plain");
            paragraph.ParagraphProperties = new W.ParagraphProperties(new W.ParagraphStyleId { Val = "Struck" });
            paragraph.Descendants<W.Run>().Single().RunProperties = new W.RunProperties(new W.RunStyle { Val = "StruckText" });
        }
        stream.Position = 0;
        using WordDocument loaded = WordDocument.Load(stream);

        OdtSpan span = Assert.Single(loaded.ConvertToOdtWithEvidence().Value.Paragraphs.Single(paragraph => paragraph.Text == "Plain").Spans);

        Assert.False(span.Strikethrough);
        Assert.Equal(OfficeTextCase.None, span.TextCase);
    }

    [Fact]
    public void AnOdtStyleReplacesTheTabStopsOfItsParent() {
        OdtDocument source = OdtDocument.Create();
        OdfStyle parent = source.Styles.CreateNamed("Columns", OdfStyleFamily.Paragraph);
        XName properties = Style + "paragraph-properties";
        parent.GetProperties(properties).Add(new XElement(Style + "tab-stops", Stop("72pt"), Stop("144pt")));
        OdfStyle replaced = source.Styles.CreateAutomatic(OdfStyleFamily.Paragraph, "P", "Columns");
        replaced.GetProperties(properties).Add(new XElement(Style + "tab-stops", Stop("144pt"), Stop("216pt")));
        OdfStyle emptied = source.Styles.CreateAutomatic(OdfStyleFamily.Paragraph, "P", "Columns");
        emptied.GetProperties(properties).Add(new XElement(Style + "tab-stops"));
        source.AddParagraph("Replaced").StyleName = replaced.Name;
        source.AddParagraph("Emptied").StyleName = emptied.Name;

        using WordDocument target = source.ConvertToWordWithEvidence().Value;
        using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(target.ToBytes()), false);

        Assert.Equal(new[] { "clear 1440", "left 2880", "left 4320" }, Tabs("Replaced"));
        Assert.Equal(new[] { "clear 1440", "clear 2880" }, Tabs("Emptied"));

        static XElement Stop(string position) => new(Style + "tab-stop", new XAttribute(Style + "position", position));
        string[] Tabs(string text) => package.MainDocumentPart!.Document!.Descendants<W.Paragraph>().Single(paragraph => paragraph.InnerText == text)
            .Descendants<W.TabStop>().OrderBy(tab => tab.Position!.Value).Select(tab => tab.Val!.InnerText + " " + tab.Position!.Value).ToArray();
    }

    [Fact]
    public void ASymbolBulletUsesTheFontItsDeclarationNames() {
        OdtDocument source = OdtDocument.Create();
        source.AddList(false).AddItem("Item");
        XDocument content = source.Package.GetXml("content.xml");
        XElement level = content.Descendants(Text + "list-level-style-bullet").First();
        level.SetAttributeValue(Text + "bullet-char", "\uF0A7");
        level.Elements(Style + "text-properties").Remove();
        level.Add(new XElement(Style + "text-properties", new XAttribute(Style + "font-name", "BulletFont")));
        XElement declarations = content.Root!.Element(OdfNamespaces.Office + "font-face-decls") ?? new XElement(OdfNamespaces.Office + "font-face-decls");
        if (declarations.Parent == null) content.Root.AddFirst(declarations);
        declarations.Add(new XElement(Style + "font-face", new XAttribute(Style + "name", "BulletFont"), new XAttribute(OdfNamespaces.Svg + "font-family", "Wingdings")));
        source.Package.MarkXmlDirty("content.xml");

        using WordDocument target = source.ConvertToWordWithEvidence().Value;
        using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(target.ToBytes()), false);

        Assert.Contains(package.MainDocumentPart!.NumberingDefinitionsPart!.Numbering!.Descendants<W.Level>(), item =>
            item.LevelText?.Val?.Value == "\uF0A7" && item.Descendants<W.RunFonts>().Single().Ascii?.Value == "Wingdings");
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
