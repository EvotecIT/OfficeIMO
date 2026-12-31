using System.Xml.Linq;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenDocument;
using OfficeIMO.OpenDocument;
using Xunit;

namespace OfficeIMO.OpenDocument.Converters.Tests;

public sealed class SpreadsheetCellLayoutConversionTests {
    [Fact]
    public void PaintedRowPaddingBecomesTheFormatOfTheRow() {
        OdsDocument source = OdsDocument.Create();
        XElement styles = source.GetXml("styles.xml").Root!.Element(OdfNamespaces.Office + "styles")!;
        styles.Add(new XElement(OdfNamespaces.Style + "default-style",
            new XAttribute(OdfNamespaces.Style + "family", "table-cell"),
            new XElement(OdfNamespaces.Style + "table-cell-properties",
                new XAttribute(OdfNamespaces.Fo + "background-color", "#FFFF00"))));
        source.Package.MarkXmlDirty("styles.xml");
        OdfStyle fontOnly = source.Styles.CreateAutomatic(OdfStyleFamily.TableCell);
        fontOnly.Element.Add(new XElement(OdfNamespaces.Style + "text-properties",
            new XAttribute(OdfNamespaces.Fo + "color", "#FF0000")));
        OdsSheet sheet = source.AddSheet("Data");
        sheet.Cell(0, 0).Text("Value");
        sheet.Cell(0, 2).StyleName = fontOnly.Name;
        XElement padding = source.GetXml("content.xml").Descendants(OdfNamespaces.Table + "table-cell").Last();
        padding.SetAttributeValue(OdfNamespaces.Table + "number-columns-repeated", 1022);
        source.Package.MarkXmlDirty("content.xml");

        OdfConversionResult<ExcelDocument> result = source.ConvertToExcelWithEvidence();
        using ExcelDocument output = result.Value;

        ExcelRowInfo row = Assert.Single(output.Sheets.Single().GetRowDefinitions(), item => item.Index == 1);
        Assert.True(row.CustomFormat);
        // The unstyled cell between the value and the padding has a cell of its own, so it does not take the format of the row.
        Assert.Equal(new[] { 1, 2 }, output.Inspect().Worksheets.Single().Cells.Where(cell => cell.Row == 1).Select(cell => cell.Column));
        Assert.Empty(output.ValidateDocument());
        Assert.DoesNotContain(result.Report.Mappings, mapping => mapping.Feature == "blank-cell-tail-styles");
    }

    [Fact]
    public void UnstyledCellsBeforePaintedPaddingDoNotTakeItsFill() {
        using ExcelDocument output = PaintedPaddingAfterUnstyledCells(1).ConvertToExcelWithEvidence().Value;
        using var saved = new MemoryStream();
        output.Save(saved);
        saved.Position = 0;
        using ExcelDocument reopened = ExcelDocument.Load(saved);

        ExcelSheet sheet = reopened.Sheets.Single();
        Assert.True(Assert.Single(sheet.GetRowDefinitions(), item => item.Index == 1).CustomFormat);
        Assert.Null(sheet.GetCellStyle(1, 1).FillColorArgb);
        Assert.Null(sheet.GetCellStyle(1, 2).FillColorArgb);
    }

    [Fact]
    public void EmptyCellsBeforePaintedPaddingCountTowardsTheCellLimit() {
        OdfConversionResult<ExcelDocument> result = PaintedPaddingAfterUnstyledCells(3).ConvertToExcelWithEvidence(
            new OdsExcelExportOptions { MaxCells = 4 });
        using ExcelDocument output = result.Value;

        Assert.InRange(output.Inspect().Worksheets.Single().Cells.Count, 1, 4);
        Assert.Contains(result.Report.Mappings, mapping => mapping.Feature == "expansion-limits");
    }

    [Fact]
    public void ACellRemovedForTheRowFormatDoesNotCountTowardsTheCellLimit() {
        OdfConversionResult<ExcelDocument> result = PaintedPaddingAfterUnstyledCells(2).ConvertToExcelWithEvidence(
            new OdsExcelExportOptions { MaxCells = 5 });
        using ExcelDocument output = result.Value;

        // Each row keeps the text in A and an empty B. The padding cell needs room only while its row is written.
        Assert.Equal(4, output.Inspect().Worksheets.Single().Cells.Count);
        Assert.DoesNotContain(result.Report.Mappings, mapping => mapping.Feature == "expansion-limits");
    }

    [Theory]
    [InlineData("text")]
    [InlineData("merge")]
    [InlineData("print range")]
    public void PaintedPaddingKeepsItsCellsAcrossTheUsedColumns(string user) {
        OdsDocument source = PaintedPaddingAfterUnstyledCells(1);
        OdsSheet data = source.Sheets.Single();
        if (user == "text") data.Cell(1, 3).Text("D2");
        else if (user == "merge") { data.Cell(1, 0).Text("A2:D2"); data.MergeCells(1, 0, 1, 4); }
        else data.PrintRanges = "Data.D1:Data.A1";

        using ExcelDocument output = source.ConvertToExcelWithEvidence().Value;

        // The PDF of the workbook shows the fill of cells, so C1 and D1 keep theirs when column D is used.
        Assert.Equal(new[] { 1, 2, 3, 4 }, output.Inspect().Worksheets.Single().Cells.Where(cell => cell.Row == 1).Select(cell => cell.Column));
        Assert.NotNull(output.Sheets.Single().GetCellStyle(1, 4).FillColorArgb);
    }

    [Fact]
    public void ASinglePaintedCellFarToTheRightStaysACell() {
        OdsDocument source = OdsDocument.Create();
        OdfStyle red = source.Styles.CreateAutomatic(OdfStyleFamily.TableCell);
        red.Element.Add(new XElement(OdfNamespaces.Style + "table-cell-properties",
            new XAttribute(OdfNamespaces.Fo + "background-color", "#FF0000")));
        OdsSheet sheet = source.AddSheet("Data");
        sheet.Cell(0, 0).Text("Value");
        sheet.Cell(0, 1023).StyleName = red.Name;

        using ExcelDocument output = source.ConvertToExcelWithEvidence().Value;

        Assert.Equal(new[] { 1, 1024 }, output.Inspect().Worksheets.Single().Cells.Select(cell => cell.Column));
        Assert.DoesNotContain(output.Sheets.Single().GetRowDefinitions(), row => row.CustomFormat);
    }

    [Fact]
    public void PaintedBlankRowsBetweenDataKeepTheirFormatFarDownTheSheet() {
        OdsDocument source = PaintedPaddingAfterUnstyledCells(4);
        XElement[] rows = source.GetXml("content.xml").Descendants(OdfNamespaces.Table + "table-row").ToArray();
        rows[0].SetAttributeValue(OdfNamespaces.Table + "number-rows-repeated", 31_998);
        rows[0].Elements().Skip(1).Remove();
        foreach (XElement blank in new[] { rows[1], rows[3] }) {
            blank.SetAttributeValue(OdfNamespaces.Table + "number-rows-repeated", 2);
            blank.Elements().First().ReplaceWith(new XElement(OdfNamespaces.Table + "table-cell"));
        }
        source.Package.MarkXmlDirty("content.xml");

        OdfConversionResult<ExcelDocument> result = source.ConvertToExcelWithEvidence();
        using ExcelDocument output = result.Value;

        // Rows 31,999 and 32,000 are followed by text in row 32,001. The two rows below that text are padding.
        Assert.Equal(new[] { 31_999, 32_000, 32_001 }, output.Sheets.Single().GetRowDefinitions().Where(row => row.CustomFormat).Select(row => row.Index));
        Assert.Equal(2, Assert.Single(result.Report.Mappings, mapping => mapping.Feature == "blank-row-tail-styles").Count);
    }

    [Fact]
    public void PaintedBlankRowsInsideAPrintRangeKeepTheirCells() {
        OdsDocument source = PaintedPaddingAfterUnstyledCells(2);
        XElement padding = source.GetXml("content.xml").Descendants(OdfNamespaces.Table + "table-row").Last();
        padding.SetAttributeValue(OdfNamespaces.Table + "number-rows-repeated", 1_048_575);
        padding.Elements().First().ReplaceWith(new XElement(OdfNamespaces.Table + "table-cell"));
        source.Package.MarkXmlDirty("content.xml");
        source.Sheets.Single().PrintRanges = "Data.A1:Data.D3";

        OdfConversionResult<ExcelDocument> result = source.ConvertToExcelWithEvidence();
        using ExcelDocument output = result.Value;

        Assert.NotNull(output.Sheets.Single().GetCellStyle(3, 4).FillColorArgb);
        Assert.Equal(3, output.Inspect().Worksheets.Single().Cells.Max(cell => cell.Row));
        Assert.Equal(1_048_573, Assert.Single(result.Report.Mappings, mapping => mapping.Feature == "blank-row-tail-styles").Count);
    }

    // A1 has text, B1 is blank without a style, and a red fill runs from C1 to the sheet edge.
    private static OdsDocument PaintedPaddingAfterUnstyledCells(int rows) {
        OdsDocument source = OdsDocument.Create();
        OdfStyle red = source.Styles.CreateAutomatic(OdfStyleFamily.TableCell);
        red.Element.Add(new XElement(OdfNamespaces.Style + "table-cell-properties",
            new XAttribute(OdfNamespaces.Fo + "background-color", "#FF0000")));
        OdsSheet sheet = source.AddSheet("Data");
        for (int row = 0; row < rows; row++) {
            sheet.Cell(row, 0).Text("Value");
            sheet.Cell(row, 2).StyleName = red.Name;
        }
        foreach (XElement row in source.GetXml("content.xml").Descendants(OdfNamespaces.Table + "table-row"))
            row.Elements(OdfNamespaces.Table + "table-cell").Last().SetAttributeValue(OdfNamespaces.Table + "number-columns-repeated", 16382);
        source.Package.MarkXmlDirty("content.xml");
        return source;
    }

    [Fact]
    public void TablesThatShareANameBecomeSeparateSheets() {
        OdsDocument source = OdsDocument.Create();
        source.AddSheet("Scenario1").Cell(0, 0).Text("First");
        source.AddSheet("Other").Cell(0, 0).Text("Second");
        source.GetXml("content.xml").Descendants(OdfNamespaces.Table + "table").Last().SetAttributeValue(OdfNamespaces.Table + "name", "Scenario1");
        source.MarkPartDirty("content.xml");

        using ExcelDocument output = source.ConvertToExcelWithEvidence().Value;

        Assert.Equal(new object?[] { "First", "Second" }, output.Inspect().Worksheets.Select(sheet => sheet.Cells.Single().Value));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RepeatedColumnRunsKeepTheirWidthAcrossTheWholeSheet(bool hidden) {
        // A column limit stops the converter from using one default width, so the wide run is written column by column.
        OdsDocument source = OdsDocument.Create();
        OdsSheet sheet = source.AddSheet("Layout");
        sheet.Column(0).Width = OfficeLength.Centimeters(1);
        sheet.Column(1).Width = OfficeLength.Centimeters(4);
        sheet.Column(1).Hidden = hidden;
        XElement wide = sheet.Element.Elements(OdfNamespaces.Table + "table-column").Last();
        wide.SetAttributeValue(OdfNamespaces.Table + "number-columns-repeated", 16_382);
        source.MarkPartDirty("content.xml");

        using ExcelDocument output = source.ConvertToExcelWithEvidence(new OdsExcelExportOptions { MaxColumns = 16_383 }).Value;

        IReadOnlyList<ExcelColumnInfo> columns = output.Sheets.Single().GetColumnDefinitions();
        ExcelColumnInfo last = Assert.Single(columns, column => column.EndIndex == 16_383);
        ExcelColumnInfo second = Assert.Single(columns, column => column.StartIndex <= 2 && column.EndIndex >= 2);
        Assert.Equal(second.Width, last.Width);
        Assert.Equal(hidden, last.Hidden);
    }

    [Fact]
    public void ZeroWidthColumnDoesNotTakeTheDefaultWidth() {
        OdsDocument source = OdsDocument.Create();
        OdsSheet sheet = source.AddSheet("Layout");
        sheet.Column(0).Width = OfficeLength.Centimeters(1);
        sheet.Column(1).Width = OfficeLength.Zero;

        using ExcelDocument output = source.ConvertToExcelWithEvidence().Value;

        ExcelColumnInfo column = Assert.Single(output.Sheets.Single().GetColumnDefinitions(), item => item.StartIndex <= 2 && item.EndIndex >= 2);
        Assert.Null(column.Width);
    }

    [Fact]
    public void RepeatedHiddenRowsRespectIndividualLayoutBudget() {
        OdsDocument source = OdsDocument.Create();
        OdsSheet sheet = source.AddSheet("Layout");
        sheet.Row(0).Hidden = true;
        XElement row = sheet.Element.Descendants(OdfNamespaces.Table + "table-row").Single();
        row.SetAttributeValue(OdfNamespaces.Table + "number-rows-repeated", 6);
        source.MarkPartDirty("content.xml");

        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence(
            new OdsExcelExportOptions { MaxRowLayoutRows = 2 });
        using ExcelDocument target = conversion.Value;
        Assert.Equal(new[] { 1, 2 }, target.Inspect().Worksheets.Single().Rows
            .Where(item => item.Hidden).Select(item => item.Index));
        Assert.Contains(conversion.Report.ForFeature("expansion-limits"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Skipped);
    }

    [Fact]
    public void ExcelBordersReachOdsAndComeBackAroundMergedCellsToo() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Borders");
        sheet.Cell(1, 1).Value("Double").Border(ExcelCellBorders.Bottom, ExcelBorderStyle.Double, OfficeColor.Red);
        sheet.Cell(1, 2).Value("Dashed").Border(ExcelCellBorders.Left, ExcelBorderStyle.MediumDashed);
        sheet.Range("A3:B4").Border(ExcelBorderStyle.Thin);
        sheet.Range("A3:B4").Merge();

        OdfConversionResult<OdsDocument> toOds = source.ConvertToOdsWithEvidence();
        Assert.Empty(toOds.Report.ForFeature("cell-format-details"));
        OdsDocument reopened = OdsDocument.Load(new MemoryStream(toOds.Value.ToBytes()));
        Assert.True(reopened.Validate().IsValid);
        using ExcelDocument back = reopened.ConvertToExcelWithEvidence().Value;

        ExcelCellBorderInfo first = Border(1, 1);
        Assert.Equal(("double", OfficeColor.Red), (first.Bottom!.Style, first.Bottom.Color!.Value));
        Assert.Null(first.Left?.Style);
        Assert.Equal("mediumDashed", Border(1, 2).Left!.Style, ignoreCase: true);
        Assert.Equal(new[] { "thin", "thin", "thin", "thin" }, new[] { Border(3, 1).Left, Border(3, 1).Top, Border(3, 2).Right, Border(4, 1).Bottom }.Select(static side => side!.Style));

        ExcelCellBorderInfo Border(int row, int column) => back.Sheets[0].Cell(row, column).GetStyle().Border!;
    }

    [Fact]
    public void ExcelAlignmentAndWrapRoundTripThroughOdsCellStyle() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Layout");
        sheet.Cell(1, 1).Value("Wrapped text");
        sheet.Cell(1, 1).HorizontalAlignment(ExcelHorizontalAlignment.Right);
        sheet.Cell(1, 1).VerticalAlignment(ExcelVerticalAlignment.Center);
        sheet.Cell(1, 1).WrapText();

        OdfConversionResult<OdsDocument> toOds = source.ConvertToOdsWithEvidence();
        Assert.DoesNotContain(toOds.Report.Mappings, mapping => mapping.Feature == "cell-format-details" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported);
        OdsDocument reopened = OdsDocument.Load(new MemoryStream(toOds.Value.ToBytes()));
        Assert.True(reopened.Validate().IsValid);
        OdsCell cell = reopened.GetSheet("Layout")!.Cell(0, 0);
        Assert.Equal(OfficeAlignment.Right, cell.Alignment);
        Assert.Equal("fix", cell.TextAlignSource);
        Assert.Equal(OfficeTextVerticalAlignment.Center, cell.VerticalAlignment);
        Assert.Equal("wrap", cell.WrapOption);

        OdfConversionResult<ExcelDocument> toExcel = reopened.ConvertToExcelWithEvidence();
        using ExcelDocument roundTrip = toExcel.Value;
        ExcelCellStyleInfo style = roundTrip.Inspect().Worksheets.Single()
            .Cells.Single().Style!;
        Assert.Equal("right", style.HorizontalAlignmentToken);
        Assert.Equal("center", style.VerticalAlignmentToken);
        Assert.True(style.WrapText);
        Assert.DoesNotContain(toExcel.Report.Mappings, mapping => mapping.Feature == "cell-layout" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported);
    }

    [Fact]
    public void InheritedOdsCellLayoutProjectsToExcel() {
        OdsDocument source = OdsDocument.Create();
        OdfStyle parent = source.Styles.CreateNamed("LayoutParent", OdfStyleFamily.TableCell);
        parent.TextAlign = "center";
        parent.CellVerticalAlign = "bottom";
        parent.CellWrapOption = "no-wrap";
        OdfStyle child = source.Styles.CreateAutomatic(OdfStyleFamily.TableCell);
        child.ParentStyleName = parent.Name;
        OdsCell cell = source.AddSheet("Layout").Cell(0, 0);
        cell.Text("Inherited");
        cell.StyleName = child.Name;

        OdsDocument reopened = OdsDocument.Load(new MemoryStream(source.ToBytes()));
        Assert.True(reopened.Validate().IsValid);
        Assert.Equal(OfficeAlignment.Center, reopened.GetSheet("Layout")!.Cell(0, 0).Alignment);
        OdfConversionResult<ExcelDocument> conversion = reopened.ConvertToExcelWithEvidence();
        using ExcelDocument target = conversion.Value;
        ExcelCellStyleInfo style = target.Inspect().Worksheets.Single()
            .Cells.Single().Style!;
        Assert.Equal("center", style.HorizontalAlignmentToken);
        Assert.Equal("bottom", style.VerticalAlignmentToken);
        Assert.False(style.WrapText);
    }

    [Fact]
    public void UnsupportedAlignmentTokensRemainExplicitLoss() {
        using ExcelDocument excel = ExcelDocument.Create();
        ExcelSheet sheet = excel.AddSheet("Layout");
        sheet.Cell(1, 1).Value("Across selection");
        sheet.Cell(1, 1).HorizontalAlignment(ExcelHorizontalAlignment.CenterContinuous);
        OdfConversionResult<OdsDocument> toOds = excel.ConvertToOdsWithEvidence();
        Assert.Contains(toOds.Report.Mappings, mapping => mapping.Feature == "cell-format-details" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported);

        OdsDocument ods = OdsDocument.Create();
        OdsCell cell = ods.AddSheet("Layout").Cell(0, 0);
        cell.Text("Toward the binding");
        cell.Alignment = OfficeAlignment.Start;
        ods.GetXml("content.xml").Descendants().Attributes(OdfNamespaces.Fo + "text-align").Single().Value = "inside";
        ods.Package.MarkXmlDirty("content.xml");
        OdfConversionResult<ExcelDocument> toExcel = ods.ConvertToExcelWithEvidence();
        using ExcelDocument target = toExcel.Value;
        Assert.Contains(toExcel.Report.Mappings, mapping => mapping.Feature == "cell-layout" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported);
        Assert.Throws<OdfConversionLossException>(() => ods.ConvertToExcelWithEvidence(
            new OdsExcelExportOptions {
                LossPolicy = OfficeLossPolicy.Fail
            }));
    }

    [Fact]
    public void RowAndColumnDefaultCellStylesProjectWithRowPrecedence() {
        OdsDocument source = OdsDocument.Create();
        OdfStyle columnStyle = source.Styles.CreateNamed("ColumnLayout", OdfStyleFamily.TableCell);
        columnStyle.TextAlign = "right";
        columnStyle.CellWrapOption = "wrap";
        OdfStyle rowStyle = source.Styles.CreateNamed("RowLayout", OdfStyleFamily.TableCell);
        rowStyle.TextAlign = "center";
        rowStyle.CellVerticalAlign = "middle";

        OdsSheet sheet = source.AddSheet("Layout");
        sheet.Column(0).DefaultCellStyleName = columnStyle.Name;
        sheet.Row(0).DefaultCellStyleName = rowStyle.Name;
        sheet.Cell(0, 0).Text("Row wins");
        sheet.Cell(1, 0).Text("Column applies");
        Assert.Null(sheet.Cell(0, 0).StyleName);
        Assert.Null(sheet.Cell(1, 0).StyleName);

        OdsDocument reopened = OdsDocument.Load(new MemoryStream(source.ToBytes()));
        OdsSheet loaded = reopened.GetSheet("Layout")!;
        Assert.True(reopened.Validate().IsValid);
        Assert.Equal(OfficeAlignment.Center, loaded.Cell(0, 0).Alignment);
        Assert.Equal(OfficeAlignment.Right, loaded.Cell(1, 0).Alignment);
        Assert.Equal("wrap", loaded.Cell(1, 0).WrapOption);
        OdfConversionResult<ExcelDocument> conversion = reopened.ConvertToExcelWithEvidence();
        using ExcelDocument target = conversion.Value;
        var cells = target.Inspect().Worksheets.Single().Cells;
        Assert.Equal("center", cells.Single(cell => cell.Row == 1).Style!.HorizontalAlignmentToken);
        Assert.Equal("center", cells.Single(cell => cell.Row == 1).Style!.VerticalAlignmentToken);
        Assert.Equal("right", cells.Single(cell => cell.Row == 2).Style!.HorizontalAlignmentToken);
        Assert.True(cells.Single(cell => cell.Row == 2).Style!.WrapText);
        Assert.DoesNotContain(conversion.Report.Mappings, mapping => mapping.Feature == "cell-layout" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported);
    }

    [Fact]
    public void ValueTypeAlignmentDoesNotBecomeFixedExcelAlignment() {
        OdsDocument source = OdsDocument.Create();
        OdfStyle style = source.Styles.CreateNamed("ValueAlignment", OdfStyleFamily.TableCell);
        style.TextAlign = "center";
        style.CellTextAlignSource = "value-type";
        OdsCell cell = source.AddSheet("Layout").Cell(0, 0);
        cell.Text("Text");
        cell.StyleName = style.Name;

        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence();
        using ExcelDocument target = conversion.Value;
        ExcelCellStyleInfo? projected = target.Inspect().Worksheets.Single().Cells.Single().Style;
        Assert.NotEqual("center", projected?.HorizontalAlignmentToken);
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "cell-layout" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported);
    }

    [Fact]
    public void AlignmentWithoutASourceApplies() {
        OdsDocument source = OdsDocument.Create();
        OdfStyle style = source.Styles.CreateNamed("OmittedSource", OdfStyleFamily.TableCell);
        style.TextAlign = "center";
        style.CellTextAlignSource = null;
        OdsCell cell = source.AddSheet("Layout").Cell(0, 0);
        cell.Number(42);
        cell.StyleName = style.Name;

        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence();
        using ExcelDocument target = conversion.Value;
        ExcelCellStyleInfo? projected = target.Inspect().Worksheets.Single().Cells.Single().Style;
        Assert.Equal("center", projected?.HorizontalAlignmentToken);
        Assert.DoesNotContain(conversion.Report.Mappings, mapping => mapping.Feature == "cell-layout");
    }

    [Fact]
    public void RepeatedCellRunUsesEachColumnsDefaultStyle() {
        OdsDocument source = OdsDocument.Create();
        OdfStyle left = source.Styles.CreateNamed("LeftColumn", OdfStyleFamily.TableCell);
        left.TextAlign = "left";
        OdfStyle right = source.Styles.CreateNamed("RightColumn", OdfStyleFamily.TableCell);
        right.TextAlign = "right";
        OdsSheet sheet = source.AddSheet("Layout");
        sheet.Column(0).DefaultCellStyleName = left.Name;
        sheet.Column(1).DefaultCellStyleName = right.Name;
        OdsCell cell = sheet.Cell(0, 0);
        cell.Text("Repeated");
        cell.Element.SetAttributeValue(OdfNamespaces.Table + "number-columns-repeated", "2");
        source.MarkPartDirty("content.xml");

        OdsDocument reopened = OdsDocument.Load(new MemoryStream(source.ToBytes()));
        OdfConversionResult<ExcelDocument> conversion = reopened.ConvertToExcelWithEvidence();
        using ExcelDocument target = conversion.Value;
        var cells = target.Inspect().Worksheets.Single().Cells;
        Assert.Equal("left", cells.Single(item => item.Column == 1).Style!.HorizontalAlignmentToken);
        Assert.Equal("right", cells.Single(item => item.Column == 2).Style!.HorizontalAlignmentToken);
    }

    [Fact]
    public void DefaultTableCellStyleProjectsWhenCellRowAndColumnHaveNoStyle() {
        OdsDocument source = OdsDocument.Create();
        XElement styles = source.GetXml("styles.xml").Root!.Element(OdfNamespaces.Office + "styles")!;
        styles.Add(new XElement(OdfNamespaces.Style + "default-style",
            new XAttribute(OdfNamespaces.Style + "family", "table-cell"),
            new XElement(OdfNamespaces.Style + "paragraph-properties",
                new XAttribute(OdfNamespaces.Fo + "text-align", "right")),
            new XElement(OdfNamespaces.Style + "table-cell-properties",
                new XAttribute(OdfNamespaces.Style + "text-align-source", "fix"),
                new XAttribute(OdfNamespaces.Fo + "wrap-option", "wrap"))));
        source.MarkPartDirty("styles.xml");
        source.AddSheet("Layout").Cell(0, 0).Text("Default");

        OdsDocument reopened = OdsDocument.Load(new MemoryStream(source.ToBytes()));
        Assert.True(reopened.Validate().IsValid);
        OdfConversionResult<ExcelDocument> conversion = reopened.ConvertToExcelWithEvidence();
        using ExcelDocument target = conversion.Value;
        ExcelCellStyleInfo style = target.Inspect().Worksheets.Single().Cells.Single().Style!;
        Assert.Equal("right", style.HorizontalAlignmentToken);
        Assert.True(style.WrapText);
    }

    [Fact]
    public void BlankCellsWithInheritedStylesReportExplicitLoss() {
        OdsDocument source = OdsDocument.Create();
        OdfStyle style = source.Styles.CreateNamed("BlankLayout", OdfStyleFamily.TableCell);
        style.BackgroundColor = OfficeColor.Parse("#FFCC00");
        OdsSheet sheet = source.AddSheet("Layout");
        sheet.Row(0).DefaultCellStyleName = style.Name;
        sheet.Cell(0, 0);
        sheet.Column(1).DefaultCellStyleName = style.Name;
        sheet.Cell(1, 0).Text("Value");
        sheet.Cell(1, 1);

        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence();
        using ExcelDocument target = conversion.Value;
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "blank-cell-styles" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported);
        Assert.Throws<OdfConversionLossException>(() => source.ConvertToExcelWithEvidence(
            new OdsExcelExportOptions {
                LossPolicy = OfficeLossPolicy.Fail
            }));
    }

    // The long cells use up the text budget for copies after about 2,000 rows.
    [Theory]
    [InlineData(5, 128)]
    [InlineData(32_000, 4_000)]
    public void RepeatedRowsRetainInheritedBlankStyleLossCount(int characters, int rows) {
        OdsDocument source = OdsDocument.Create();
        OdfStyle style = source.Styles.CreateNamed("BlankLayout", OdfStyleFamily.TableCell);
        style.BackgroundColor = OfficeColor.Parse("#FFCC00");
        OdsSheet sheet = source.AddSheet("Layout");
        sheet.Column(1).DefaultCellStyleName = style.Name;
        sheet.Cell(0, 0).Text(new string('x', characters));
        sheet.Cell(0, 1);
        sheet.Element.Elements(OdfNamespaces.Table + "table-row").Single()
            .SetAttributeValue(OdfNamespaces.Table + "number-rows-repeated", rows);

        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence();
        using ExcelDocument target = conversion.Value;
        Assert.Contains(conversion.Report.ForFeature("blank-cell-styles"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == rows);
    }

    [Fact]
    public void NoteWithoutTextIsReportedAsNotConverted() {
        OdsDocument source = OdsDocument.Create();
        OdsSheet sheet = source.AddSheet("Notes");
        sheet.Cell(0, 0).Text("Value");
        sheet.Cell(0, 0).AddAnnotation("", creator: "Alice");
        sheet.Cell(0, 1).Text("Value").AddAnnotation("Kept", creator: "Alice");
        sheet.Element.Elements(OdfNamespaces.Table + "table-row").Single()
            .SetAttributeValue(OdfNamespaces.Table + "number-rows-repeated", "2");

        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence();
        using ExcelDocument target = conversion.Value;

        Assert.Contains(conversion.Report.ForFeature("comments"), mapping => mapping.Count == 2);
        Assert.Contains(conversion.Report.ForFeature("source-annotations"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
    }

    [Fact]
    public void RepeatedEmptyRowsRetainInheritedBlankStyleLossCount() {
        OdsDocument source = OdsDocument.Create();
        OdfStyle style = source.Styles.CreateNamed("BlankLayout", OdfStyleFamily.TableCell);
        style.BackgroundColor = OfficeColor.Parse("#FFCC00");
        OdsSheet sheet = source.AddSheet("Layout");
        sheet.Row(0).DefaultCellStyleName = style.Name;
        sheet.Cell(0, 0);
        sheet.Element.Elements(OdfNamespaces.Table + "table-row").Single()
            .SetAttributeValue(OdfNamespaces.Table + "number-rows-repeated", "128");

        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence();
        using ExcelDocument target = conversion.Value;
        Assert.Contains(conversion.Report.ForFeature("blank-cell-styles"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 128);
    }

    [Fact]
    public void EmptyFamilyDefaultDoesNotReportBlankCellStyleLoss() {
        OdsDocument source = OdsDocument.Create();
        XElement styles = source.Package.GetXml("styles.xml").Root!
            .Element(OdfNamespaces.Office + "styles")!;
        styles.Add(new XElement(OdfNamespaces.Style + "default-style",
            new XAttribute(OdfNamespaces.Style + "family", "table-cell")));
        source.Package.MarkXmlDirty("styles.xml");
        source.AddSheet("Layout").Cell(0, 0).Text("Value");

        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence();
        using ExcelDocument target = conversion.Value;
        Assert.DoesNotContain(conversion.Report.ForFeature("blank-cell-styles"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Unsupported);
    }

    [Fact]
    public void EmptyNamedRowAndColumnDefaultsDoNotReportBlankCellStyleLoss() {
        OdsDocument source = OdsDocument.Create();
        OdfStyle empty = source.Styles.CreateNamed("EmptyCell", OdfStyleFamily.TableCell);
        OdsSheet sheet = source.AddSheet("Layout");
        sheet.Row(0).DefaultCellStyleName = empty.Name;
        sheet.Column(1).DefaultCellStyleName = empty.Name;
        sheet.Cell(0, 0).Text("Value");

        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence();
        using ExcelDocument target = conversion.Value;
        Assert.DoesNotContain(conversion.Report.ForFeature("blank-cell-styles"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Unsupported);
    }

    [Fact]
    public void TextOnlyFamilyDefaultStylesPopulatedCellsWithoutBlankCellLoss() {
        OdsDocument source = OdsDocument.Create();
        XElement styles = source.Package.GetXml("styles.xml").Root!
            .Element(OdfNamespaces.Office + "styles")!;
        styles.Add(new XElement(OdfNamespaces.Style + "default-style",
            new XAttribute(OdfNamespaces.Style + "family", "table-cell"),
            new XElement(OdfNamespaces.Style + "text-properties",
                new XAttribute(OdfNamespaces.Fo + "color", "#336699"))));
        source.Package.MarkXmlDirty("styles.xml");
        source.AddSheet("Layout").Cell(0, 0).Text("Styled");

        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence();
        using ExcelDocument target = conversion.Value;
        ExcelCellStyleInfo style = target.Inspect().Worksheets.Single().Cells.Single().Style!;
        Assert.Equal("336699", style.FontColorHex);
        Assert.DoesNotContain(conversion.Report.ForFeature("blank-cell-styles"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Unsupported);
    }

    [Fact]
    public void ColumnDefaultBeyondLastSerializedCellReportsBlankStyleLoss() {
        OdsDocument source = OdsDocument.Create();
        OdfStyle style = source.Styles.CreateNamed("SparseColumn", OdfStyleFamily.TableCell);
        style.BackgroundColor = OfficeColor.Parse("#FFCC00");
        OdsSheet sheet = source.AddSheet("Layout");
        sheet.Cell(0, 0).Text("Value");
        sheet.Column(4).DefaultCellStyleName = style.Name;

        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence();
        using ExcelDocument target = conversion.Value;
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "blank-cell-styles" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported);
        Assert.Throws<OdfConversionLossException>(() => source.ConvertToExcelWithEvidence(
            new OdsExcelExportOptions {
                LossPolicy = OfficeLossPolicy.Fail
            }));
    }

    [Fact]
    public void CollapsedOdsRowAndColumnGroupsStayHiddenAndReportStructureLoss() {
        OdsDocument source = OdsDocument.Create();
        OdsSheet sheet = source.AddSheet("Grouped");
        sheet.Column(0);
        sheet.Cell(0, 0).Number(42);
        XElement column = sheet.Element.Elements(OdfNamespaces.Table + "table-column").Single();
        column.ReplaceWith(new XElement(OdfNamespaces.Table + "table-column-group",
            new XAttribute(OdfNamespaces.Table + "display", "false"), new XElement(column)));
        XElement row = sheet.Element.Elements(OdfNamespaces.Table + "table-row").Single();
        row.ReplaceWith(new XElement(OdfNamespaces.Table + "table-row-group",
            new XAttribute(OdfNamespaces.Table + "display", "false"), new XElement(row)));
        source.MarkPartDirty("content.xml");

        OdsDocument reopened = OdsDocument.Load(new MemoryStream(source.ToBytes()));
        OdsSheet grouped = reopened.GetSheet("Grouped")!;
        Assert.True(grouped.RowRuns.Single().Hidden);
        Assert.True(grouped.ColumnRuns.Single().Hidden);
        Assert.True(grouped.Row(0).Hidden);
        Assert.True(grouped.Column(0).Hidden);
        Assert.Throws<InvalidOperationException>(() => grouped.Row(0).Hidden = false);
        Assert.Throws<InvalidOperationException>(() => grouped.Column(0).Hidden = false);
        OdfConversionResult<ExcelDocument> conversion = reopened.ConvertToExcelWithEvidence();
        using ExcelDocument target = conversion.Value;
        ExcelWorksheetInfo snapshot = target.Inspect().Worksheets.Single();
        Assert.True(snapshot.Rows.Single(rowSnapshot => rowSnapshot.Index == 1).Hidden);
        Assert.True(snapshot.Columns.Single(columnSnapshot => columnSnapshot.StartIndex == 1).Hidden);
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "row-groups" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported);
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "column-groups" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported);
        Assert.Throws<OdfConversionLossException>(() => reopened.ConvertToExcelWithEvidence(
            new OdsExcelExportOptions {
                LossPolicy = OfficeLossPolicy.Fail
            }));
    }

    [Fact]
    public void FixedAlignmentWithoutTextAlignReportsDefaultStartLoss() {
        OdsDocument source = OdsDocument.Create();
        OdfStyle style = source.Styles.CreateNamed("FixedStart", OdfStyleFamily.TableCell);
        style.CellTextAlignSource = "fix";
        OdsCell cell = source.AddSheet("Layout").Cell(0, 0);
        cell.Number(42);
        cell.StyleName = style.Name;

        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence();
        using ExcelDocument target = conversion.Value;
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "cell-layout" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported);
        Assert.Throws<OdfConversionLossException>(() => source.ConvertToExcelWithEvidence(
            new OdsExcelExportOptions {
                LossPolicy = OfficeLossPolicy.Fail
            }));
    }

    [Fact]
    public void FilterHiddenOdsRowsAndColumnsStayHiddenWithExplicitLoss() {
        OdsDocument source = OdsDocument.Create();
        OdsSheet sheet = source.AddSheet("Filtered");
        sheet.Column(0);
        sheet.Cell(0, 0).Number(42);
        sheet.Element.Elements(OdfNamespaces.Table + "table-column").Single()
            .SetAttributeValue(OdfNamespaces.Table + "visibility", "filter");
        sheet.Element.Elements(OdfNamespaces.Table + "table-row").Single()
            .SetAttributeValue(OdfNamespaces.Table + "visibility", "filter");
        source.MarkPartDirty("content.xml");

        OdsDocument reopened = OdsDocument.Load(new MemoryStream(source.ToBytes()));
        OdsSheet filtered = reopened.GetSheet("Filtered")!;
        Assert.True(filtered.RowRuns.Single().Hidden);
        Assert.True(filtered.ColumnRuns.Single().Hidden);
        Assert.True(filtered.Row(0).Hidden);
        Assert.True(filtered.Column(0).Hidden);
        OdfConversionResult<ExcelDocument> conversion = reopened.ConvertToExcelWithEvidence();
        using ExcelDocument target = conversion.Value;
        ExcelWorksheetInfo snapshot = target.Inspect().Worksheets.Single();
        Assert.True(snapshot.Rows.Single(rowSnapshot => rowSnapshot.Index == 1).Hidden);
        Assert.True(snapshot.Columns.Single(columnSnapshot => columnSnapshot.StartIndex == 1).Hidden);
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "filtered-visibility" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported);
        Assert.Throws<OdfConversionLossException>(() => reopened.ConvertToExcelWithEvidence(
            new OdsExcelExportOptions {
                LossPolicy = OfficeLossPolicy.Fail
            }));
    }

    [Fact]
    public void RepeatedLongCellsStopAtTheSharedTextBudget() {
        OdsDocument source = OdsDocument.Create();
        OdsSheet sheet = source.AddSheet("Data");
        sheet.Cell(0, 0).Text(new string('x', 32_000));
        source.GetXml("content.xml").Descendants(OdfNamespaces.Table + "table-row").First()
            .SetAttributeValue(OdfNamespaces.Table + "number-rows-repeated", 4000);
        source.Package.MarkXmlDirty("content.xml");

        OdfConversionResult<ExcelDocument> result = source.ConvertToExcelWithEvidence();
        using ExcelDocument output = result.Value;

        // The first row, then 64 million characters of copies.
        Assert.Equal(2001, Assert.Single(output.Inspect().Worksheets).Cells.Count);
        Assert.Contains(result.Report.Mappings, mapping => mapping.Feature == "expansion-limits");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RepeatedRowsKeepTheirShortCellsAndTheRowsAfterThemOnceLongCopiesAreDropped(bool withShortCell) {
        const int longCells = 100;
        OdsDocument source = OdsDocument.Create();
        OdsSheet sheet = source.AddSheet("Data");
        for (int column = 0; column < longCells; column++)
            sheet.Cell(0, column).Text(new string((char)('a' + column % 26), 32_000));
        if (withShortCell) sheet.Cell(0, longCells).Text("s");
        sheet.Cell(1, 0).Text("after");
        source.GetXml("content.xml").Descendants(OdfNamespaces.Table + "table-row").First()
            .SetAttributeValue(OdfNamespaces.Table + "number-rows-repeated", 1_000);
        source.Package.MarkXmlDirty("content.xml");

        OdfConversionResult<ExcelDocument> result = source.ConvertToExcelWithEvidence();
        using ExcelDocument output = result.Value;

        var cells = Assert.Single(output.Inspect().Worksheets).Cells;
        Assert.Equal(withShortCell ? 1_000 : 0, cells.Count(cell => cell.Column == longCells + 1));
        // The first row of long cells, then no more than 64 million characters of copies.
        Assert.InRange(cells.Count(cell => cell.Column <= longCells), longCells + 1_900, longCells + 2_001);
        Assert.Contains(cells, cell => cell.Row == 1_001 && cell.Column == 1);
        Assert.Contains(result.Report.Mappings, mapping => mapping.Feature == "expansion-limits");
    }

    [Fact]
    public void RepeatedCellSplitByColumnDefaultStylesSharesOneFirstCopy() {
        const int columns = 4_000;
        OdsDocument source = OdsDocument.Create();
        OdsSheet sheet = source.AddSheet("Data");
        sheet.Cell(0, 0).Text(new string('x', 32_000));
        XElement content = source.GetXml("content.xml").Root!;
        content.Descendants(OdfNamespaces.Table + "table-cell").First()
            .SetAttributeValue(OdfNamespaces.Table + "number-columns-repeated", columns);
        XElement table = content.Descendants(OdfNamespaces.Table + "table").Single();
        table.Elements(OdfNamespaces.Table + "table-column").Remove();
        table.AddFirst(Enumerable.Range(0, columns).Select(column => new XElement(OdfNamespaces.Table + "table-column",
            new XAttribute(OdfNamespaces.Table + "default-cell-style-name", column % 2 == 0 ? "Even" : "Odd"))));
        source.Package.MarkXmlDirty("content.xml");
        Assert.Equal(columns, source.Sheets[0].GetRowRuns()[0].CellRuns.Count);

        using ExcelDocument output = source.ConvertToExcelWithEvidence().Value;

        // The first copy, then 64 million characters of copies.
        Assert.Equal(2001, Assert.Single(output.Inspect().Worksheets).Cells.Count);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void HiddenStringValuesAndNoteNamesCountTowardsTheRepeatBudget(bool note) {
        string text = new string('x', 32_000);
        OdsDocument source = OdsDocument.Create();
        OdsSheet sheet = source.AddSheet("Data");
        sheet.Cell(0, 0).Text("v");
        if (note) sheet.Cell(0, 0).AddAnnotation("n", name: text);
        source.GetXml("content.xml").Descendants(OdfNamespaces.Table + "table-row").First()
            .SetAttributeValue(OdfNamespaces.Table + "number-rows-repeated", 4_000);
        if (!note) {
            XElement cell = source.GetXml("content.xml").Descendants(OdfNamespaces.Table + "table-cell").First();
            cell.SetAttributeValue(OdfNamespaces.Office + "value-type", "string");
            cell.SetAttributeValue(OdfNamespaces.Office + "string-value", text);
            cell.Elements(OdfNamespaces.Text + "p").Remove();
        }
        source.Package.MarkXmlDirty("content.xml");

        OdfConversionResult<ExcelDocument> result = source.ConvertToExcelWithEvidence();
        using ExcelDocument output = result.Value;

        Assert.InRange(Assert.Single(output.Inspect().Worksheets).Cells.Count, 1_900, 2_001);
        Assert.Contains(result.Report.Mappings, mapping => mapping.Feature == "expansion-limits");
    }
}
