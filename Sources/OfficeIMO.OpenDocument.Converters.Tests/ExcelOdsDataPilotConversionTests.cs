using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenDocument;
using OfficeIMO.OpenDocument;
using Xunit;

namespace OfficeIMO.OpenDocument.Converters.Tests;

public sealed class ExcelOdsDataPilotConversionTests {
    [Fact]
    public void WideOdsPivotHeadersRemainBoundToNativeExcelText() {
        OdsDocument source = OdsDocument.Create();
        OdsSheet sheet = source.AddSheet("Data");
        for (int column = 0; column < 128; column++) {
            sheet.Cell(0, column).Text("Field-" + (column + 1));
            sheet.Cell(1, column).Text("Item-" + column);
        }
        sheet.Cell(1, 127).Number(10);
        OdsDataPilotTable pivot = source.AddDataPilotTable("WideOdsPivot",
            "Data.A1:Data.DX2", "Data.EA1:Data.EB3");
        pivot.AddField("Field-1", "row");
        pivot.AddField("Field-128", "data", "sum");

        using ExcelDocument target = source.ConvertToExcelWithEvidence().Value;
        Assert.Equal("WideOdsPivot", Assert.Single(target.Sheets.Single().GetPivotTables()).Name);
        Assert.Empty(target.ValidateDocument());
    }

    [Theory]
    [InlineData(OfficeIMO.OfficeDocumentAccessMode.ReadOnly)]
    [InlineData(OfficeIMO.OfficeDocumentAccessMode.ReadWrite)]
    public void WideSharedStringPivotHeadersPreserveNativeBindings(OfficeIMO.OfficeDocumentAccessMode accessMode) {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        const int columns = 128;
        for (int column = 1; column <= columns; column++) {
            sheet.Cell(1, column).Value("Field-" + column);
            sheet.Cell(2, column).Value(column == columns ? (object)10d : "North");
        }
        sheet.AddPivotTable("A1:DX2", "DZ1", options: new ExcelPivotTableOptions {
            Name = "WidePivot",
            RowFields = new[] { "Field-1" },
            DataFields = new[] { new ExcelPivotDataField("Field-128", ExcelPivotDataFunction.Sum) }
        });
        byte[] bytes = source.ToBytes();
        using var stream = new MemoryStream();
        stream.Write(bytes, 0, bytes.Length);
        stream.Position = 0;
        using (var package = SpreadsheetDocument.Open(stream, true)) {
            var table = package.WorkbookPart!.SharedStringTablePart!.SharedStringTable!;
            for (int index = 0; index < 2048; index++) {
                table.Append(new DocumentFormat.OpenXml.Spreadsheet.SharedStringItem(
                    new DocumentFormat.OpenXml.Spreadsheet.Text("Unused-" + index)));
            }
            table.Save();
        }
        using ExcelDocument imported = ExcelDocument.Load(new MemoryStream(stream.ToArray()),
            new ExcelLoadOptions { AccessMode = accessMode });
        var conversion = imported.ConvertToOdsWithEvidence();
        OdsDataPilotTable pivot = Assert.Single(conversion.Value.DataPilotTables);
        Assert.Equal("Field-1", pivot.Fields[0].SourceFieldName);
        Assert.Equal("Field-128", pivot.Fields[1].SourceFieldName);
        Assert.True(OdsDocument.Load(new MemoryStream(conversion.Value.ToBytes())).Validate().IsValid);
        if (accessMode == OfficeIMO.OfficeDocumentAccessMode.ReadWrite) {
            imported.Sheets.Single().Cell(1, 1).Value("Changed");
            Assert.Empty(imported.ConvertToOdsWithEvidence().Value.DataPilotTables);
        }
    }

    [Fact]
    public void ExcelPivotOutputOverMergeIsExplicitLoss() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        sheet.Cell(1, 1).Value("Region");
        sheet.Cell(1, 2).Value("Sales");
        sheet.Cell(2, 1).Value("North");
        sheet.Cell(2, 2).Value(10d);
        sheet.Range("D1:E1").Merge();
        sheet.AddPivotTable("A1:B2", "D1", options: new ExcelPivotTableOptions {
            Name = "Pivot",
            RowFields = new[] { "Region" },
            DataFields = new[] { new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum) }
        });
        OdfConversionResult<OdsDocument> conversion = source.ConvertToOdsWithEvidence();
        Assert.Empty(conversion.Value.DataPilotTables);
        Assert.Contains(conversion.Report.ForFeature("pivot-tables"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
    }

    [Fact]
    public void ExcelPivotNamesCollidingAcrossSheetsAreExplicitLoss() {
        using ExcelDocument source = ExcelDocument.Create();
        foreach ((string name, string sheetName) in new[] { ("Sales", "FirstData"), ("sales", "SecondData") }) {
            ExcelSheet sheet = source.AddSheet(sheetName);
            sheet.Cell(1, 1).Value("Region");
            sheet.Cell(1, 2).Value("Sales");
            sheet.Cell(2, 1).Value("North");
            sheet.Cell(2, 2).Value(10d);
            sheet.AddPivotTable("A1:B2", "D1", options: new ExcelPivotTableOptions {
                Name = name,
                RowFields = new[] { "Region" },
                DataFields = new[] { new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum) }
            });
        }
        OdfConversionResult<OdsDocument> conversion = source.ConvertToOdsWithEvidence();
        Assert.Equal("Sales", Assert.Single(conversion.Value.DataPilotTables).Name);
        Assert.Contains(conversion.Report.ForFeature("pivot-tables"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
    }

    [Theory]
    [InlineData(0, 3, true)]
    [InlineData(1, 3, true)]
    [InlineData(1, 4, true)]
    [InlineData(0, 5, false)]
    public void OdsPivotOutputAvoidsRetainedMerges(int row, int column, bool overlaps) {
        OdsDocument source = CreateSimpleOdsPivot("Pivot", "Data.D1:Data.E3");
        source.GetSheet("Data")!.MergeCells(row, column, 1, 2);
        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence();
        using ExcelDocument target = conversion.Value;
        Assert.Single(target.Sheets.Single().GetMergedRanges());
        Assert.Equal(overlaps ? 0 : 1, target.Sheets.Single().GetPivotTables().Count);
        if (overlaps) {
            Assert.Contains(conversion.Report.ForFeature("pivot-tables"), mapping =>
                mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
            Assert.Throws<OdfConversionLossException>(() => source.ConvertToExcelWithEvidence(
                new OdsExcelExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
        }
    }

    [Theory]
    [InlineData("")]
    [InlineData("Region")]
    [InlineData("region")]
    public void UnusedInvalidExcelSourceHeaderIsExplicitPivotLoss(string unusedHeader) {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        sheet.Cell(1, 1).Value("Region");
        sheet.Cell(1, 2).Value(unusedHeader);
        sheet.Cell(1, 3).Value("Sales");
        sheet.Cell(2, 1).Value("North");
        sheet.Cell(2, 2).Value("Unused");
        sheet.Cell(2, 3).Value(10d);
        sheet.AddPivotTable("A1:C2", "E1", options: new ExcelPivotTableOptions {
            Name = "SalesPivot",
            RowFields = new[] { "Region" },
            DataFields = new[] { new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum) }
        });
        OdfConversionResult<OdsDocument> conversion = source.ConvertToOdsWithEvidence();
        Assert.Empty(conversion.Value.DataPilotTables);
        Assert.Contains(conversion.Report.ForFeature("pivot-tables"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
        Assert.Throws<OdfConversionLossException>(() => source.ConvertToOdsWithEvidence(
            new ExcelOdsExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
    }

    [Fact]
    public void ExcelPivotCacheSheetCasingUsesCanonicalOdsSheetName() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        sheet.Cell(1, 1).Value("Region");
        sheet.Cell(1, 2).Value("Sales");
        sheet.Cell(2, 1).Value("North");
        sheet.Cell(2, 2).Value(10d);
        sheet.AddPivotTable("A1:B2", "D1", options: new ExcelPivotTableOptions {
            Name = "SalesPivot",
            RowFields = new[] { "Region" },
            DataFields = new[] { new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum) }
        });
        byte[] bytes = source.ToBytes();
        using var stream = new MemoryStream();
        stream.Write(bytes, 0, bytes.Length);
        stream.Position = 0;
        using (SpreadsheetDocument package = SpreadsheetDocument.Open(stream, true)) {
            var cache = package.WorkbookPart!.PivotTableCacheDefinitionParts.Single();
            cache.PivotCacheDefinition!.CacheSource!.WorksheetSource!.Sheet = "data";
            cache.PivotCacheDefinition.Save();
        }
        using ExcelDocument imported = ExcelDocument.Load(new MemoryStream(stream.ToArray()));
        Assert.Equal("data", imported.Sheets.Single().GetPivotTables().Single().SourceSheet);
        OdfConversionResult<OdsDocument> conversion = imported.ConvertToOdsWithEvidence();
        OdsDataPilotTable pivot = Assert.Single(conversion.Value.DataPilotTables);
        Assert.Equal("$'Data'.A1:$'Data'.B2", pivot.SourceRangeAddress);
        Assert.True(conversion.Value.Validate().IsValid);
        Assert.DoesNotContain(conversion.Report.ForFeature("pivot-tables"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Unsupported);
    }

    [Fact]
    public void DisjointPivotRangesRemainIndependentAcrossIndexedPlanning() {
        OdsDocument source = OdsDocument.Create();
        OdsSheet sheet = source.AddSheet("Data");
        for (int index = 0; index < 40; index++) {
            int row = index * 4;
            sheet.Cell(row, 0).Text("Region");
            sheet.Cell(row, 1).Text("Sales");
            sheet.Cell(row + 1, 0).Text("North");
            sheet.Cell(row + 1, 1).Number(index);
            OdsDataPilotTable pivot = source.AddDataPilotTable("Pivot" + index,
                $"Data.A{row + 1}:Data.B{row + 2}", $"Data.D{row + 1}:Data.E{row + 3}");
            pivot.AddField("Region", "row");
            pivot.AddField("Sales", "data", "sum");
        }
        using ExcelDocument target = source.ConvertToExcelWithEvidence().Value;
        Assert.Equal(40, target.Sheets.Single().GetPivotTables().Count);
        OdfConversionResult<OdsDocument> roundtrip = target.ConvertToOdsWithEvidence();
        Assert.Equal(40, roundtrip.Value.DataPilotTables.Count);
    }

    [Fact]
    public void BasicExcelPivotBecomesNativeDataPilotAndReopens() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        sheet.Cell(1, 1).Value("Region");
        sheet.Cell(1, 2).Value("Sales");
        sheet.Cell(2, 1).Value("North");
        sheet.Cell(2, 2).Value(10d);
        sheet.AddPivotTable("A1:B2", "D1", options: new ExcelPivotTableOptions {
            Name = "SalesPivot",
            RowFields = new[] { "Region" },
            DataFields = new[] { new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum) }
        });

        OdfConversionResult<OdsDocument> conversion = source.ConvertToOdsWithEvidence();
        OdsDocument reopened = OdsDocument.Load(new MemoryStream(conversion.Value.ToBytes()));
        OdsDataPilotTable pivot = Assert.Single(reopened.DataPilotTables);
        Assert.Equal("SalesPivot", pivot.Name);
        Assert.Equal("row", pivot.Fields[0].Orientation);
        Assert.Equal("sum", pivot.Fields[1].Function);
        Assert.Contains(conversion.Report.ForFeature("pivot-tables"),
            mapping => mapping.Status == OdfConversionMappingStatus.Approximated && mapping.Count == 1);
        Assert.True(reopened.Validate().IsValid);
    }

    [Fact]
    public void NumericExcelPivotHeaderUsesAuthoredCellText() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        sheet.Cell(1, 1).Value(42d);
        sheet.Cell(1, 2).Value("Sales");
        sheet.Cell(2, 1).Value("North");
        sheet.Cell(2, 2).Value(10d);
        Assert.True(sheet.TryGetCellText(1, 1, out string header));
        sheet.AddPivotTable("A1:B2", "D1", options: new ExcelPivotTableOptions {
            Name = "NumericHeader",
            RowFields = new[] { header },
            DataFields = new[] { new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum) }
        });

        OdfConversionResult<OdsDocument> conversion = source.ConvertToOdsWithEvidence();
        Assert.Equal("NumericHeader", Assert.Single(conversion.Value.DataPilotTables).Name);
        Assert.DoesNotContain(conversion.Report.ForFeature("pivot-tables"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Unsupported);
    }

    [Fact]
    public void BooleanExcelPivotHeaderReportsLossInsteadOfThrowing() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        sheet.Cell(1, 1).Value(true);
        sheet.Cell(1, 2).Value("Sales");
        sheet.Cell(2, 1).Value(false);
        sheet.Cell(2, 2).Value(10d);
        Assert.True(sheet.TryGetCellText(1, 1, out string header));
        sheet.AddPivotTable("A1:B2", "D1", options: new ExcelPivotTableOptions {
            Name = "BooleanHeader",
            RowFields = new[] { header },
            DataFields = new[] { new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum) }
        });

        OdfConversionResult<OdsDocument> conversion = source.ConvertToOdsWithEvidence();
        Assert.Empty(conversion.Value.DataPilotTables);
        Assert.Contains(conversion.Report.ForFeature("pivot-tables"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
    }

    [Fact]
    public void BooleanOdsPivotHeaderReportsLossWhenExcelHeaderTextChanges() {
        OdsDocument source = OdsDocument.Create();
        OdsSheet sheet = source.AddSheet("Data");
        sheet.Cell(0, 0).Boolean(true);
        sheet.Cell(0, 1).Text("Sales");
        sheet.Cell(1, 0).Boolean(false);
        sheet.Cell(1, 1).Number(10);
        OdsDataPilotTable pivot = source.AddDataPilotTable("BooleanHeader", "Data.A1:Data.B2", "Data.D1:Data.E3");
        pivot.AddField("TRUE", "row");
        pivot.AddField("Sales", "data", "sum");

        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence();
        using ExcelDocument target = conversion.Value;
        Assert.Empty(target.Sheets.Single().GetPivotTables());
        Assert.Contains(conversion.Report.ForFeature("pivot-tables"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
    }

    [Fact]
    public void OdsPivotCannotWriteBeyondItsDeclaredTargetRange() {
        OdsDocument source = CreateSimpleOdsPivot("SmallTarget", "Data.D1:Data.D1");

        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence();
        using ExcelDocument target = conversion.Value;
        Assert.Empty(target.Sheets.Single().GetPivotTables());
        Assert.Contains(conversion.Report.ForFeature("pivot-tables"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
    }

    [Theory]
    [InlineData("Data.B1:Data.C3")]
    [InlineData("Data.A2:Data.B4")]
    public void OdsPivotCannotOverwriteItsSourceCells(string targetRange) {
        OdsDocument source = CreateSimpleOdsPivot("OverlappingPivot", targetRange);

        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence();
        using ExcelDocument target = conversion.Value;
        Assert.Empty(target.Sheets.Single().GetPivotTables());
        Assert.Contains(conversion.Report.ForFeature("pivot-tables"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
        Assert.Throws<OdfConversionLossException>(() => source.ConvertToExcelWithEvidence(
            new OdsExcelExportOptions {
                LossPolicy = OfficeLossPolicy.Fail
            }));
    }

    [Fact]
    public void AutomaticNumberGroupsKeepFollowingTheData() {
        using ExcelDocument original = ExcelDocument.Load(Path.Combine(AppContext.BaseDirectory, "Fixtures", "ExcelPivotCorpus", "numeric-group-filter-conformance.xlsx"));
        OdsDocument source = original.ToOds();
        XElement groups = source.Package.GetXml("content.xml").Descendants(OdfNamespaces.Table + "data-pilot-groups").Single();
        groups.SetAttributeValue(OdfNamespaces.Table + "start", "auto");
        groups.SetAttributeValue(OdfNamespaces.Table + "end", "auto");
        source.MarkPartDirty("content.xml");

        using ExcelDocument target = OdsDocument.Load(new MemoryStream(source.ToBytes())).ToExcel();

        ExcelPivotGroupingInfo grouping = target.Sheets.SelectMany(sheet => sheet.GetPivotTables()).SelectMany(pivot => pivot.Groupings).Single();
        Assert.True(grouping.AutoStart);
        Assert.True(grouping.AutoEnd);
        Assert.NotNull(grouping.StartNumber);
        Assert.True(grouping.EndNumber > grouping.StartNumber);
    }

    [Fact]
    public void TheFiltersOfAnOdsPivotCannotCoverItsSource() {
        OdsDocument source = CreateSimpleOdsPivot("FilterOverSource", "Data.B1:Data.C5");
        OdsSheet sheet = source.GetSheet("Data")!;
        sheet.Cell(0, 2).Text("Year");
        sheet.Cell(1, 2).Number(2026);
        OdsDataPilotTable pivot = source.AddDataPilotTable("WithFilter", "Data.A1:Data.C2", "Data.B1:Data.C5");
        pivot.AddField("Year", "page");
        pivot.AddField("Region", "row");
        pivot.AddField("Sales", "data", "sum");

        using ExcelDocument target = source.ToExcel();
        Assert.Empty(target.Sheets.Single().GetPivotTables());
    }

    [Fact]
    public void OdsPivotsCannotOverlapEachOthersGeneratedFootprints() {
        OdsDocument source = CreateSimpleOdsPivot("First", "Data.D1:Data.E3");
        OdsDataPilotTable second = source.AddDataPilotTable("Second", "Data.A1:Data.B2", "Data.E1:Data.F3");
        second.AddField("Region", "row");
        second.AddField("Sales", "data", "sum");

        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence();
        using ExcelDocument target = conversion.Value;
        Assert.Equal("First", Assert.Single(target.Sheets.Single().GetPivotTables()).Name);
        Assert.Contains(conversion.Report.ForFeature("pivot-tables"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
    }

    [Fact]
    public void OdsPivotOutputCannotOverlapAnotherPivotsSource() {
        OdsDocument source = CreateSimpleOdsPivot("First", "Data.D1:Data.E3");
        OdsSheet sheet = source.GetSheet("Data")!;
        sheet.Cell(0, 6).Text("Region");
        sheet.Cell(0, 7).Text("Sales");
        sheet.Cell(1, 6).Text("South");
        sheet.Cell(1, 7).Number(20);
        OdsDataPilotTable second = source.AddDataPilotTable("Second", "Data.G1:Data.H2", "Data.A1:Data.B3");
        second.AddField("Region", "row");
        second.AddField("Sales", "data", "sum");

        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence();
        using ExcelDocument target = conversion.Value;
        Assert.Equal("First", Assert.Single(target.Sheets.Single().GetPivotTables()).Name);
        Assert.Contains(conversion.Report.ForFeature("pivot-tables"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
    }

    [Fact]
    public void EarlierOdsPivotCannotOverwriteALaterSource() {
        OdsDocument source = CreateSimpleOdsPivot("First", "Data.G1:Data.H3");
        OdsSheet sheet = source.GetSheet("Data")!;
        sheet.Cell(0, 6).Text("Region");
        sheet.Cell(0, 7).Text("Sales");
        sheet.Cell(1, 6).Text("South");
        sheet.Cell(1, 7).Number(20);
        OdsDataPilotTable second = source.AddDataPilotTable("Second", "Data.G1:Data.H2", "Data.J1:Data.K3");
        second.AddField("Region", "row");
        second.AddField("Sales", "data", "sum");

        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence();
        using ExcelDocument target = conversion.Value;
        Assert.Equal("Second", Assert.Single(target.Sheets.Single().GetPivotTables()).Name);
        Assert.True(target.Sheets.Single().TryGetCellText(1, 7, out string header));
        Assert.Equal("Region", header);
        Assert.Contains(conversion.Report.ForFeature("pivot-tables"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
    }

    [Fact]
    public void DuplicateOdsAxisFieldIsExplicitLoss() {
        OdsDocument source = CreateSimpleOdsPivot("DuplicateAxis", "Data.D1:Data.G3");
        source.DataPilotTables.Single().AddField("Region", "column");

        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence();
        using ExcelDocument target = conversion.Value;
        Assert.Empty(target.Sheets.Single().GetPivotTables());
        Assert.Contains(conversion.Report.ForFeature("pivot-tables"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
    }

    [Theory]
    [InlineData("sales")]
    [InlineData(" Sales ")]
    public void StaleOdsFieldBindingIsExplicitLoss(string staleName) {
        OdsDocument source = CreateSimpleOdsPivot("StaleBinding", "Data.D1:Data.E3");
        XElement field = source.Package.GetXml("content.xml")
            .Descendants(OdfNamespaces.Table + "data-pilot-field").Last();
        field.SetAttributeValue(OdfNamespaces.Table + "source-field-name", staleName);
        source.MarkPartDirty("content.xml");

        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence();
        using ExcelDocument target = conversion.Value;
        Assert.Empty(target.Sheets.Single().GetPivotTables());
        Assert.Contains(conversion.Report.ForFeature("pivot-tables"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
    }

    [Fact]
    public void RetainedTargetRangesShareThePivotScanBudget() {
        OdsDocument source = OdsDocument.Create();
        OdsSheet sheet = source.AddSheet("Data");
        sheet.Cell(0, 0).Text("Region");
        sheet.Cell(0, 1).Text("Sales");
        sheet.Cell(1, 0).Text("North");
        sheet.Cell(1, 1).Number(10);
        foreach ((string name, string targetRange) in new[] {
            ("First", "Data.D1:Data.E350000"),
            ("Second", "Data.G1:Data.H350000")
        }) {
            OdsDataPilotTable pivot = source.AddDataPilotTable(name, "Data.A1:Data.B2", targetRange);
            pivot.AddField("Region", "row");
            pivot.AddField("Sales", "data", "sum");
        }

        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence();
        using ExcelDocument target = conversion.Value;
        Assert.Single(target.Sheets.Single().GetPivotTables());
        Assert.Contains(conversion.Report.ForFeature("pivot-tables"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
    }

    [Fact]
    public void APivotWithNamedGroupsDoesNotConsumeTheNextPivotBudget() {
        OdsDocument source = OdsDocument.Create();
        OdsSheet sheet = source.AddSheet("Data");
        sheet.Cell(0, 0).Text("Region");
        sheet.Cell(0, 1).Text("Sales");
        sheet.Cell(1, 0).Text("North");
        sheet.Cell(1, 1).Number(10);
        foreach ((string name, string targetRange) in new[] { ("Grouped", "Data.D1:Data.E350000"), ("Plain", "Data.G1:Data.H350000") }) {
            OdsDataPilotTable pivot = source.AddDataPilotTable(name, "Data.A1:Data.B2", targetRange);
            pivot.AddField("Region", "row");
            pivot.AddField("Sales", "data", "sum");
        }
        XNamespace table = "urn:oasis:names:tc:opendocument:xmlns:table:1.0";
        source.Package.GetXml("content.xml").Descendants(table + "data-pilot-field").First().Add(new XElement(table + "data-pilot-groups",
            new XAttribute(table + "source-field-name", "Region"),
            new XElement(table + "data-pilot-group", new XAttribute(table + "name", "Group1"),
                new XElement(table + "data-pilot-group-member", new XAttribute(table + "name", "North")))));
        source.MarkPartDirty("content.xml");

        using ExcelDocument target = OdsDocument.Load(new MemoryStream(source.ToBytes())).ToExcel();
        Assert.Equal("Plain", Assert.Single(target.Sheets.Single().GetPivotTables()).Name);
    }

    [Fact]
    public void RejectedOversizedPivotDoesNotConsumeTheNextPivotBudget() {
        OdsDocument source = OdsDocument.Create();
        OdsSheet sheet = source.AddSheet("Data");
        sheet.Cell(0, 0).Text("Region");
        sheet.Cell(0, 1).Text("Sales");
        sheet.Cell(1, 0).Text("North");
        sheet.Cell(1, 1).Number(10);
        OdsDataPilotTable rejected = source.AddDataPilotTable("Rejected",
            "Data.A1:Data.B450000", "Data.D1:Data.E100001");
        rejected.AddField("Region", "row");
        rejected.AddField("Sales", "data", "sum");
        OdsDataPilotTable accepted = source.AddDataPilotTable("Accepted",
            "Data.A1:Data.B2", "Data.G1:Data.H75000");
        accepted.AddField("Region", "row");
        accepted.AddField("Sales", "data", "sum");

        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence();
        using ExcelDocument target = conversion.Value;
        Assert.Equal("Accepted", Assert.Single(target.Sheets.Single().GetPivotTables()).Name);
        Assert.Contains(conversion.Report.ForFeature("pivot-tables"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
    }

    [Fact]
    public void DuplicateExcelAxisFieldIndexIsExplicitLoss() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        sheet.Cell(1, 1).Value("Region");
        sheet.Cell(1, 2).Value("Sales");
        sheet.Cell(2, 1).Value("North");
        sheet.Cell(2, 2).Value(10d);
        sheet.AddPivotTable("A1:B2", "D1", options: new ExcelPivotTableOptions {
            Name = "SalesPivot",
            RowFields = new[] { "Region" },
            DataFields = new[] { new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum) }
        });
        byte[] bytes = source.ToBytes();
        using (var stream = new MemoryStream()) {
            stream.Write(bytes, 0, bytes.Length);
            using (SpreadsheetDocument package = SpreadsheetDocument.Open(stream, true)) {
                var definition = package.WorkbookPart!.WorksheetParts.Single().PivotTableParts.Single().PivotTableDefinition!;
                definition.RowFields!.AppendChild(new DocumentFormat.OpenXml.Spreadsheet.Field { Index = 0 });
                definition.RowFields.Count = 2;
                definition.Save();
            }
            bytes = stream.ToArray();
        }
        using ExcelDocument imported = ExcelDocument.Load(new MemoryStream(bytes));

        OdfConversionResult<OdsDocument> conversion = imported.ConvertToOdsWithEvidence();
        Assert.Empty(conversion.Value.DataPilotTables);
        Assert.Contains(conversion.Report.ForFeature("pivot-tables"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
    }

    [Fact]
    public void MissingTrailingOdsHeaderIsExplicitLoss() {
        OdsDocument source = OdsDocument.Create();
        OdsSheet sheet = source.AddSheet("Data");
        sheet.Cell(0, 0).Text("Region");
        sheet.Cell(0, 1).Text("Sales");
        sheet.Cell(1, 0).Text("North");
        sheet.Cell(1, 1).Number(10);
        OdsDataPilotTable pivot = source.AddDataPilotTable("MissingHeader",
            "Data.A1:Data.C2", "Data.E1:Data.F3");
        pivot.AddField("Region", "row");
        pivot.AddField("Sales", "data", "sum");

        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence();
        using ExcelDocument target = conversion.Value;
        Assert.Empty(target.Sheets.Single().GetPivotTables());
        Assert.Contains(conversion.Report.ForFeature("pivot-tables"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
    }

    [Fact]
    public void PivotNameThatExcelWouldTrimIsExplicitLoss() {
        OdsDocument source = CreateSimpleOdsPivot(" PivotName ", "Data.D1:Data.E3");

        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence();
        using ExcelDocument target = conversion.Value;
        Assert.Empty(target.Sheets.Single().GetPivotTables());
        Assert.Contains(conversion.Report.ForFeature("pivot-tables"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
    }

    [Fact]
    public void APivotReadsTheFirstOfTwoTablesThatShareItsName() {
        OdsDocument source = CreateSimpleOdsPivot("Pivot", "Data.D1:Data.E3");
        source.AddSheet("Other").Cell(0, 0).Text("Alone");
        source.GetXml("content.xml").Descendants(OdfNamespaces.Table + "table").Last().SetAttributeValue(OdfNamespaces.Table + "name", "Data");
        source.MarkPartDirty("content.xml");

        using ExcelDocument target = source.ConvertToExcelWithEvidence().Value;

        Assert.Equal("Pivot", Assert.Single(target.Sheets.First().GetPivotTables()).Name);
    }

    private static OdsDocument CreateSimpleOdsPivot(string name, string targetRange) {
        OdsDocument source = OdsDocument.Create();
        OdsSheet sheet = source.AddSheet("Data");
        sheet.Cell(0, 0).Text("Region");
        sheet.Cell(0, 1).Text("Sales");
        sheet.Cell(1, 0).Text("North");
        sheet.Cell(1, 1).Number(10);
        OdsDataPilotTable pivot = source.AddDataPilotTable(name, "Data.A1:Data.B2", targetRange);
        pivot.AddField("Region", "row");
        pivot.AddField("Sales", "data", "sum");
        return source;
    }

    [Fact]
    public void DuplicateHeaderAddedAfterPivotCreationRemainsExplicitLoss() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        sheet.Cell(1, 1).Value("Region");
        sheet.Cell(1, 2).Value("Sales");
        sheet.Cell(1, 3).Value("Extra");
        sheet.Cell(2, 1).Value("North");
        sheet.Cell(2, 2).Value(10d);
        sheet.Cell(2, 3).Value("Note");
        sheet.AddPivotTable("A1:C2", "E1", options: new ExcelPivotTableOptions {
            Name = "SalesPivot",
            RowFields = new[] { "Region" },
            DataFields = new[] { new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum) }
        });
        sheet.Cell(1, 3).Value("Region");

        OdfConversionResult<OdsDocument> conversion = source.ConvertToOdsWithEvidence();
        Assert.Empty(conversion.Value.DataPilotTables);
        Assert.Contains(conversion.Report.ForFeature("pivot-tables"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
    }

    [Fact]
    public void DuplicateExcelPivotNamesOnDifferentSheetsRemainExplicitLoss() {
        using ExcelDocument source = ExcelDocument.Create();
        foreach (string name in new[] { "North", "South" }) {
            ExcelSheet sheet = source.AddSheet(name);
            sheet.Cell(1, 1).Value("Region");
            sheet.Cell(1, 2).Value("Sales");
            sheet.Cell(2, 1).Value(name);
            sheet.Cell(2, 2).Value(10d);
            sheet.AddPivotTable("A1:B2", "D1", options: new ExcelPivotTableOptions {
                Name = "SharedName",
                RowFields = new[] { "Region" },
                DataFields = new[] { new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum) }
            });
        }

        OdfConversionResult<OdsDocument> conversion = source.ConvertToOdsWithEvidence();
        Assert.Single(conversion.Value.DataPilotTables);
        Assert.Contains(conversion.Report.ForFeature("pivot-tables"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
    }

    [Fact]
    public void CaseAmbiguousOdsHeadersRemainExplicitPivotLoss() {
        OdsDocument source = OdsDocument.Create();
        OdsSheet sheet = source.AddSheet("Data");
        sheet.Cell(0, 0).Text("Sales");
        sheet.Cell(0, 1).Text("sales");
        sheet.Cell(0, 2).Text("Region");
        sheet.Cell(1, 0).Number(10);
        sheet.Cell(1, 1).Number(20);
        sheet.Cell(1, 2).Text("North");
        OdsDataPilotTable pivot = source.AddDataPilotTable("Ambiguous",
            "Data.A1:Data.C2", "Data.E1:Data.F3");
        pivot.AddField("Region", "row");
        pivot.AddField("sales", "data", "sum");

        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence();
        using ExcelDocument result = conversion.Value;
        Assert.Empty(result.Sheets.Single().GetPivotTables());
        Assert.Contains(conversion.Report.ForFeature("pivot-tables"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
    }

    [Fact]
    public void WhitespaceAmbiguousOdsHeadersRemainExplicitPivotLoss() {
        OdsDocument source = OdsDocument.Create();
        OdsSheet sheet = source.AddSheet("Data");
        sheet.Cell(0, 0).Text("Sales");
        sheet.Cell(0, 1).Text(" Sales ");
        sheet.Cell(0, 2).Text("Region");
        sheet.Cell(1, 0).Number(10);
        sheet.Cell(1, 1).Number(20);
        sheet.Cell(1, 2).Text("North");
        OdsDataPilotTable pivot = source.AddDataPilotTable("Ambiguous",
            "Data.A1:Data.C2", "Data.E1:Data.F3");
        pivot.AddField("Region", "row");
        pivot.AddField("Sales", "data", "sum");

        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence();
        using ExcelDocument result = conversion.Value;
        Assert.Empty(result.Sheets.Single().GetPivotTables());
        Assert.Contains(conversion.Report.ForFeature("pivot-tables"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
    }

    [Fact]
    public void PivotWithStaleCacheHeaderCasingRemainsExplicitLoss() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        sheet.Cell(1, 1).Value("Region");
        sheet.Cell(1, 2).Value("Sales");
        sheet.Cell(2, 1).Value("North");
        sheet.Cell(2, 2).Value(10d);
        sheet.AddPivotTable("A1:B2", "D1", options: new ExcelPivotTableOptions {
            Name = "SalesPivot",
            RowFields = new[] { "Region" },
            DataFields = new[] { new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum) }
        });
        sheet.Cell(1, 1).Value("region");

        OdfConversionResult<OdsDocument> conversion = source.ConvertToOdsWithEvidence();
        Assert.Empty(conversion.Value.DataPilotTables);
        Assert.Contains(conversion.Report.ForFeature("pivot-tables"),
            mapping => mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
        Assert.DoesNotContain(conversion.Report.ForFeature("source-spreadsheet-data-pilot-tables"),
            mapping => mapping.Status == OdfConversionMappingStatus.Unsupported);
    }

    [Fact]
    public void PivotAndNamedRangeKeepOdfSpreadsheetChildOrder() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        sheet.Cell(1, 1).Value("Region");
        sheet.Cell(1, 2).Value("Sales");
        sheet.Cell(2, 1).Value("North");
        sheet.Cell(2, 2).Value(10d);
        sheet.AddPivotTable("A1:B2", "D1", options: new ExcelPivotTableOptions {
            Name = "SalesPivot",
            RowFields = new[] { "Region" },
            DataFields = new[] { new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum) }
        });
        source.SetNamedRange("SalesValues", "'Data'!$B$2:$B$2", save: false);

        OdsDocument converted = source.ConvertToOdsWithEvidence().Value;
        XElement spreadsheet = converted.Package.GetXml("content.xml")
            .Descendants(OdfNamespaces.Office + "spreadsheet").Single();
        XName[] children = spreadsheet.Elements().Select(child => child.Name).ToArray();
        Assert.True(Array.IndexOf(children, OdfNamespaces.Table + "named-expressions")
            < Array.IndexOf(children, OdfNamespaces.Table + "data-pilot-tables"));
        Assert.Single(converted.NamedRanges);
        Assert.Single(converted.DataPilotTables);
        Assert.True(converted.Validate().IsValid);
    }

    [Fact]
    public void ExcelProducedPivotWithOrdinaryVisibleItemsBecomesDataPilot() {
        string path = Path.Combine(AppContext.BaseDirectory, "Fixtures", "microsoft-excel-pivot.xlsx");
        using ExcelDocument source = ExcelDocument.Load(path);
        ExcelPivotTableInfo original = Assert.Single(source.Sheets.Single().GetPivotTables());
        Assert.Contains(original.Fields, field => field.VisibleItems.Count > 0 && field.HiddenItems.Count == 0);

        OdfConversionResult<OdsDocument> conversion = source.ConvertToOdsWithEvidence();
        OdsDataPilotTable mapped = Assert.Single(conversion.Value.DataPilotTables);
        Assert.Equal(original.Name, mapped.Name);
        Assert.Contains(conversion.Report.ForFeature("pivot-tables"),
            mapping => mapping.Status == OdfConversionMappingStatus.Approximated && mapping.Count == 1);
    }

    [Fact]
    public void ExcelProducedDataPilotBecomesWorksheetPivotWithExplicitApproximation() {
        string path = Path.Combine(AppContext.BaseDirectory, "Fixtures", "microsoft-excel-pivot.ods");
        OdsDocument source = OdsDocument.Load(path);

        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence();
        using ExcelDocument target = conversion.Value;
        ExcelPivotTableInfo pivot = Assert.Single(target.Sheets.Single().GetPivotTables());
        Assert.Equal("SalesPivot", pivot.Name);
        Assert.Equal("A1:C5", pivot.SourceRange);
        Assert.Contains("Region", pivot.RowFields);
        Assert.Contains("Month", pivot.ColumnFields);
        Assert.Equal("Sales", Assert.Single(pivot.DataFields).FieldName);
        Assert.Contains(conversion.Report.ForFeature("pivot-tables"),
            mapping => mapping.Status == OdfConversionMappingStatus.Approximated && mapping.Count == 1);
        Assert.DoesNotContain(conversion.Report.ForFeature("source-spreadsheet-data-pilot-tables"),
            mapping => mapping.Status == OdfConversionMappingStatus.Unsupported);
    }

    [Fact]
    public void DataPilotFollowsSheetWhenExcelSanitizesItsName() {
        const string sourceName = "WorksheetNameLongerThanThirtyOneCharacters";
        OdsDocument source = OdsDocument.Create();
        OdsSheet sheet = source.AddSheet(sourceName);
        sheet.Cell(0, 0).Text("Region");
        sheet.Cell(0, 1).Text("Sales");
        sheet.Cell(1, 0).Text("North");
        sheet.Cell(1, 1).Number(10);
        OdsDataPilotTable authored = source.AddDataPilotTable("RenamedPivot",
            sourceName + ".A1:" + sourceName + ".B2",
            sourceName + ".D1:" + sourceName + ".E3");
        authored.AddField("Region", "row");
        authored.AddField("Sales", "data", "sum");

        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence();
        using ExcelDocument target = conversion.Value;
        ExcelSheet mappedSheet = Assert.Single(target.Sheets);
        Assert.NotEqual(sourceName, mappedSheet.Name);
        Assert.Equal("RenamedPivot", Assert.Single(mappedSheet.GetPivotTables()).Name);
        Assert.Contains(conversion.Report.ForFeature("pivot-tables"),
            mapping => mapping.Status == OdfConversionMappingStatus.Approximated && mapping.Count == 1);
    }

    [Fact]
    public void UnsupportedPageFieldRemainsExplicitLoss() {
        OdsDocument source = OdsDocument.Create();
        OdsSheet sheet = source.AddSheet("Data");
        sheet.Cell(0, 0).Text("Region");
        sheet.Cell(0, 1).Text("Sales");
        sheet.Cell(1, 0).Text("North");
        sheet.Cell(1, 1).Number(10);
        OdsDataPilotTable pivot = source.AddDataPilotTable("Filtered", "Data.A1:Data.B2", "Data.D1:Data.E3");
        pivot.AddField("Region", "page");
        pivot.AddField("Sales", "data", "sum");

        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence();
        using ExcelDocument target = conversion.Value;
        Assert.Empty(target.Sheets.Single().GetPivotTables());
        Assert.Contains(conversion.Report.ForFeature("pivot-tables"),
            mapping => mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
        Assert.Throws<OdfConversionLossException>(() => source.ConvertToExcelWithEvidence(
            new OdsExcelExportOptions {
                LossPolicy = OfficeLossPolicy.Fail
            }));
    }

    [Fact]
    public void PivotWhoseGeneratedLocationExceedsWorksheetRemainsExplicitLoss() {
        OdsDocument source = OdsDocument.Create();
        OdsSheet sheet = source.AddSheet("Data");
        sheet.Cell(0, 0).Text("Region");
        sheet.Cell(0, 1).Text("Sales");
        sheet.Cell(1, 0).Text("North");
        sheet.Cell(1, 1).Number(10);
        OdsDataPilotTable pivot = source.AddDataPilotTable("EdgePivot",
            "Data.A1:Data.B2", "Data.XFD1048576:Data.XFD1048576");
        pivot.AddField("Region", "row");
        pivot.AddField("Sales", "data", "sum");

        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence();
        using ExcelDocument result = conversion.Value;
        Assert.Empty(result.Sheets.Single().GetPivotTables());
        Assert.Contains(conversion.Report.ForFeature("pivot-tables"), mapping =>
            mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
    }

    [Fact]
    public void EmptyRepeatedTailOutsidePivotDoesNotDiscardItsConvertedRange() {
        OdsDocument source = OdsDocument.Create();
        OdsSheet sheet = source.AddSheet("Data");
        sheet.Cell(0, 0).Text("Region");
        sheet.Cell(0, 1).Text("Sales");
        sheet.Cell(1, 0).Text("North");
        sheet.Cell(1, 1).Number(10);
        OdsDataPilotTable pivot = source.AddDataPilotTable("SalesPivot", "Data.A1:Data.B2", "Data.D1:Data.E3");
        pivot.AddField("Region", "row");
        pivot.AddField("Sales", "data", "sum");
        XElement table = source.Package.GetXml("content.xml").Descendants(OdfNamespaces.Table + "table").Single();
        table.Add(new XElement(OdfNamespaces.Table + "table-row",
            new XAttribute(OdfNamespaces.Table + "number-rows-repeated", 1_100_000),
            new XElement(OdfNamespaces.Table + "table-cell")));
        source.MarkPartDirty("content.xml");

        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence();
        using ExcelDocument result = conversion.Value;
        Assert.Single(result.Sheets.Single().GetPivotTables());
        Assert.Contains(conversion.Report.ForFeature("expansion-limits"),
            mapping => mapping.Status == OdfConversionMappingStatus.Skipped);
    }

    [Fact]
    public void PivotWithClippedSourceCellRemainsExplicitLoss() {
        OdsDocument source = OdsDocument.Create();
        OdsSheet sheet = source.AddSheet("Data");
        sheet.Cell(0, 0).Text("Region");
        sheet.Cell(0, 1).Text("Sales");
        sheet.Cell(1, 0).Text("North");
        sheet.Cell(1, 1).Number(10);
        OdsDataPilotTable pivot = source.AddDataPilotTable("SalesPivot", "Data.A1:Data.B2", "Data.D1:Data.E3");
        pivot.AddField("Region", "row");
        pivot.AddField("Sales", "data", "sum");

        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence(
            new OdsExcelExportOptions { MaxCells = 3 });
        using ExcelDocument result = conversion.Value;
        Assert.Empty(result.Sheets.Single().GetPivotTables());
        Assert.Contains(conversion.Report.ForFeature("pivot-tables"),
            mapping => mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
    }

    [Theory]
    [InlineData("filtered")]
    [InlineData("numeric-group-filter")]
    [InlineData("date-group-filter")]
    [InlineData("date-group-values-middle")]
    [InlineData("date-quarter-column")]
    public void PivotsSavedByExcelComeBackFromOds(string name) {
        using ExcelDocument source = ExcelDocument.Load(Path.Combine(AppContext.BaseDirectory, "Fixtures", "ExcelPivotCorpus", name + "-conformance.xlsx"));
        ExcelPivotTableInfo[] expected = source.Sheets.SelectMany(sheet => sheet.GetPivotTables()).ToArray();
        Assert.NotEmpty(expected);

        OdfConversionResult<OdsDocument> conversion = source.ConvertToOdsWithEvidence();
        Assert.DoesNotContain(conversion.Report.ForFeature("pivot-tables"), mapping => mapping.Status == OdfConversionMappingStatus.Unsupported);
        OdsDocument reopened = OdsDocument.Load(new MemoryStream(conversion.Value.ToBytes()));
        Assert.True(reopened.Validate().IsValid);
        using ExcelDocument back = reopened.ToExcel();
        using ExcelDocument saved = ExcelDocument.Load(new MemoryStream(back.ToBytes()));
        Assert.Empty(saved.ValidateDocument());
        ExcelPivotTableInfo[] actual = saved.Sheets.SelectMany(sheet => sheet.GetPivotTables()).ToArray();
        Assert.Equal(expected.Select(DescribePivot), actual.Select(DescribePivot));
    }

    // The names of generated date levels are left out, because Excel and this library name them differently.
    private static string DescribePivot(ExcelPivotTableInfo pivot) => string.Join("|", pivot.Name, pivot.SourceSheet, pivot.SourceRange,
        pivot.RowFields.Count, pivot.ColumnFields.Count, string.Join(",", pivot.PageFields),
        string.Join(",", pivot.DataFields.Select(field => field.FieldName + ":" + field.Function)), pivot.ValuesAxis, pivot.ValuesAxisPosition,
        string.Join(",", pivot.Fields.Where(field => field.HiddenItems.Count > 0 || field.SelectedItem != null)
            .Select(field => string.Join("/", field.HiddenItems) + "=" + field.SelectedItem)),
        string.Join(",", pivot.Groupings.Select(group => (group.GroupBy ?? ExcelPivotGroupBy.Range) + ":" + group.StartNumber + ":" + group.EndNumber
            + ":" + group.StartDate + ":" + group.EndDate + ":" + (group.AutoStart ?? true) + ":" + (group.AutoEnd ?? true)).OrderBy(text => text, StringComparer.Ordinal)));

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SeveralPivotValuesAndPageFiltersRoundTrip(bool valuesOnRows) {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        object[][] rows = {
            new object[] { "Region", "Product", "Channel", "Sales" }, new object[] { "North", "Tea", "Web", 10d },
            new object[] { "South", "Coffee", "Shop", 20d }, new object[] { "West", "Tea", "Shop", 30d }
        };
        for (int row = 0; row < rows.Length; row++) {
            for (int column = 0; column < 4; column++) sheet.Cell(row + 1, column + 1).Value(rows[row][column]);
        }
        sheet.AddPivotTable("A1:D4", "F4", options: new ExcelPivotTableOptions {
            Name = "Sales by region",
            RowFields = new[] { "Region" },
            PageFields = new[] { "Product", "Channel" },
            DataOnRows = valuesOnRows,
            ShowRowGrandTotals = false,
            FieldOptions = new[] { new ExcelPivotFieldOptions("Region", hiddenItems: new[] { "West" }), new ExcelPivotFieldOptions("Product", selectedItem: "Tea") },
            DataFields = new[] {
                new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum), new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Average)
            }
        });

        OdfConversionResult<OdsDocument> conversion = source.ConvertToOdsWithEvidence();
        Assert.DoesNotContain(conversion.Report.ForFeature("pivot-tables"), mapping => mapping.Status == OdfConversionMappingStatus.Unsupported);
        OdsDocument reopened = OdsDocument.Load(new MemoryStream(conversion.Value.ToBytes()));
        Assert.True(reopened.Validate().IsValid);
        using ExcelDocument back = reopened.ToExcel();
        ExcelPivotTableInfo pivot = Assert.Single(back["Data"].GetPivotTables());
        Assert.Equal(DescribePivot(Assert.Single(sheet.GetPivotTables())), DescribePivot(pivot));
        Assert.Equal(new[] { "Region" }, pivot.RowSourceFields);
        Assert.Equal(new[] { "Product", "Channel" }, pivot.PageFields);
        Assert.Equal("Tea", pivot.Fields.Single(field => field.FieldName == "Product").SelectedItem);
        Assert.Equal(new[] { "West" }, pivot.Fields.Single(field => field.FieldName == "Region").HiddenItems);
        Assert.False(pivot.RowGrandTotals);
    }

    [Theory]
    [InlineData("text", false)]
    [InlineData("case", true)]
    [InlineData("rounded", true)]
    [InlineData("time", true)]
    [InlineData("boolean", true)]
    public void HiddenPivotItemsThatExcelCannotNameAloneAreReported(string kind, bool reported) {
        OdsDocument source = OdsDocument.Create();
        OdsSheet sheet = source.AddSheet("Data");
        sheet.Cell(0, 0).Text("Item");
        sheet.Cell(0, 1).Text("Sales");
        for (int row = 1; row <= 3; row++) sheet.Cell(row, 1).Number(row * 10);
        sheet.Cell(1, 0).Text("West");
        sheet.Cell(2, 0).Text("North");
        sheet.Cell(3, 0).Text(kind == "case" ? "north" : "South");
        string hidden = "North";
        if (kind == "rounded") {
            sheet.Cell(1, 0).Number(1.1);
            sheet.Cell(2, 0).Number(1.4);
            ShowNumbersRounded(source);
            hidden = "1";
        } else if (kind == "time") {
            sheet.Cell(2, 0).Time(TimeSpan.FromHours(8));
            hidden = sheet.Cell(2, 0).Value.ToString();
        } else if (kind == "boolean") {
            sheet.Cell(1, 0).Number(1);
            sheet.Cell(2, 0).Boolean(true);
            hidden = "1";
        }
        OdsDataPilotTable pivot = source.AddDataPilotTable("Sales", "Data.A1:Data.B4", "Data.D1:Data.E5");
        pivot.AppendField("Item", "row", null, new OdsDataPilotFieldSettings { HiddenMembers = new[] { hidden } });
        pivot.AppendField("Sales", "data", "sum");
        // Both forms of an XML boolean mean the same.
        source.Package.GetXml("content.xml").Descendants(OdfNamespaces.Table + "data-pilot-member").Single()
            .SetAttributeValue(OdfNamespaces.Table + "display", "0");

        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence();
        using ExcelDocument result = conversion.Value;
        Assert.Equal(reported, conversion.Report.ForFeature("pivot-tables").Any(mapping => mapping.Status == OdfConversionMappingStatus.Unsupported));
        if (reported) Assert.Empty(result["Data"].GetPivotTables());
        else Assert.Equal(new[] { "North" }, Assert.Single(result["Data"].GetPivotTables()).Fields.Single(field => field.FieldName == "Item").HiddenItems);
    }

    private static void ShowNumbersRounded(OdsDocument document) {
        foreach (XElement cell in document.Package.GetXml("content.xml").Descendants(OdfNamespaces.Table + "table-cell")) {
            if ((string?)cell.Attribute(OdfNamespaces.Office + "value") is string value && value.Contains('.'))
                cell.Element(OdfNamespaces.Text + "p")!.Value = "1";
        }
        document.MarkPartDirty("content.xml");
    }

    [Fact]
    public void PivotGroupBoundsUseTheValuesBehindRoundedText() {
        OdsDocument source = OdsDocument.Create();
        OdsSheet sheet = source.AddSheet("Data");
        sheet.Cell(0, 0).Text("Size");
        sheet.Cell(0, 1).Text("Sales");
        double[] sizes = { 1.1, 1.4, 1.2 };
        for (int row = 1; row <= 3; row++) {
            sheet.Cell(row, 0).Number(sizes[row - 1]);
            sheet.Cell(row, 1).Number(row);
        }
        ShowNumbersRounded(source);
        OdsDataPilotTable pivot = source.AddDataPilotTable("Sizes", "Data.A1:Data.B4", "Data.D1:Data.E5");
        pivot.AppendField("Size", "row", null, new OdsDataPilotFieldSettings {
            Groups = new OdsDataPilotFieldGroups("Size") { HasBounds = true, Step = 0.1 }
        });
        pivot.AppendField("Sales", "data", "sum");

        using ExcelDocument result = source.ToExcel();
        ExcelPivotGroupingInfo group = Assert.Single(Assert.Single(result["Data"].GetPivotTables()).Groupings);
        Assert.Equal(1.1, group.StartNumber);
        Assert.Equal(1.4, group.EndNumber);
    }

    // The expected settings give the totals that Excel saved with each workbook when LibreOffice calculates the converted pivot.
    [Theory]
    [InlineData("pivot-filter-label", "North,West", "")]
    [InlineData("pivot-label-number-grouped-two-decimal", "2000", "0!=2000")]
    [InlineData("pivot-value-multifield-inner-top1", "", "1=B&0=East|1=A&0=West|1=B&0=South")]
    public void PivotFiltersHideItemsOrLeaveOutTheirRecords(string name, string hidden, string records) {
        using ExcelDocument source = LoadPivotCorpusFile(name);
        OdfConversionResult<OdsDocument> conversion = source.ConvertToOdsWithEvidence();
        Assert.DoesNotContain(conversion.Report.ForFeature("pivot-tables"), mapping => mapping.Status == OdfConversionMappingStatus.Unsupported);
        Assert.Contains(conversion.Report.ForFeature("pivot-filters"), mapping => mapping.Status == OdfConversionMappingStatus.Approximated);

        OdsDocument reopened = OdsDocument.Load(new MemoryStream(conversion.Value.ToBytes()));
        Assert.True(reopened.Validate().IsValid);
        XElement pivot = reopened.Package.GetXml("content.xml").Descendants(OdfNamespaces.Table + "data-pilot-table").Single();
        Assert.Equal(hidden, string.Join(",", pivot.Descendants(OdfNamespaces.Table + "data-pilot-member")
            .Where(member => (string?)member.Attribute(OdfNamespaces.Table + "display") == "false").Select(member => (string?)member.Attribute(OdfNamespaces.Table + "name"))));
        Assert.Equal(records, string.Join("|", pivot.Descendants(OdfNamespaces.Table + "filter-condition").GroupBy(condition => condition.Parent)
            .Select(group => string.Join("&", group.Select(condition => (string?)condition.Attribute(OdfNamespaces.Table + "field-number")
                + (string?)condition.Attribute(OdfNamespaces.Table + "operator") + (string?)condition.Attribute(OdfNamespaces.Table + "value"))))));
    }

    [Fact]
    public void HandPickedPivotGroupsKeepTheirNamesAndMembers() {
        using ExcelDocument source = LoadPivotCorpusFile("manual-group-filter");
        OdsDataPilotFieldSettings[] settings = Assert.Single(source.ToOds().DataPilotTables).Fields
            .Select(field => field.ReadSettings()).OfType<OdsDataPilotFieldSettings>().ToArray();
        Assert.Equal(new[] { "Carrot", "Apple" }, settings.SelectMany(item => item.HiddenMembers));
        OdsDataPilotFieldGroups groups = Assert.Single(settings.Select(item => item.Groups).OfType<OdsDataPilotFieldGroups>());
        Assert.Equal("Product", groups.SourceFieldName);
        Assert.Equal("Fruit:Apple,Pear", string.Join("|", groups.Members.Select(group => group.Key + ":" + string.Join(",", group.Value))));
    }

    [Fact]
    public void HiddenNumbersOfAPivotComeBackFromOds() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        sheet.Cell(1, 1).Value("Rate");
        sheet.Cell(1, 2).Value("Sales");
        for (int row = 2; row < 5; row++) {
            sheet.Cell(row, 1).Value(row / 4d);
            sheet.Cell(row, 1).NumberFormat("0.0%");
            sheet.Cell(row, 2).Value(row * 10d);
        }
        sheet.AddPivotTable("A1:B4", "D1", options: new ExcelPivotTableOptions {
            Name = "Rates", RowFields = new[] { "Rate" }, DataFields = new[] { new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum) },
            FieldOptions = new[] { new ExcelPivotFieldOptions("Rate", hiddenItems: new[] { "0.75" }) }
        });

        using ExcelDocument back = OdsDocument.Load(new MemoryStream(source.ToOds().ToBytes())).ToExcel();
        Assert.Equal(new[] { "0.75" }, Assert.Single(back["Data"].GetPivotTables()).Fields.Single(field => field.FieldName == "Rate").HiddenItems);
    }

    [Fact]
    public void PivotFiltersThatCannotBeCalculatedAreReported() {
        using ExcelDocument source = LoadPivotCorpusFile("pivot-value-top-sum-tie");
        OdfConversionResult<OdsDocument> conversion = source.ConvertToOdsWithEvidence();
        Assert.Empty(conversion.Value.DataPilotTables);
        Assert.Contains(conversion.Report.ForFeature("pivot-tables"), mapping => mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Message != null);
    }

    private static ExcelDocument LoadPivotCorpusFile(string name) =>
        ExcelDocument.Load(Path.Combine(AppContext.BaseDirectory, "Fixtures", "ExcelPivotCorpus", name + "-conformance.xlsx"));

    [Fact]
    public void RealHeaderNamedLikeValuesSentinelStillConverts() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        sheet.Cell(1, 1).Value("Field-1");
        sheet.Cell(1, 2).Value("Sales");
        sheet.Cell(2, 1).Value("North");
        sheet.Cell(2, 2).Value(10d);
        sheet.AddPivotTable("A1:B2", "D1", options: new ExcelPivotTableOptions {
            Name = "SalesPivot",
            RowFields = new[] { "Field-1" },
            DataFields = new[] { new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum) }
        });
        Assert.False(sheet.GetPivotTables().Single().HasValuesAxisField);

        OdfConversionResult<OdsDocument> conversion = source.ConvertToOdsWithEvidence();
        OdsDataPilotTable pivot = Assert.Single(conversion.Value.DataPilotTables);
        Assert.Equal("Field-1", pivot.Fields[0].SourceFieldName);
    }
}
