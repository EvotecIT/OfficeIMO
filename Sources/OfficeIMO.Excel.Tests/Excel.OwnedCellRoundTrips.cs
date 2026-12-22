using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelOwnedCellRoundTripTests {
    private static readonly XNamespace Spreadsheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    [Fact]
    public void FastSaveKeepsImplicitRowAndMarkupCellPositions() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        ExcelGridRow row = sheet.GetOrCreateSheetData().AppendRow();
        row.InsertCompactCell(0, new ExcelStoredCell(1, 0, false, ExcelStoredCellType.Number, "10"), 4);
        var markup = row.Markup.CreateElement(row.Markup.NamespaceId, "c");
        markup.SetAttribute("t", "inlineStr");
        var inline = markup.Append(markup.CreateElement(markup.NamespaceId, "is"));
        inline.Append(inline.CreateElement(inline.NamespaceId, "t")).SetInnerText("middle");
        row.AddMarkupCell(markup).CompactBefore = 1;
        row.HasOrderedCells = false;
        sheet.Cell(2, 3).Value("dirty");

        var timings = new List<string>();
        document.Execution.OnTiming = (operation, _) => timings.Add(operation);
        using var stream = new MemoryStream();
        document.Save(stream);
        if (document.LastSaveDiagnostics.Writer != ExcelSavePackageWriter.SimplePackage) {
            Assert.Equal(ExcelSavePackageWriter.ExtendedPackage, document.LastSaveDiagnostics.Writer);
            Assert.Contains("Save.ExtendedPackage.WriteSimpleWorksheet", timings);
        }

        XElement first = ReadFirstWorksheet(stream).Descendants(Spreadsheet + "row").First();
        Assert.Null(first.Attribute("r"));
        XElement[] cells = first.Elements(Spreadsheet + "c").ToArray();
        Assert.Equal(new string?[] { "A1", null }, cells.Select(cell => (string?)cell.Attribute("r")));
        Assert.Equal(new[] { "10", "middle" }, cells.Select(cell => cell.Value));
    }

    [Fact]
    public void SaveKeepsPhoneticCellDisplayAlongsidePendingEdits() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).Value("東京");
        ExcelGridCell cell = ExcelWorksheetScan.Cells(sheet.GetWorksheetGridIncludingPendingCells()).Single();
        cell.Markup.SetBooleanAttribute("ph", true);
        sheet.Cell(2, 1).Value("pending");

        using var stream = new MemoryStream();
        document.Save(stream);
        XElement phoneticCell = ReadFirstWorksheet(stream).Descendants(Spreadsheet + "c")
            .Single(element => (string?)element.Attribute("r") == "A1");
        Assert.True((bool?)phoneticCell.Attribute("ph"));

        stream.Position = 0;
        using var reopened = ExcelDocument.Load(stream);
        Assert.Equal("東京", reopened["Data"].Cell(1, 1).GetValue<string>());
        Assert.Equal("pending", reopened["Data"].Cell(2, 1).GetValue<string>());
    }

    [Fact]
    public void ClearingCollapsedOutlineRestoresARowWithoutAnExplicitIndex() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        ExcelGridRow row = sheet.GetOrCreateSheetData().AppendRow();
        sheet.Cell(1, 1).Value("held");
        sheet.GroupRows(1, 1, collapsed: true);
        Assert.True(row.Hidden);
        Assert.Equal((byte)1, row.OutlineLevel);

        sheet.ClearRowGroup(1, 1);
        Assert.Null(row.Hidden);
        Assert.Null(row.OutlineLevel);
        Assert.Equal("held", sheet.Cell(1, 1).GetValue<string>());
    }

    [Fact]
    public void LargeTransactionSnapshotLimitAllowsSmallEdits() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).Value("before");

        sheet.ApplyTransactionalMutation(_ => sheet.Cell(1, 1).Value("after"), 1,
            new ExcelMutationPlanOptions { MaxSnapshotCharacters = long.MaxValue }, default);
        Assert.Equal("after", sheet.Cell(1, 1).GetValue<string>());
    }

    [Fact]
    public void DefaultPdfRangeIncludesInternalLinkTargets() {
        using var document = ExcelDocument.Create();
        ExcelSheet links = document.AddSheet("Links");
        ExcelSheet target = document.AddSheet("Target");
        target.Cell(3, 2).Value("First");
        target.Cell(8, 5).Value("Last");
        links.SetInternalLink(1, 1, target, "D6", display: "inside");

        ExcelFeatureReport report = document.InspectFeatures();
        Assert.True(report.Can(ExcelPreflightCapability.ExportPdfReport),
            string.Join(Environment.NewLine, report.GetCapabilityDiagnostics(ExcelPreflightCapability.ExportPdfReport)));

        links.SetInternalLink(2, 1, target, "F6", display: "outside");
        report = document.InspectFeatures();
        Assert.Contains(report.GetCapabilityDiagnostics(ExcelPreflightCapability.ExportPdfReport),
            diagnostic => diagnostic.Contains("outside the default PDF exported range B3:E8", StringComparison.Ordinal));
    }

    [Fact]
    public void WorkbookMergeRewritesReferencesAfterQuotedSheetNamesContainingDoubleQuotes() {
        using var source = ExcelDocument.Create();
        source.AddSheet("A\"B").Cell(1, 1).Value(2);
        source.AddSheet("Sheet1").Cell(1, 1).Value(3);
        source.AddSheet("Report").Cell(1, 1).Formula("'A\"B'!A1+Sheet1!A1");
        using var target = ExcelDocument.Create();
        target.AddSheet("Existing");

        target.MergeWorkbookFrom(source, new ExcelWorkbookMergeOptions {
            CopyMode = ExcelWorksheetCopyMode.Package,
            TargetSheetNames = new Dictionary<string, string> { ["Sheet1"] = "Data" }
        });

        Assert.Equal("'A\"B'!A1+'Data'!A1", target["Report"].GetFormulaText(1, 1));
    }

    [Fact]
    public void SortingKeepsAnImportedValueElementAttribute() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).Value(20);
        sheet.Cell(2, 1).Value(10);
        var value = ExcelWorksheetScan.Cells(sheet.GetWorksheetGridIncludingPendingCells())
            .Single(cell => cell.Reference == "A1").Markup.FirstChild;
        value.SetAttribute(OfficeXmlNamespaces.Xml, "space", "preserve");

        sheet.Range("A1:A2").SortByColumn(1, hasHeaderRow: false);

        using var stream = new MemoryStream();
        document.Save(stream);
        var values = ReadFirstWorksheet(stream).Descendants(Spreadsheet + "v").ToArray();
        Assert.Equal(new[] { "10", "20" }, values.Select(v => v.Value));
        Assert.Null(values[0].Attribute(XNamespace.Xml + "space"));
        Assert.Equal("preserve", (string?)values[1].Attribute(XNamespace.Xml + "space"));
    }

    [Fact]
    public void EmptyRowHeightAndOutlineAttributesAreTreatedAsAbsent() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        ExcelGridRow row = sheet.GetOrCreateSheetData().AppendRow();
        row.RowIndex = 1;
        row.Markup.SetAttribute("ht", string.Empty);
        row.Markup.SetAttribute("outlineLevel", string.Empty);
        sheet.Cell(1, 1).Value(10);
        Assert.Null(row.Height);
        Assert.Null(row.OutlineLevel);
    }

    [Fact]
    public void LargeNonAppendWriteKeepsUntouchedRowsCompact() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        ExcelWorksheetGrid grid = sheet.GetOrCreateSheetData();
        AddCompactRow(grid, 1, 30);
        ExcelGridRow untouched = AddCompactRow(grid, 2, 30);

        sheet.SetValues(Enumerable.Range(1, 20).Select(column => (1, column, (object)(-column))));

        Assert.Equal(30, untouched.CompactCount);
        Assert.Empty(untouched.MarkupCells);
        Assert.Equal(-20, sheet.Cell(1, 20).GetValue<int>());
        Assert.Equal(2030, sheet.Cell(2, 30).GetValue<int>());
    }

    [Fact]
    public void SearchAutoFitAndWorkbookCompareKeepCompactValues() {
        using var left = ExcelDocument.Create();
        using var right = ExcelDocument.Create();
        ExcelSheet sheet = left.AddSheet("Data");
        ExcelSheet other = right.AddSheet("Data");
        ExcelGridRow measured = AddCompactRow(sheet.GetOrCreateSheetData(), 1, 16);
        ExcelGridRow compared = AddCompactRow(other.GetOrCreateSheetData(), 1, 16);
        string? found = null;
        Parallel.Invoke(() => found = sheet.FindFirst("1014"), () => sheet.AutoFitColumns());
        Assert.Equal("N1", found);
        Assert.DoesNotContain(left.CompareWorkbook(right).Differences, item => item.Category == "Cell");
        Assert.Equal(16, measured.CompactCount);
        Assert.Equal(16, compared.CompactCount);
        Assert.Empty(measured.MarkupCells);
    }

    [Fact]
    public void RichTextStyleAndImageReadsKeepCompactCells() {
        byte[] package;
        using (var created = ExcelDocument.Create()) {
            ExcelSheet source = created.AddSheet("Data");
            source.Cell(1, 1).Value("placeholder");
            source.Cell(1, 2).Value(12.5).Bold();
            source.Cell(1, 3).Value(7);
            package = created.ToBytes();
        }
        package = PackageEntries.Replace(package, "xl/sharedStrings.xml",
            $"<sst xmlns=\"{Spreadsheet.NamespaceName}\" count=\"1\" uniqueCount=\"1\"><si><r><rPr><b/></rPr><t>Bold</t></r>"
            + "<r><t xml:space=\"preserve\"> plain</t></r></si></sst>");
        using var document = ExcelDocument.Load(new MemoryStream(package));
        ExcelSheet sheet = document.Sheets[0];
        ExcelGridRow row = sheet.GetOrCreateSheetData().FindRow(1)!;
        Assert.Equal(3, row.CompactCount);
        row.InsertCompactCell(3, ExcelStoredCell.Formula(4, row.CompactCellAt(1).Style, true, "C1*2"), 4);
        Assert.True(row.HasStoredFormulas);

        List<string> compactReads = ReadRichTextStylesAndImage(sheet);

        Assert.Equal(4, row.CompactCount);
        Assert.True(row.HasStoredFormulas);
        Assert.Empty(row.MarkupCellsBesideStoredFormulas);
        Assert.StartsWith("Bold:True| plain:False/", compactReads[0], StringComparison.Ordinal);
        Assert.EndsWith(":True", compactReads[1], StringComparison.Ordinal);
        Assert.EndsWith(":False", compactReads[2], StringComparison.Ordinal);
        Assert.EndsWith(":True", compactReads[3], StringComparison.Ordinal);

        // The same reads of the cells once they are markup.
        row.Cells();
        Assert.Equal(0, row.CompactCount);
        Assert.Equal(compactReads, ReadRichTextStylesAndImage(sheet));
    }

    private static List<string> ReadRichTextStylesAndImage(ExcelSheet sheet) {
        var reads = new List<string>();
        for (int column = 1; column <= 5; column++) {
            ExcelCellStyleInfo style = sheet.Cell(1, column).GetStyle();
            string runs = string.Join("|", sheet.Cell(1, column).GetRichText().Select(_ => _.Text + ":" + _.Bold));
            reads.Add(runs + "/" + style.StyleIndex + ":" + style.Bold);
        }
        // Rendering reads cell text too, which makes markup of a stored formula; the image covers the value cells.
        reads.Add(Encoding.UTF8.GetString(sheet.Range("A1:C1").ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Svg }).Bytes));
        return reads;
    }

    [Fact]
    public void SearchReadsAnExplicitCellAddressEvenWhenTheRowIndexIsMalformed() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        ExcelGridRow row = sheet.GetOrCreateSheetData().AppendRow();
        row.Markup.SetAttribute("r", "invalid");
        ExcelGridCell cell = row.AppendCell("A1");
        cell.ValueType = ExcelCellValueType.String;
        cell.ValueText = "needle";

        Assert.Equal("A1", sheet.FindFirst("needle"));
    }

    [Fact]
    public void ImplicitMarkupKeepsItsPlaceAmongCompactCells() {
        using var document = ExcelDocument.Create();

        ExcelSheet sheet = document.AddSheet("Data");
        ExcelWorksheetGrid grid = sheet.GetOrCreateSheetData();
        ExcelGridRow row = grid.AppendRow();
        row.RowIndex = 1;
        row.HasOrderedCells = false;
        row.InsertCompactCell(0, new ExcelStoredCell(1, 0, false, ExcelStoredCellType.Number, "10"), 4);
        row.InsertCompactCell(1, new ExcelStoredCell(5, 0, false, ExcelStoredCellType.Number, "50"), 4);
        row.InsertCompactCell(2, new ExcelStoredCell(7, 0, false, ExcelStoredCellType.Number, "70"), 4);
        ExcelGridCell implicitCell = row.AddMarkupCell(row.Markup.CreateElement(row.Markup.NamespaceId, "c"));
        implicitCell.ValueText = "60";
        implicitCell.CompactBefore = 2;

        Assert.Equal(3, sheet.PlanDeleteColumns(5).AffectedCells);
        Assert.Same(implicitCell, row.FindMarkupCell(6));
        Assert.Same(implicitCell, row.FindFollowingMarkupCell(3));
        Assert.True(row.ShiftCompactColumns(1, 1, deleting: true));
        Assert.Equal(new[] { "50", "60", "70" }, row.Cells().Select(cell => cell.ValueText));
    }

    [Fact]
    public void ColumnStyleIsInheritedFromTheMatchingDeclarationBlock() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 4).Value(5).Bold();
        uint boldStyle = sheet.Cell(1, 4).GetStyle().StyleIndex;
        var metadata = sheet.GetOrCreateSheetData().Metadata;
        var sheetData = metadata.Child(metadata.NamespaceId, "sheetData");
        AddColumnBlock(1, 0);
        AddColumnBlock(2, boldStyle);

        sheet.Cell(2, 2).Formula("2+3");

        Assert.True(sheet.Cell(2, 2).GetStyle().Bold);
        Assert.Equal(boldStyle, sheet.Cell(2, 2).GetStyle().StyleIndex);

        void AddColumnBlock(uint column, uint style) {
            var columns = metadata.InsertBefore(metadata.CreateElement(metadata.NamespaceId, "cols"), sheetData);
            var definition = columns.Append(columns.CreateElement(metadata.NamespaceId, "col"));
            definition.SetUInt32Attribute("min", column);
            definition.SetUInt32Attribute("max", column);
            definition.SetUInt32Attribute("style", style);
        }
    }

    [Theory]
    [InlineData("r", "invalid")]
    [InlineData("t", "x")]
    [InlineData("cm", "invalid")]
    [InlineData("vm", "invalid")]
    public void MalformedGridShapeIsReportedByMutationDiagnostics(string attribute, string value) {
        using var document = ExcelDocument.Create();
        ExcelWorksheetGrid grid = document.AddSheet("Data").GetOrCreateSheetData();
        ExcelGridRow row = grid.AppendRow();
        row.RowIndex = 1;
        ExcelGridCell cell = row.AppendCell("A1");
        if (attribute == "r") row.Markup.SetAttribute(attribute, value);
        else cell.Markup.SetAttribute(attribute, value);

        Assert.NotEmpty(document.GetMutationDiagnostics(20));
    }

    [Fact]
    public void ArrayFormulaUpdatesTheExistingCellInAnUnorderedImportedRow() {
        using var input = new MemoryStream();
        using (var authored = ExcelDocument.Create()) {
            authored.AddSheet("Data").Cell(1, 1).Value(1);
            authored.Save(input);
        }
        using (var archive = new ZipArchive(input, ZipArchiveMode.Update, leaveOpen: true)) {
            ZipArchiveEntry sheetEntry = archive.GetEntry("xl/worksheets/sheet1.xml")!;
            XElement worksheet;
            using (Stream source = sheetEntry.Open()) worksheet = XElement.Load(source);
            worksheet.Element(Spreadsheet + "sheetData")!.ReplaceNodes(
                new XElement(Spreadsheet + "row", new XAttribute("r", 1),
                    new XElement(Spreadsheet + "c", new XAttribute("r", "C1"),
                        new XElement(Spreadsheet + "v", 31)),
                    new XElement(Spreadsheet + "c", new XAttribute("r", "A1"), new XAttribute("t", "inlineStr"),
                        new XElement(Spreadsheet + "is", new XElement(Spreadsheet + "t", "kept")))));
            using Stream updated = sheetEntry.Open();
            updated.SetLength(0);
            worksheet.Save(updated);
        }
        input.Position = 0;
        using var document = ExcelDocument.Load(input);
        ExcelSheet sheet = document.Sheets[0];

        sheet.SetArrayFormula("C1:D1", "COLUMN()");

        using var output = new MemoryStream(document.ToBytes());
        XElement[] cells = ReadFirstWorksheet(output).Descendants(Spreadsheet + "c").ToArray();
        XElement anchor = Assert.Single(cells, cell => (string?)cell.Attribute("r") == "C1");
        Assert.Equal("COLUMN()", (string?)anchor.Element(Spreadsheet + "f"));
        Assert.Equal("kept", Assert.Single(cells, cell => (string?)cell.Attribute("r") == "A1").Value);
    }

    [Fact]
    public void WideArrayFormulaAppendsWithoutDisplacingExistingMarkupOrCompactValues() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        ExcelGridRow row = AddCompactRow(sheet.GetOrCreateSheetData(), 1, 2);
        ExcelGridCell existing = row.AppendCell("D1");
        existing.ValueText = "40";

        sheet.SetArrayFormula("C1:ANZ1", "COLUMN()");

        Assert.Equal(1001, sheet.Cell(1, 1).GetValue<int>());
        Assert.Equal(1002, sheet.Cell(1, 2).GetValue<int>());
        Assert.Equal("COLUMN()", sheet.GetFormulaText(1, 3));
        Assert.Equal("D1", row.MarkupCells[1].Reference);
        Assert.Equal("ANZ1", row.MarkupCells[row.MarkupCells.Count - 1].Reference);
    }

#if NET
    [Fact]
    [Trait("Category", "Performance")]
    public void CompatibilityRasterDoesNotAllocateAnXmlTreePerPixel() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Raster");
        string[] pixels = Enumerable.Repeat("FF0077AA", 64 * 64).ToArray();
        long before = GC.GetAllocatedBytesForCurrentThread();
        sheet.ApplyCompatibilityCellRaster(pixels, 64, 64);
        long allocated = GC.GetAllocatedBytesForCurrentThread() - before;
        Assert.True(allocated < 7_000_000, $"A 64 by 64 raster allocated {allocated:N0} bytes.");
        ExcelWorksheetGrid grid = sheet.GetOrCreateSheetData();
        Assert.Equal(64, grid.Rows.Count);
        Assert.All(grid.Rows, row => Assert.Equal(64, row.MarkupCells.Count));
        uint? style = grid.Rows[0].MarkupCells[0].StyleIndex;
        Assert.True(style > 0);
        ExcelGridCell last = grid.Rows[63].MarkupCells[63];
        Assert.Equal("BL64", last.Reference);
        Assert.Equal(style, last.StyleIndex);
    }

#endif

    private static ExcelGridRow AddCompactRow(ExcelWorksheetGrid grid, int index, int count) {
        ExcelGridRow row = grid.AppendRow();
        row.RowIndex = (uint)index;
        for (int column = 1; column <= count; column++) {
            row.InsertCompactCell(row.CompactCount,
                new ExcelStoredCell(column, 0, false, ExcelStoredCellType.Number, (index * 1000 + column).ToString()), count);
        }
        return row;
    }

    [Fact]
    public void FormulasBesideStoredValuesFollowInsertedRowsAndSaveInRowOrder() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        for (int row = 1; row <= 6; row++) {
            sheet.Cell(row, 1).Value(row * 10.0);
            sheet.Cell(row, 2).Formula("A" + row + "*2");
        }
        sheet.Cell(8, 1).Formula("SUM(A1:A6)");

        ExcelCellData formula = sheet.Cell(2, 2).GetValue();
        Assert.True(formula.HasFormula);
        Assert.Equal("A2*2", formula.Formula);

        sheet.InsertRows(3, 1);
        sheet.Cell(3, 1).Value(5.0);
        Assert.Equal("A4*2", sheet.Cell(4, 2).GetValue().Formula);
        Assert.Equal("SUM(A1:A7)", sheet.Cell(9, 1).GetValue().Formula);

        // The new row holds only its number until its markup is read; then it takes its place among its neighbours.
        ExcelWorksheetGrid grid = sheet.GetOrCreateSheetData();
        ExcelGridRow inserted = grid.FindRow(3)!;
        Assert.True(inserted.IsVirtual);
        Assert.Equal(grid.FindRow(4)!.Markup, inserted.Markup.NextSibling);

        document.Calculate();
        Assert.Equal(80.0, sheet.Cell(5, 2).GetValue<double>());
        Assert.Equal(215.0, sheet.Cell(9, 1).GetValue<double>());

        using var stream = new MemoryStream();
        document.Save(stream);
        XElement[] rows = ReadFirstWorksheet(stream).Descendants(Spreadsheet + "row").ToArray();
        Assert.Equal(new[] { "1", "2", "3", "4", "5", "6", "7", "9" }, rows.Select(row => (string?)row.Attribute("r")));
        Assert.Equal("A5*2", rows[4].Elements(Spreadsheet + "c").Single(cell => (string?)cell.Attribute("r") == "B5")
            .Element(Spreadsheet + "f")!.Value);

        stream.Position = 0;
        using var reopened = ExcelDocument.Load(stream);
        ExcelSheet reloaded = reopened["Data"];
        Assert.Equal("A7*2", reloaded.Cell(7, 2).GetValue().Formula);
        Assert.Equal(5.0, reloaded.Cell(3, 1).GetValue<double>());
        Assert.Equal(215.0, reloaded.Cell(9, 1).GetValue<double>());
    }

    [Fact]
    public void ParallelReadsKeepOneCellPerAddressBesideStoredFormulas() {
        const int rows = 300;
        for (int attempt = 0; attempt < 10; attempt++) {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            for (int row = 1; row <= rows; row++) {
                sheet.Cell(row, 1).Value((double)row);
                sheet.Cell(row, 2).Formula("A" + row + "*2");
                sheet.Cell(row, 4).Value(row * 10 + 1.0);
            }

            Parallel.For(0, rows * 8, new ParallelOptions { MaxDegreeOfParallelism = 8 }, index => {
                int row = index % rows + 1;
                switch (index % 4) {
                    case 0:
                        Assert.Equal("A" + row + "*2", sheet.Cell(row, 2).GetValue().Formula);
                        break;
                    case 1:
                        Assert.Null(sheet.FindFirst("absent"));
                        break;
                    case 2:
                        Assert.Equal(row, sheet.Cell(row, 1).GetValue<double>());
                        break;
                    default:
                        Assert.Equal(row * 10 + 1, sheet.Cell(row, 4).GetValue<double>());
                        break;
                }
            });

            // Code that reads markup makes it on first use; many such readers of one row make it once.
            ExcelWorksheetGrid grid = sheet.GetOrCreateSheetData();
            Parallel.For(0, rows * 4, new ParallelOptions { MaxDegreeOfParallelism = 8 }, index => {
                ExcelGridRow row = grid.FindRow(index % rows + 1)!;
                Assert.True(row.Markup.Exists);
                Assert.Single(row.MarkupCells);
            });

            using var stream = new MemoryStream();
            document.Save(stream);
            XElement[] saved = ReadFirstWorksheet(stream).Descendants(Spreadsheet + "row").ToArray();
            Assert.Equal(rows, saved.Length);
            for (int row = 1; row <= rows; row++) {
                XElement[] cells = saved[row - 1].Elements(Spreadsheet + "c").ToArray();
                Assert.Equal(new[] { "A" + row, "B" + row, "D" + row }, cells.Select(cell => (string?)cell.Attribute("r")));
                Assert.Equal(row.ToString(System.Globalization.CultureInfo.InvariantCulture), cells[0].Element(Spreadsheet + "v")!.Value);
                Assert.Equal("A" + row + "*2", cells[1].Element(Spreadsheet + "f")!.Value);
                Assert.Equal((row * 10 + 1).ToString(System.Globalization.CultureInfo.InvariantCulture), cells[2].Element(Spreadsheet + "v")!.Value);
            }
        }
    }

    [Fact]
    public async Task ReadsBesideOneWriterKeepEveryWrittenValueAndFormula() {
        const int rows = 200;
        for (int attempt = 0; attempt < 50; attempt++) {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            for (int row = 1; row <= rows; row++) {
                for (int column = 1; column <= 4; column++) sheet.Cell(row, column).Value((double)(row * column));
            }

            int current = 1;
            using var done = new CancellationTokenSource();
            Task writer = OnOwnThread(() => {
                try {
                    for (int row = 1; row <= rows; row++) {
                        Volatile.Write(ref current, row);
                        sheet.Cell(row, 2).Formula("A" + row + "*2");
                        sheet.Cell(row, 1).Value("text " + row);
                        sheet.Cell(row, 4).Formula("B" + row + "+1");
                        sheet.Cell(row, 3).Value(row + 0.5);
                        sheet.ColumnWidth(6 + row % 4, ExcelColumnWidth.Characters(10 + row));
                    }
                } finally {
                    done.Cancel();
                }
            });
            Task autoFit = OnOwnThread(() => {
                // Runs at least once, so the widths are set even when the writer finishes first.
                bool sequential = true;
                do {
                    sheet.AutoFitColumnsFor(AutoFitted, sequential ? ExcelExecutionMode.Sequential : ExcelExecutionMode.Parallel);
                    sequential = !sequential;
                } while (!done.IsCancellationRequested);
            });
            Task[] readers = Enumerable.Range(0, 4).Select(reader => OnOwnThread(() => {
                int index = reader;
                while (!done.IsCancellationRequested) {
                    int row = Volatile.Read(ref current);
                    int column = index % 4 + 1;
                    switch (index++ % 7) {
                        case 0: case 1: _ = sheet.Cell(row, column).GetValue(); break;
                        case 2: case 3: _ = sheet.Cell(row, column).GetValue<string>(); break;
                        case 4: Assert.Null(sheet.FindFirst("absent")); break;
                        case 5: _ = sheet.GetColumnDefinitions(); break;
                        default: foreach (ExcelCellValueInfo _ in sheet.EnumerateCells()) { } break;
                    }
                }
            })).ToArray();
            await Task.WhenAll(readers.Append(writer).Append(autoFit));
            Dictionary<int, double?> widths = ColumnWidths(sheet);

            using var stream = new MemoryStream();
            document.Save(stream);
            stream.Position = 0;
            using var reloaded = ExcelDocument.Load(stream);
            ExcelSheet saved = reloaded.Sheets[0];
            for (int row = 1; row <= rows; row++) {
                Assert.Equal("text " + row, saved.Cell(row, 1).GetValue<string>());
                Assert.Equal("A" + row + "*2", saved.Cell(row, 2).GetValue().Formula);
                Assert.Equal(row + 0.5, saved.Cell(row, 3).GetValue<double>());
                Assert.Equal("B" + row + "+1", saved.Cell(row, 4).GetValue().Formula);
            }
            for (int column = 6; column <= 9; column++) {
                int lastRow = rows - (rows - (column - 6)) % 4;
                Assert.Equal(10D + lastRow, widths[column]);
            }
            foreach (int column in AutoFitted) Assert.True(widths[column] > 0, "Column " + column + " lost its auto-fit width.");
            Assert.Equal(widths, ColumnWidths(saved));
        }
    }

    // The readers and the auto-fit repeat until the writer is done, so the writer must not wait for a pool thread. While
    // the parallel auto-fit repeats, the pool counts its work items as progress and adds no thread, however many wait.
    private static Task OnOwnThread(Action action) =>
        Task.Factory.StartNew(action, CancellationToken.None, TaskCreationOptions.LongRunning, TaskScheduler.Default);

    private static readonly int[] AutoFitted = [1, 2, 3, 4];

    private static Dictionary<int, double?> ColumnWidths(ExcelSheet sheet) {
        var widths = new Dictionary<int, double?>();
        foreach (ExcelColumnInfo column in sheet.GetColumnDefinitions()) {
            for (int index = column.StartIndex; index <= column.EndIndex; index++) widths[index] = column.Width?.ToCharacters(sheet);
        }
        return widths;
    }

    private static XElement ReadFirstWorksheet(Stream stream) {
        stream.Position = 0;
        return PackageEntries.ReadXml(stream, "xl/worksheets/sheet1.xml").Root!;
    }
}
