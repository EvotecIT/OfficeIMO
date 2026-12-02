using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Write;
using System.IO.Compression;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Worksheet tables (list objects) that the native XLSB writers encode as Table parts and the reader projects.</summary>
public sealed class ExcelXlsbTableTests {
    public static IEnumerable<object[]> TableShapes() {
        yield return new object[] { "HeaderAndFilter" };
        yield return new object[] { "StyleFlagsWithoutFilter" };
        yield return new object[] { "NoHeaderRow" };
        yield return new object[] { "TotalsRow" };
        yield return new object[] { "TwoTablesOnOneSheet" };
    }

    [Theory]
    [MemberData(nameof(TableShapes))]
    public void Tables_survive_native_xlsb_save(string shape) {
        byte[] xlsx = CreateXlsx(document => BuildShape(document.AddSheet("Data"), shape));
        ExcelTableInfo[] expected;
        using (ExcelDocument source = ExcelDocument.Load(new MemoryStream(xlsx))) expected = source["Data"].GetTables().ToArray();

        byte[] xlsb = SaveAsXlsb(xlsx);

        using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(xlsb));
        ExcelTableInfo[] actual = reloaded["Data"].GetTables().ToArray();
        Assert.Equal(expected.Length, actual.Length);
        for (int index = 0; index < expected.Length; index++) AssertSameTable(expected[index], actual[index]);
        Assert.Equal(expected.Length, ReadEntryNames(xlsb).Count(name => name.StartsWith("xl/tables/table", StringComparison.Ordinal)));
        if (shape == "TotalsRow") {
            Assert.Equal("SUBTOTAL(109,Sales[Amount])", reloaded["Data"].Cell(5, 3).GetValue().Formula);
            Assert.Equal("Total", reloaded["Data"].Cell(5, 1).GetValue<string>());
        }
    }

    [Fact]
    public void Calculated_columns_and_custom_totals_survive_native_xlsb_save() {
        byte[] xlsx = CreateXlsx(document => {
            ExcelSheet sheet = document.AddSheet("Data");
            WriteRows(sheet, 1, 1, new[] { "Region", "Amount", "Double" },
                new object[] { "North", 10 }, new object[] { "South", 20 }, new object[] { "East", 30 });
            for (int row = 2; row <= 4; row++) sheet.Cell(row, 3).SetFormula("Sales[@Amount]*2");
            sheet.Cell(5, 1).SetValue("Total");
            sheet.Cell(5, 3).SetFormula("SUM(Sales[Double])/2");
            sheet.AddTable("A1:C5", hasHeader: true, name: "Sales", style: ExcelTableStyle.TableStyleMedium2, includeAutoFilter: false);
        }, package => {
            // The public table API has no calculated-column or custom-totals setters; state them in the table definition.
            Table table = SingleTable(package);
            table.TotalsRowCount = 1U;
            table.TotalsRowShown = true;
            TableColumn[] columns = table.TableColumns!.Elements<TableColumn>().ToArray();
            columns[0].TotalsRowLabel = "Total";
            columns[2].Append(new CalculatedColumnFormula("Sales[@Amount]*2"));
            columns[2].TotalsRowFunction = TotalsRowFunctionValues.Custom;
            columns[2].Append(new TotalsRowFormula("SUM(Sales[Double])/2"));
        });

        using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(SaveAsXlsb(xlsx)));
        ExcelSheet data = reloaded["Data"];
        TableColumn doubled = data.SdkWorksheetPart().TableDefinitionParts.Single().Table!.TableColumns!.Elements<TableColumn>().Last();
        Assert.Equal("Sales[@Amount]*2", doubled.CalculatedColumnFormula?.Text);
        Assert.Equal(TotalsRowFunctionValues.Custom, doubled.TotalsRowFunction?.Value);
        Assert.Equal("SUM(Sales[Double])/2", doubled.TotalsRowFormula?.Text);
        Assert.Equal("Sales[@Amount]*2", data.Cell(3, 3).GetValue().Formula);
        Assert.Equal("SUM(Sales[Double])/2", data.Cell(5, 3).GetValue().Formula);
        Assert.Equal("Total", data.Cell(5, 1).GetValue<string>());
    }

    [Fact]
    public void Table_local_references_and_array_constants_in_table_formulas_survive_native_xlsb_save() {
        byte[] xlsx = CreateXlsx(document => {
            ExcelSheet sheet = document.AddSheet("Data");
            WriteRows(sheet, 1, 1, new[] { "Region", "Amount", "Double" },
                new object[] { "North", 10 }, new object[] { "South", 20 }, new object[] { "East", 30 });
            sheet.Cell(5, 1).SetValue("Total");
            sheet.AddTable("A1:C5", hasHeader: true, name: "Sales", style: ExcelTableStyle.TableStyleMedium2, includeAutoFilter: false);
        }, package => {
            Table table = SingleTable(package);
            table.TotalsRowCount = 1U;
            table.TotalsRowShown = true;
            TableColumn[] columns = table.TableColumns!.Elements<TableColumn>().ToArray();
            columns[0].TotalsRowLabel = "Total";
            // Inside its own table definition a calculated column may leave the table name out.
            columns[2].Append(new CalculatedColumnFormula("[@Amount]*2"));
            columns[2].TotalsRowFunction = TotalsRowFunctionValues.Custom;
            columns[2].Append(new TotalsRowFormula("SUM({1,2})"));
        });

        using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(SaveAsXlsb(xlsx)));

        TableColumn doubled = reloaded["Data"].SdkWorksheetPart().TableDefinitionParts.Single().Table!.TableColumns!.Elements<TableColumn>().Last();
        Assert.Equal("Sales[@Amount]*2", doubled.CalculatedColumnFormula?.Text);
        Assert.Equal("SUM({1,2})", doubled.TotalsRowFormula?.Text);
    }

    [Fact]
    public void Table_top_ten_filters_survive_native_xlsb_save_and_allow_table_edits() {
        byte[] source = SaveAsXlsb(CreateXlsx(document => {
            ExcelSheet sheet = document.AddSheet("Data");
            BuildShape(sheet, "HeaderAndFilter");
            // The public filter API has no top-ten criteria for tables; state them in the table definition.
            OfficeIMO.OpenXml.Internal.OfficeXmlNode table = Assert.Single(OfficeIMO.Excel.OpenXml.ExcelPartRef.Worksheet(sheet)
                .PartsOfKind(OfficeIMO.Excel.OpenXml.ExcelPartKind.Table)).Root;
            OfficeIMO.OpenXml.Internal.OfficeXmlNode filter = default;
            foreach (OfficeIMO.OpenXml.Internal.OfficeXmlNode child in table.Children()) {
                if (child.LocalName == "autoFilter") filter = child;
            }
            OfficeIMO.OpenXml.Internal.OfficeXmlNode column = filter.Append(filter.CreateElement(OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.SpreadsheetML, "filterColumn"));
            column.SetAttribute("colId", "2");
            OfficeIMO.OpenXml.Internal.OfficeXmlNode top10 = column.Append(column.CreateElement(OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.SpreadsheetML, "top10"));
            top10.SetAttribute("top", "1");
            top10.SetAttribute("percent", "0");
            top10.SetAttribute("val", "2");
        }));

        byte[] edited;
        using (ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(source))) {
            // Read the engine's own table markup: a saved copy of a loaded XLSB would block its native rewrite.
            OfficeIMO.OpenXml.Internal.OfficeXmlNode loadedTable = Assert.Single(OfficeIMO.Excel.OpenXml.ExcelPartRef.Worksheet(loaded["Data"])
                .PartsOfKind(OfficeIMO.Excel.OpenXml.ExcelPartKind.Table)).Root;
            OfficeIMO.OpenXml.Internal.OfficeXmlNode loadedColumn = Assert.Single(MarkupChildren(Assert.Single(MarkupChildren(loadedTable, "autoFilter")), "filterColumn"));
            OfficeIMO.OpenXml.Internal.OfficeXmlNode top10 = loadedColumn.Children().First();
            Assert.Equal("top10", top10.LocalName);
            Assert.Equal(2D, double.Parse(top10.Attribute("val")!, System.Globalization.CultureInfo.InvariantCulture));
            loaded["Data"].SetTableStyle("Sales", ExcelTableStyle.TableStyleLight9);
            edited = loaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
        }

        using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(edited));
        Table table = reloaded["Data"].SdkWorksheetPart().TableDefinitionParts.Single().Table!;
        Assert.Equal("TableStyleLight9", table.TableStyleInfo?.Name?.Value);
        Assert.IsType<Top10>(Assert.Single(table.AutoFilter!.Elements<FilterColumn>()).FirstChild);
    }

    [Fact]
    public void Reordering_table_columns_of_a_loaded_xlsb_is_refused() {
        byte[] source = SaveAsXlsb(CreateXlsx(document => BuildShape(document.AddSheet("Data"), "HeaderAndFilter")));
        using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(source));
        OfficeIMO.OpenXml.Internal.OfficeXmlNode tableRoot = Assert.Single(OfficeIMO.Excel.OpenXml.ExcelPartRef.Worksheet(loaded["Data"])
            .PartsOfKind(OfficeIMO.Excel.OpenXml.ExcelPartKind.Table)).Root;
        var columns = new List<OfficeIMO.OpenXml.Internal.OfficeXmlNode>();
        foreach (OfficeIMO.OpenXml.Internal.OfficeXmlNode child in tableRoot.Children()) {
            if (child.LocalName != "tableColumns") continue;
            foreach (OfficeIMO.OpenXml.Internal.OfficeXmlNode column in child.Children()) columns.Add(column);
        }
        // Retained formulas address table columns by position, so moving a column id would retarget them.
        string firstId = columns[0].Attribute("id")!, secondId = columns[1].Attribute("id")!;
        columns[0].SetAttribute("id", secondId);
        columns[1].SetAttribute("id", firstId);

        NotSupportedException error = Assert.Throws<NotSupportedException>(() => loaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb }));
        Assert.Contains("reorder columns", error.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void Defined_names_with_structured_references_survive_native_xlsb_save() {
        byte[] xlsx = CreateXlsx(document => {
            BuildShape(document.AddSheet("Data"), "HeaderAndFilter");
        }, package => {
            Workbook workbook = package.WorkbookPart!.Workbook;
            DefinedNames names = workbook.DefinedNames ??= new DefinedNames();
            names.Append(new DefinedName { Name = "SalesAmounts", Text = "Sales[Amount]" });
            names.Append(new DefinedName { Name = "SalesTotal", Text = "SUM(Sales[Amount])" });
        });

        using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(SaveAsXlsb(xlsx)));

        // Names are decoded after the table parts, so their structured references resolve.
        DefinedName[] loaded = reloaded.SdkWorkbookPart().Workbook.DefinedNames!.Elements<DefinedName>().ToArray();
        Assert.Equal("Sales[Amount]", Assert.Single(loaded, name => name.Name?.Value == "SalesAmounts").Text);
        Assert.Equal("SUM(Sales[Amount])", Assert.Single(loaded, name => name.Name?.Value == "SalesTotal").Text);
    }

    [Fact]
    public void Names_and_formulas_for_tables_kept_native_stay_native() {
        byte[] generated = SaveAsXlsb(CreateXlsx(document => {
            BuildShape(document.AddSheet("Data"), "TwoTablesOnOneSheet");
            document.AddSheet("Report").Cell(1, 1).SetFormula("SUM(Sales[Amount])");
            document.SetNamedFormula("SalesTotal", "SUM(Sales[Amount])", save: false);
        }));
        // Make the sibling table part unreadable: the worksheet then keeps both of its tables native.
        byte[] source = ReplaceEntry(generated, "xl/tables/table2.bin", new byte[] { 0xAB, 0x02, 0x03, 0x00 });

        byte[] saved;
        using (ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(source))) {
            Assert.Empty(loaded["Data"].GetTables());
            // A projected name or formula would point at a Sales table the model does not contain.
            // Read the engine's own workbook markup: a saved copy of a loaded XLSB would block its native rewrite.
            foreach (OfficeIMO.OpenXml.Internal.OfficeXmlNode names in MarkupChildren(loaded.WorkbookPartRoot.Root, "definedNames")) {
                Assert.DoesNotContain(MarkupChildren(names, "definedName"), name => name.Attribute("name") == "SalesTotal");
            }
            Assert.True(string.IsNullOrEmpty(loaded["Report"].GetFormulaText(1, 1)));
            loaded["Report"].Cell(2, 1).SetValue("edited");
            saved = loaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
        }

        // The native name and both table parts survive the save unchanged.
        Assert.Contains(OfficeIMO.Excel.Xlsb.XlsbWorkbookReader.Load(saved).DefinedNames, name => name.Name == "SalesTotal");
        Assert.Equal(ReadEntry(source, "xl/tables/table1.bin"), ReadEntry(saved, "xl/tables/table1.bin"));
        Assert.Equal(ReadEntry(source, "xl/tables/table2.bin"), ReadEntry(saved, "xl/tables/table2.bin"));
    }

    private static byte[] ReplaceEntry(byte[] package, string name, byte[] content) {
        using var output = new MemoryStream();
        using (var source = new ZipArchive(new MemoryStream(package), ZipArchiveMode.Read))
        using (var target = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true)) {
            foreach (ZipArchiveEntry entry in source.Entries) {
                byte[] bytes = entry.FullName == name ? content : ReadEntry(package, entry.FullName);
                using Stream written = target.CreateEntry(entry.FullName).Open();
                written.Write(bytes, 0, bytes.Length);
            }
        }
        return output.ToArray();
    }

    [Fact]
    public void Structured_references_keep_spaces_inside_column_names() {
        byte[] xlsx = CreateXlsx(document => {
            ExcelSheet sheet = document.AddSheet("Data");
            WriteRows(sheet, 1, 1, new[] { "Amount", " Amount " }, new object[] { 1, 10 }, new object[] { 2, 20 });
            sheet.AddTable("A1:B3", hasHeader: true, name: "Sales", style: ExcelTableStyle.TableStyleMedium2, includeAutoFilter: false);
            sheet.Cell(5, 1).SetFormula("SUM(Sales[[ Amount ]])");
        });

        using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(SaveAsXlsb(xlsx)));

        // " Amount " is its own column; trimming it would sum the first column instead.
        Assert.Equal("SUM(Sales[[ Amount ]])", reloaded["Data"].Cell(5, 1).GetValue().Formula);
    }

    [Fact]
    public void A_new_workbook_saved_as_xlsb_with_a_table_and_a_comment_saves_again_after_an_edit() {
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsb");
        try {
            using (ExcelDocument document = ExcelDocument.Create()) {
                ExcelSheet sheet = document.AddSheet("Data");
                BuildShape(sheet, "HeaderAndFilter");
                // The table takes the first relationship id; the comment parts are added after it.
                sheet.SetComment("E1", "Checked", "Alice");
                document.Save(path);
                sheet.Cell(2, 1).SetValue("West");
                document.Save();
            }

            using ExcelDocument reloaded = ExcelDocument.Load(path);
            Assert.Equal("West", reloaded["Data"].Cell(2, 1).GetValue<string>());
            Assert.Equal("Sales", Assert.Single(reloaded["Data"].GetTables()).Name);
            Assert.Equal("Checked", Assert.Single(reloaded["Data"].GetComments()).Text);
        } finally {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void Editing_cells_of_a_loaded_xlsb_keeps_its_native_table_parts(bool insideTable) {
        byte[] source = SaveAsXlsb(CreateXlsx(document => BuildShape(document.AddSheet("Data"), "TwoTablesOnOneSheet")));

        int row = insideTable ? 3 : 20;
        byte[] edited;
        using (ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(source))) {
            loaded["Data"].Cell(row, 2).SetValue("West");
            edited = loaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
            if (!insideTable) Assert.True(loaded.IsSdkDeferred);
        }

        Assert.Equal(ReadEntry(source, "xl/tables/table1.bin"), ReadEntry(edited, "xl/tables/table1.bin"));
        Assert.Equal(ReadEntry(source, "xl/tables/table2.bin"), ReadEntry(edited, "xl/tables/table2.bin"));
        using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(edited));
        Assert.Equal("West", reloaded["Data"].Cell(row, 2).GetValue<string>());
        Assert.Equal(new[] { "Sales", "Regions" }, reloaded["Data"].GetTables().Select(table => table.Name).ToArray());
    }

    [Fact]
    public void Restyling_a_table_of_a_loaded_xlsb_rewrites_only_that_table_part() {
        byte[] source = SaveAsXlsb(CreateXlsx(document => BuildShape(document.AddSheet("Data"), "TwoTablesOnOneSheet")));

        byte[] edited;
        using (ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(source))) {
            loaded["Data"].SetTableStyle("Regions", ExcelTableStyle.TableStyleDark3, showFirstColumn: true, showRowStripes: false);
            edited = loaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
        }

        Assert.Equal(ReadEntry(source, "xl/tables/table1.bin"), ReadEntry(edited, "xl/tables/table1.bin"));
        Assert.NotEqual(ReadEntry(source, "xl/tables/table2.bin"), ReadEntry(edited, "xl/tables/table2.bin"));
        using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(edited));
        ExcelTableInfo regions = reloaded["Data"].GetTables().Single(table => table.Name == "Regions");
        Assert.Equal("TableStyleDark3", regions.StyleName);
        Assert.True(regions.ShowFirstColumn);
        Assert.False(regions.ShowRowStripes);
        Assert.Equal("TableStyleMedium2", reloaded["Data"].GetTables().Single(table => table.Name == "Sales").StyleName);
    }

    [Fact]
    public void Restyling_a_table_preserves_revision_records_on_the_table_and_its_columns() {
        const string part = "xl/tables/table1.bin";
        byte[] source = SaveAsXlsb(CreateXlsx(document => BuildShape(document.AddSheet("Data"), "HeaderAndFilter")));
        using var revised = new MemoryStream();
        revised.Write(source, 0, source.Length);
        using (var archive = new ZipArchive(revised, ZipArchiveMode.Update, leaveOpen: true)) {
            var entry = archive.GetEntry(part)!;
            IReadOnlyList<XlsbRecord> records;
            using (Stream contents = entry.Open()) records = XlsbRecordReader.ReadAll(contents);
            entry.Delete();
            using Stream output = archive.CreateEntry(part).Open();
            int identity = 0;
            foreach (XlsbRecord record in records) {
                if (record.Type is XlsbWorksheetTableWriter.BrtBeginList or XlsbWorksheetTableWriter.BrtBeginListCol) {
                    XlsbRecordWriter.Write(output, 37, Array.Empty<byte>());
                    XlsbRecordWriter.Write(output, 3072, new Guid(++identity, 0, 0, new byte[8]).ToByteArray());
                    XlsbRecordWriter.Write(output, 38, Array.Empty<byte>());
                }
                XlsbRecordWriter.Write(output, record.Type, record.Data);
            }
        }

        using ExcelDocument document = ExcelDocument.Load(new MemoryStream(revised.ToArray()));
        document["Data"].SetTableStyle("Sales", ExcelTableStyle.TableStyleLight9);
        byte[] edited = document.ToBytes(ExcelFileFormat.Xlsb);

        Assert.Equal(ReadTableRevisionIdentities(revised.ToArray(), part), ReadTableRevisionIdentities(edited, part));
        using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(edited));
        Assert.Equal("TableStyleLight9", Assert.Single(reopened["Data"].GetTables()).StyleName);
    }

    [Fact]
    public void Adding_a_table_to_a_loaded_xlsb_is_refused_instead_of_dropped() {
        byte[] source = SaveAsXlsb(CreateXlsx(document => BuildShape(document.AddSheet("Data"), "HeaderAndFilter")));
        using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(source));
        ExcelSheet sheet = loaded["Data"];
        sheet.Cell(10, 1).SetValue("Code");
        sheet.Cell(11, 1).SetValue("A");
        sheet.AddTable("A10:A11", hasHeader: true, name: "Codes");

        NotSupportedException error = Assert.Throws<NotSupportedException>(() => loaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb }));
        Assert.Contains("add or remove tables", error.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void Excel_authored_tables_and_structured_references_load_from_xlsb() {
        using ExcelDocument document = ExcelDocument.Load(ExcelFixture("tables.xlsb"));
        ExcelSheet sheet = document["Data"];

        ExcelTableInfo table = Assert.Single(sheet.GetTables());
        Assert.Equal("Sales", table.Name);
        Assert.Equal("A1:C5", table.Range);
        Assert.Equal("TableStyleMedium2", table.StyleName);
        Assert.True(table.HasHeaderRow);
        Assert.True(table.TotalsRowShown);
        Assert.True(table.HasAutoFilter);
        Assert.Equal(new[] { ("Region", (string?)null), ("Product", null), ("Amount", "sum") },
            table.Columns.Select(column => (column.Name, column.TotalsRowFunction)));
        Assert.Equal("SUBTOTAL(109,Sales[Amount])", sheet.Cell(5, 3).GetValue().Formula);
        Assert.Equal(ExcelAuthoredFormulas, ReadFormulas(sheet));
    }

    [Fact]
    public void Editing_an_excel_authored_xlsb_keeps_its_table_part_and_encodes_new_structured_references() {
        byte[] source = File.ReadAllBytes(ExcelFixture("tables.xlsb"));

        byte[] edited;
        using (ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(source))) {
            loaded["Data"].Cell(2, 1).SetValue("West");
            loaded["Data"].Cell(8, 1).SetFormula("SUM(Sales[[#Totals],[Amount]])+COUNTA(Sales[[#Headers],[Region]])");
            edited = loaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
        }

        Assert.Equal(ReadEntry(source, "xl/tables/table1.bin"), ReadEntry(edited, "xl/tables/table1.bin"));
        using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(edited));
        ExcelSheet sheet = reloaded["Data"];
        Assert.Equal("West", sheet.Cell(2, 1).GetValue<string>());
        Assert.Equal(ExcelAuthoredFormulas, ReadFormulas(sheet));
        Assert.Equal("SUM(Sales[[#Totals],[Amount]])+COUNTA(Sales[[#Headers],[Region]])", sheet.Cell(8, 1).GetValue().Formula);
        Assert.Equal("A1:C5", Assert.Single(sheet.GetTables()).Range);
    }

    [Fact]
    public void Restyling_an_excel_authored_xlsb_table_preserves_its_filter_and_formulas() {
        const string part = "xl/tables/table1.bin";
        byte[] source = File.ReadAllBytes(ExcelFixture("tables.xlsb"));
        using ExcelDocument document = ExcelDocument.Load(new MemoryStream(source));
        document["Data"].SetTableStyle("Sales", ExcelTableStyle.TableStyleLight9);
        byte[] edited = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });

        Assert.Equal(ReadTableRevisionIdentities(source, part), ReadTableRevisionIdentities(edited, part));
        using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(edited));
        ExcelSheet sheet = reopened["Data"];
        ExcelTableInfo table = Assert.Single(sheet.GetTables());
        Assert.Equal("Sales", table.Name);
        Assert.Equal("A1:C5", table.Range);
        Assert.Equal("TableStyleLight9", table.StyleName);
        Assert.True(table.HasAutoFilter);
        Assert.Equal("SUBTOTAL(109,Sales[Amount])", sheet.Cell(5, 3).GetValue().Formula);
        Assert.Equal(ExcelAuthoredFormulas, ReadFormulas(sheet));
    }

    private static string[] ReadTableRevisionIdentities(byte[] package, string part) {
        using var stream = new MemoryStream(ReadEntry(package, part), writable: false);
        IReadOnlyList<XlsbRecord> records = XlsbRecordReader.ReadAll(stream);
        return records.Select((record, index) => (record, index)).Where(item => item.record.Type == 3072)
            .Select(item => Convert.ToBase64String(item.record.Data) + "|" + records[item.index + 2].Type).ToArray();
    }

    // Formulas Excel wrote in A7:E7 of the fixture, one per PtgList column and row shape.
    private static readonly string[] ExcelAuthoredFormulas = {
        "SUM(Sales[Amount])", "SUM(Sales[[#Totals],[Amount]])", "COUNTA(Sales[#All])", "SUM(Sales[[Product]:[Amount]])", "ROWS(Sales)"
    };

    private static string?[] ReadFormulas(ExcelSheet sheet) =>
        Enumerable.Range(1, 5).Select(column => sheet.Cell(7, column).GetValue().Formula).ToArray();

    private static string ExcelFixture(string name) =>
        Path.Combine(AppContext.BaseDirectory, "Documents", "XlsbCorpus", "excel-generated", name);

    private static void BuildShape(ExcelSheet sheet, string shape) {
        WriteRows(sheet, 1, 1, new[] { "Region", "Product", "Amount" },
            new object[] { "North", "Apples", 10 }, new object[] { "South", "Pears", 20 }, new object[] { "East", "Plums", 30 });
        switch (shape) {
            case "HeaderAndFilter":
                sheet.AddTable("A1:C4", hasHeader: true, name: "Sales", style: ExcelTableStyle.TableStyleMedium2, includeAutoFilter: true);
                break;
            case "StyleFlagsWithoutFilter":
                sheet.AddTable("A1:C4", hasHeader: true, name: "Sales", style: ExcelTableStyle.TableStyleLight9, includeAutoFilter: false);
                sheet.SetTableStyle("Sales", ExcelTableStyle.TableStyleLight9, showFirstColumn: true, showLastColumn: true,
                    showRowStripes: false, showColumnStripes: true);
                break;
            case "NoHeaderRow":
                sheet.AddTable("A2:C4", hasHeader: false, name: "Sales", style: ExcelTableStyle.TableStyleMedium9, includeAutoFilter: false);
                break;
            case "TotalsRow":
                sheet.AddTable("A1:C4", hasHeader: true, name: "Sales", style: ExcelTableStyle.TableStyleMedium2, includeAutoFilter: true);
                sheet.SetTableTotalsByName("Sales", new Dictionary<string, ExcelTableTotalsFunction> { ["Amount"] = ExcelTableTotalsFunction.Sum });
                break;
            case "TwoTablesOnOneSheet":
                sheet.AddTable("A1:C4", hasHeader: true, name: "Sales", style: ExcelTableStyle.TableStyleMedium2, includeAutoFilter: true);
                WriteRows(sheet, 1, 5, new[] { "Code", "Region name" }, new object[] { "N", "North" }, new object[] { "S", "South" });
                sheet.AddTable("E1:F3", hasHeader: true, name: "Regions", style: ExcelTableStyle.TableStyleLight1, includeAutoFilter: false);
                break;
            default:
                throw new ArgumentOutOfRangeException(nameof(shape), shape, null);
        }
    }

    private static void WriteRows(ExcelSheet sheet, int row, int column, string[] header, params object[][] rows) {
        for (int index = 0; index < header.Length; index++) sheet.Cell(row, column + index).SetValue(header[index]);
        for (int line = 0; line < rows.Length; line++) {
            for (int index = 0; index < rows[line].Length; index++) sheet.Cell(row + 1 + line, column + index).SetValue(rows[line][index]);
        }
    }

    private static void AssertSameTable(ExcelTableInfo expected, ExcelTableInfo actual) {
        Assert.Equal(expected.Name, actual.Name);
        Assert.Equal(expected.DisplayName, actual.DisplayName);
        Assert.Equal(expected.Range, actual.Range);
        Assert.Equal(expected.StyleName, actual.StyleName);
        Assert.Equal(expected.HasHeaderRow, actual.HasHeaderRow);
        Assert.Equal(expected.TotalsRowShown, actual.TotalsRowShown);
        Assert.Equal(expected.HasAutoFilter, actual.HasAutoFilter);
        Assert.Equal(expected.ShowFirstColumn, actual.ShowFirstColumn);
        Assert.Equal(expected.ShowLastColumn, actual.ShowLastColumn);
        Assert.Equal(expected.ShowRowStripes, actual.ShowRowStripes);
        Assert.Equal(expected.ShowColumnStripes, actual.ShowColumnStripes);
        Assert.Equal(expected.Columns.Select(column => (column.Name, column.TotalsRowFunction)),
            actual.Columns.Select(column => (column.Name, column.TotalsRowFunction)));
    }

    private static byte[] CreateXlsx(Action<ExcelDocument> build) {
        using ExcelDocument document = ExcelDocument.Create();
        build(document);
        return document.ToBytes();
    }

    /// <summary>Builds a workbook, then edits the saved package with the SDK for markup the public API does not author.</summary>
    private static byte[] CreateXlsx(Action<ExcelDocument> build, Action<DocumentFormat.OpenXml.Packaging.SpreadsheetDocument> edit) =>
        SdkPackageSnapshot.Edit(CreateXlsx(build), edit);

    private static List<OfficeIMO.OpenXml.Internal.OfficeXmlNode> MarkupChildren(OfficeIMO.OpenXml.Internal.OfficeXmlNode parent, string localName) {
        var children = new List<OfficeIMO.OpenXml.Internal.OfficeXmlNode>();
        foreach (OfficeIMO.OpenXml.Internal.OfficeXmlNode child in parent.Children()) {
            if (child.LocalName == localName) children.Add(child);
        }
        return children;
    }

    private static Table SingleTable(DocumentFormat.OpenXml.Packaging.SpreadsheetDocument package) =>
        package.WorkbookPart!.WorksheetParts.Single().TableDefinitionParts.Single().Table!;

    private static byte[] SaveAsXlsb(byte[] xlsx) {
        using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(xlsx));
        return loaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
    }

    private static string[] ReadEntryNames(byte[] package) {
        using var archive = new ZipArchive(new MemoryStream(package), ZipArchiveMode.Read);
        return archive.Entries.Select(entry => entry.FullName).ToArray();
    }

    private static byte[] ReadEntry(byte[] package, string name) {
        using var archive = new ZipArchive(new MemoryStream(package), ZipArchiveMode.Read);
        using Stream stream = archive.GetEntry(name)!.Open();
        using var copy = new MemoryStream();
        stream.CopyTo(copy);
        return copy.ToArray();
    }
}
