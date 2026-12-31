using OfficeIMO.Excel;
using OfficeIMO.Excel.Xlsb.Biff12;
using System.Text;
using System.Xml.Linq;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Layout, protection, print, filter and structure edits to a loaded .xlsb workbook.</summary>
public sealed partial class ExcelXlsbLoadedEditsTests {
    private const string Workbook = "xl/workbook.bin";
    private const string Worksheet = "xl/worksheets/sheet1.bin";

    [Fact]
    public void Layout_print_and_protection_edits_are_written_and_can_be_edited_again() {
        using ExcelDocument document = Load(CreateSource());
        ExcelSheet sheet = document["Data"];
        sheet.ColumnWidth(2, ExcelColumnWidth.Characters(33D));
        sheet.ColumnHidden(4, true);
        sheet.SetExactRowHeight(2, OfficeLength.Points(40D));
        sheet.RowHidden(3, true);
        sheet.GroupRows(8, 9);
        sheet.View.Freeze(1, 1);
        sheet.View.ZoomScale = 87U;
        sheet.View.ShowGridlines = false;
        sheet.Range("F2:G3").Merge();
        sheet.TabColor(OfficeColor.Red);
        sheet.PageSetup.Orientation = OfficePageOrientation.Landscape;
        sheet.PageSetup.FitToWidth = 1U;
        sheet.PageSetup.FitToHeight = 0U;
        sheet.PageSetup.Margins(ExcelMarginPreset.Narrow);
        sheet.PageSetup.Footer.Center.Text = "Page &P";
        sheet.Protect();
        document.ProtectWorkbook();
        byte[] saved = AssertSavesSameContent(document);
        // Excel stores one column span even for a grouped row without cells.
        Assert.All(Records(saved, Worksheet).Where(static record => record.Type == 0), static record => Assert.Equal(1, BitConverter.ToInt32(record.Data, 13)));

        // The saved workbook is the source of the next save.
        sheet.ColumnHidden(4, false);
        sheet.RowHidden(3, false);
        sheet.View.ZoomScale = 100U;
        sheet.Range("F2:G3").Unmerge();
        sheet.PageSetup.Orientation = OfficePageOrientation.Portrait;
        sheet.Unprotect();
        AssertSavesSameContent(document);

        // Excel writes 10 00 with gridlines off, and 08 00 after a file without the 0x10 bit made it print them.
        const int brtPrintOptions = 477;
        sheet.PageSetup.HorizontalCentered = true;
        byte[] centered = Save(document);
        Assert.Equal("11-00", PrintOptions(centered));
        foreach (string flags in new[] { "10-00", "08-00", "1F-00" }) {
            byte[] payload = flags.Split('-').Select(static part => Convert.ToByte(part, 16)).ToArray();
            using ExcelDocument read = Load(Rewrite(centered, Worksheet, (record, write) => write(record.Type, record.Type == brtPrintOptions ? payload : record.Data)));
            using ExcelDocument converted = Load(ToXlsx(read));
            Assert.Equal(flags, PrintOptions(Save(converted)));
        }

        static string PrintOptions(byte[] workbook) => BitConverter.ToString(Assert.Single(Records(workbook, Worksheet), static record => record.Type == brtPrintOptions).Data);
    }

    [Fact]
    public void Hiding_a_column_leaves_the_columns_that_share_its_settings_alone() {
        using ExcelDocument created = ExcelDocument.Create();
        created.AddSheet("Data").Cell(1, 1).Value("Text");
        byte[] xlsx = PackageEntries.RewriteXml(created.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsx }), "xl/worksheets/sheet1.xml", static root =>
            root.Elements().First(static node => node.Name.LocalName == "sheetData").AddBeforeSelf(new XElement(root.Name.Namespace + "cols",
                new XElement(root.Name.Namespace + "col", new XAttribute("min", 2), new XAttribute("max", 4), new XAttribute("width", 20), new XAttribute("customWidth", 1)))));
        using ExcelDocument source = Load(xlsx);
        using ExcelDocument document = Load(Save(source));
        document["Data"].ColumnHidden(3, true);
        document["Data"].ColumnHidden(1, true);
        using ExcelDocument saved = Load(AssertSavesSameContent(document));
        Assert.Equal(new[] { "1-1:1", "2-2:0", "3-3:1", "4-4:0" }, PackageEntries.ReadXml(ToXlsx(saved), "xl/worksheets/sheet1.xml").Descendants()
            .Where(static node => node.Name.LocalName == "col").Select(static node => $"{(string?)node.Attribute("min")}-{(string?)node.Attribute("max")}:{(string?)node.Attribute("hidden") ?? "0"}"));
    }

    [Fact]
    public void A_cell_that_changes_type_is_written_even_when_its_stored_value_looks_the_same() {
        using ExcelDocument created = ExcelDocument.Create();
        ExcelSheet sheet = created.AddSheet("Data");
        sheet.Cell(1, 1).Value(false);
        sheet.Cell(2, 1).Value(0D);
        using ExcelDocument document = Load(Save(created));
        document["Data"].Cell(1, 1).Value(42.5D);
        // The first shared string is stored as 0.
        document["Data"].Cell(2, 1).Value("Text");
        using ExcelDocument saved = Load(Save(document));
        Assert.Equal(42.5D, saved["Data"].Cell(1, 1).GetValue<double>());
        Assert.Equal("Text", saved["Data"].Cell(2, 1).GetValue<string>());
    }

    [Fact]
    public void Inserted_and_deleted_rows_and_columns_move_formatted_cells_and_formulas() {
        using ExcelDocument document = Load(CreateSource());
        ExcelSheet sheet = document["Data"];
        sheet.InsertRows(2);
        sheet.InsertColumns(1);
        AssertSavesSameContent(document);
        Assert.Equal("SUM(C3:C4)", Load(Save(document))["Data"].GetFormulaText(6, 3));
        sheet.DeleteRows(2);
        sheet.DeleteColumns(1);
        AssertSavesSameContent(document);
    }

    [Fact]
    public void Moved_cells_leave_no_stale_calculation_chain_or_row_index() {
        const string Chain = "xl/calcChain.bin", Index = "xl/worksheets/binaryIndex1.bin";
        byte[] source = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Documents", "XlsbCorpus", "excel-generated", "basic-values-formula.xlsb"));
        using ExcelDocument document = Load(source);
        ExcelSheet sheet = document.Sheets[0];
        sheet.PageSetup.Orientation = OfficePageOrientation.Landscape;
        byte[] rotated = Save(document);
        Assert.True(PackageEntries.Exists(rotated, Chain) && PackageEntries.Exists(rotated, Index));
        // The index holds byte offsets, which a longer column list shifts.
        sheet.ColumnWidth(2, ExcelColumnWidth.Characters(33D));
        byte[] resized = Save(document);
        Assert.True(PackageEntries.Exists(resized, Chain));
        Assert.False(PackageEntries.Exists(resized, Index));
        sheet.InsertRows(1);
        byte[] moved = Save(document);
        Assert.False(PackageEntries.Exists(moved, Chain) || PackageEntries.Exists(moved, Index));
        Assert.DoesNotContain("calcChain", PackageEntries.ReadText(moved, "[Content_Types].xml"));
        Assert.DoesNotContain("calcChain", PackageEntries.ReadText(moved, "xl/_rels/workbook.bin.rels"));
    }

    [Fact]
    public void Moving_cells_is_refused_while_the_sheet_holds_native_records_that_name_cells() {
        // BrtBeginCellWatches, a watched cell without its column, and the end.
        byte[] source = Rewrite(CreateSource(), Worksheet, static (record, write) => {
            if (record.Type == 130) {
                write(605, Array.Empty<byte>());
                write(607, new byte[4]);
                write(606, Array.Empty<byte>());
            }
            write(record.Type, record.Data);
        });
        using ExcelDocument document = Load(source);
        document["Data"].ColumnWidth(2, ExcelColumnWidth.Characters(20D));
        document["Data"].CopyRange("B2", "D2");
        Assert.Throws<InvalidOperationException>(() => document["Data"].ApplyTransactionalMutation(_ => {
            document["Data"].InsertRows(2);
            throw new InvalidOperationException("Rolled back");
        }, 1, new ExcelMutationPlanOptions(), default));
        AssertSavesSameContent(document);
        document["Data"].InsertRows(2);
        OfficeConversionException refusal = Assert.Throws<OfficeConversionException>(() => Save(document));
        Assert.Contains(refusal.Report.Diagnostics, static finding => finding.Code == "xlsb-write-layout" && finding.Message.Contains("watched cells"));
    }

    [Fact]
    public void Scenarios_watched_cells_and_consolidated_ranges_follow_moved_cells() {
        using ExcelDocument created = Load(CreateSource());
        created.AddSheet("Summary").Cell(1, 1).Value("Total");
        XNamespace main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        byte[] xlsx = PackageEntries.RewriteXml(ToXlsx(created), Worksheet.Replace(".bin", ".xml"), root => {
            XElement cells = root.Elements(main + "sheetData").Single();
            cells.AddAfterSelf(new XElement(main + "scenarios", new XAttribute("current", 1), new XAttribute("sqref", "B5"),
                Scenario("Low", ("B2", "1"), ("B3", "2")), Scenario("High", ("B3", "30"))));
            root.Add(new XElement(main + "cellWatches", new XElement(main + "cellWatch", new XAttribute("r", "B3")), new XElement(main + "cellWatch", new XAttribute("r", "A1"))));
        });
        xlsx = PackageEntries.RewriteXml(xlsx, "xl/worksheets/sheet2.xml", root => root.Elements(main + "sheetData").Single().AddAfterSelf(
            new XElement(main + "dataConsolidate", new XAttribute("function", "count"), new XAttribute("topLabels", 1), new XElement(main + "dataRefs", new XAttribute("count", 2),
                new XElement(main + "dataRef", new XAttribute("ref", "A1:B4"), new XAttribute("sheet", "Data")), new XElement(main + "dataRef", new XAttribute("name", "Rates"))))));
        byte[] source = Save(Load(xlsx));
        // BrtSlc: row, column, two unused values, number format, and the value with its length.
        Assert.Equal("01-00-00-00-01-00-00-00-00-00-00-00-00-00-00-00-00-00-01-00-00-00-31-00",
            BitConverter.ToString(Records(source, Worksheet).First(static record => record.Type == 504).Data));

        using ExcelDocument document = Load(source);
        Assert.Equal(source, Save(document));
        document["Data"].InsertRows(2);
        document["Data"].InsertColumns(1);
        byte[] moved = AssertSavesSameContent(document);
        Assert.Equal(new[] { "C6", "C3", "C4", "C4", "C4", "B1", "B1:C5" }, References(moved));

        // The scenario without cells is gone, and the other one takes its place as the current one.
        using ExcelDocument reloaded = Load(moved);
        reloaded["Data"].DeleteRows(4);
        byte[] deleted = AssertSavesSameContent(reloaded);
        Assert.Equal(new[] { "C5", "C3", "B1", "B1:C4" }, References(deleted));
        Assert.Equal("0", (string?)PackageEntries.ReadXml(ToXlsx(Load(deleted)), Worksheet.Replace(".bin", ".xml")).Descendants(main + "scenarios").Single().Attribute("current"));

        // A renamed worksheet stays the source of the consolidation, with a name that needs an escape too.
        reloaded["Data"].Name = "_x0041_";
        reloaded["_x0041_"].InsertRows(1);
        XElement range = PackageEntries.ReadXml(ToXlsx(Load(Save(reloaded))), "xl/worksheets/sheet2.xml").Descendants(main + "dataRef").First();
        Assert.Equal("_x005F_x0041_!B2:C5", (string?)range.Attribute("sheet") + "!" + (string?)range.Attribute("ref"));

        // Scenarios have up to 32 result cells.
        using ExcelDocument full = Load(Save(Load(PackageEntries.RewriteXml(xlsx, Worksheet.Replace(".bin", ".xml"), root => root.Descendants(main + "scenarios").Single().SetAttributeValue("sqref", "B5:B36")))));
        full["Data"].InsertRows(6);
        Assert.Contains("32 result cells", Assert.Throws<OfficeConversionException>(() => Save(full)).Message);

        XElement Scenario(string name, params (string Cell, string Value)[] inputs) => new(main + "scenario", new XAttribute("name", name), new XAttribute("locked", 1),
            new XAttribute("count", inputs.Length), new XAttribute("user", "Analyst"), new XAttribute("comment", "Estimate"),
            inputs.Select(input => new XElement(main + "inputCells", new XAttribute("r", input.Cell), new XAttribute("val", input.Value))));

        string[] References(byte[] workbook) {
            byte[] converted = ToXlsx(Load(workbook));
            XElement data = PackageEntries.ReadXml(converted, Worksheet.Replace(".bin", ".xml")).Descendants(main + "scenarios").Single().Parent!;
            return data.Descendants(main + "scenarios").Attributes("sqref").Concat(data.Descendants(main + "inputCells").Attributes("r")).Concat(data.Descendants(main + "cellWatch").Attributes("r"))
                .Concat(PackageEntries.ReadXml(converted, "xl/worksheets/sheet2.xml").Descendants(main + "dataRef").Attributes("ref")).Select(static item => item.Value).ToArray();
        }
    }

    [Fact]
    public void A_filter_added_resized_or_removed_keeps_its_hidden_name_in_step() {
        using ExcelDocument document = Load(CreateSource());
        ExcelSheet sheet = document["Data"];
        sheet.Range("A1:B3").AutoFilter();
        Assert.Contains("'Data'!$A$1:$B$3", FilterNames(AssertSavesSameContent(document)));
        // The document doesn't show the hidden name, so a later save has to keep it.
        sheet.Cell(12, 1).Value("later");
        Assert.Contains("'Data'!$A$1:$B$3", FilterNames(AssertSavesSameContent(document)));
        sheet.Range("A1:B4").AutoFilter();
        Assert.Contains("'Data'!$A$1:$B$4", FilterNames(AssertSavesSameContent(document)));
        Assert.True(sheet.Range("A1:B4").AutoFilter().Clear());
        AssertSavesSameContent(document);

        sheet.Range("A1:B4").AutoFilter();
        using ExcelDocument reloaded = Load(Save(document));
        Assert.True(reloaded["Data"].Range("A1:B4").AutoFilter().Clear());
        Assert.Empty(FilterNames(AssertSavesSameContent(reloaded)));
        reloaded["Data"].Cell(12, 1).Value("later still");
        Assert.Empty(FilterNames(AssertSavesSameContent(reloaded)));
        reloaded.SetNamedRange("_FilterDatabase", "'Data'!$A$1:$B$2", reloaded["Data"], save: false);
        Assert.Contains("'Data'!$A$1:$B$2", FilterNames(Save(reloaded)));

        static string[] FilterNames(byte[] workbook) => PackageEntries.ReadXml(ToXlsx(Load(workbook)), "xl/workbook.xml").Descendants()
            .Where(static node => node.Name.LocalName == "definedName" && ((string)node.Attribute("name")!).EndsWith("_FilterDatabase", StringComparison.Ordinal))
            .Select(static node => node.Value.StartsWith("'", StringComparison.Ordinal) ? node.Value : "'" + node.Value.Replace("!", "'!")).ToArray();
    }

    [Fact]
    public void Protection_with_a_salted_password_can_be_changed_and_an_unreadable_one_only_removed() {
        using ExcelDocument created = Load(CreateSource());
        created["Data"].Protect();
        // BrtSheetProtectionIso precedes the classic record that older readers use.
        byte[] source = Rewrite(Save(created), Worksheet, static (record, write) => {
            if (record.Type == 535) write(678, new byte[80]);
            write(record.Type, record.Data);
        });
        using ExcelDocument unreadable = Load(source);
        unreadable["Data"].Protect(new ExcelSheetProtectionOptions { AllowSort = true });
        Assert.Contains("password", Assert.Throws<OfficeConversionException>(() => Save(unreadable)).Message);

        // Newer versions of Excel store a salted hash for both.
        created.ProtectWorkbook();
        byte[] salted = PackageEntries.RewriteXml(PackageEntries.RewriteXml(ToXlsx(created), "xl/workbook.xml", static root => root.Descendants()
            .Single(static node => node.Name.LocalName == "workbookProtection").Add(XElement.Parse($"<a {Hash}/>").Attributes().Select(static item =>
                new XAttribute("workbook" + char.ToUpperInvariant(item.Name.LocalName[0]) + item.Name.LocalName.Substring(1), item.Value)))),
            Worksheet.Replace(".bin", ".xml"), static root => root.Descendants().Single(static node => node.Name.LocalName == "sheetProtection").Add(XElement.Parse($"<a {Hash}/>").Attributes()));
        foreach ((string part, string name) in new[] { ("xl/workbook.xml", "workbookProtection"), (Worksheet.Replace(".bin", ".xml"), "sheetProtection") }) {
            // Settings that are off by default are left out of one of the two.
            Assert.Equal(Attributes(salted, part, name).Where(static item => !item.EndsWith("=0", StringComparison.Ordinal)),
                Attributes(ToXlsx(Load(Save(Load(salted)))), part, name).Where(static item => !item.EndsWith("=0", StringComparison.Ordinal)));
        }
        using ExcelDocument changed = Load(Save(Load(salted)));
        changed["Data"].Protect(new ExcelSheetProtectionOptions { AllowSort = true, Password = "secret" });
        changed.UnprotectWorkbook();
        string[] protection = Attributes(ToXlsx(Load(AssertSavesSameContent(changed))), Worksheet.Replace(".bin", ".xml"), "sheetProtection");
        Assert.Contains("sort=0", protection);
        // The password that was set replaces the salted one.
        Assert.DoesNotContain(protection, static item => item.StartsWith("hashValue", StringComparison.Ordinal));

        static string[] Attributes(byte[] workbook, string part, string name) => PackageEntries.ReadXml(workbook, part).Descendants().Single(node => node.Name.LocalName == name)
            .Attributes().Where(static item => !item.IsNamespaceDeclaration).Select(static item => item.Name.LocalName + "=" + item.Value).OrderBy(static item => item, StringComparer.Ordinal).ToArray();

        using ExcelDocument removed = Load(source);
        removed["Data"].Unprotect();
        Assert.DoesNotContain(Records(AssertSavesSameContent(removed), Worksheet), static record => record.Type is 535 or 678);
    }

    [Fact]
    public void A_name_can_go_with_the_unreadable_formula_that_used_it() {
        using ExcelDocument created = Load(CreateSource());
        created.SetNamedRange("Rate", "'Data'!$A$1", save: false);
        created["Data"].Cell(9, 1).Formula("Rate*ABS(2)");
        byte[] source = HideFormulas(Save(created), Worksheet);

        using ExcelDocument kept = Load(source);
        Assert.Null(kept["Data"].GetFormulaText(9, 1));
        Assert.True(kept.RemoveNamedRange("Rate"));
        OfficeConversionException refusal = Assert.Throws<OfficeConversionException>(() => Save(kept));
        Assert.Contains(refusal.Report.Diagnostics, static finding => finding.Code == "xlsb-write-defined-name" && finding.Message.Contains("Rate"));

        kept["Data"].Cell(9, 1).Value("done");
        // The formula is gone, so nothing unreadable is left behind when the cells move.
        kept["Data"].InsertRows(12);
        using ExcelDocument saved = Load(Save(kept));
        Assert.Null(saved.GetNamedRange("Rate"));
        Assert.Equal("done", saved["Data"].Cell(9, 1).GetValue<string>());
    }

    [Fact]
    public void A_number_format_can_be_added_to_a_workbook_with_low_custom_format_ids() {
        using ExcelDocument created = ExcelDocument.Create();
        created.AddSheet("Data").Cell(1, 1).Value(1.5D);
        created["Data"].Cell(1, 1).NumberFormat = "0.000";
        byte[] xlsx = PackageEntries.Rewrite(created.ToBytes(ExcelFileFormat.Xlsx), "xl/styles.xml", static text => text.Replace("numFmtId=\"164\"", "numFmtId=\"59\""));
        using ExcelDocument converted = Load(xlsx);
        using ExcelDocument document = Load(Save(converted));
        document["Data"].Cell(2, 1).NumberFormat = "0.00000";
        using ExcelDocument saved = Load(Save(document));
        Assert.Equal("0.000", saved["Data"].Cell(1, 1).NumberFormat);
        Assert.Equal("0.00000", saved["Data"].Cell(2, 1).NumberFormat);
    }

    [Fact]
    public void Cells_do_not_move_while_a_formula_that_could_not_be_read_would_lose_its_place() {
        using ExcelDocument created = Load(CreateSource());
        created.SetNamedRange("Rate", "'Data'!$B$2", save: false);
        created["Data"].Cell(8, 1).Value(2D);
        created["Data"].Cell(9, 1).Formula("Rate*ABS(2)");
        created.Calculate();
        byte[] source = HideFormulas(Save(created), Worksheet);

        // A number that moves to the place of a replaced formula and equals its result stays a number.
        using ExcelDocument replaced = Load(source);
        Assert.Equal(2D, replaced["Data"].Cell(9, 1).GetValue<double>());
        replaced["Data"].Cell(9, 1).Value("done");
        replaced["Data"].InsertRows(1);
        Assert.DoesNotContain(Records(Save(replaced), Worksheet), static record => record.Type == 9 && BitConverter.ToInt32(record.Data, 0) == 0);

        using ExcelDocument document = Load(source);
        document["Data"].InsertRows(2);
        Assert.Contains("could not be read", Assert.Throws<OfficeConversionException>(() => Save(document)).Message);
    }

    [Fact]
    public void A_new_default_row_height_applies_to_rows_added_with_it() {
        using ExcelDocument document = Load(CreateSource());
        document["Data"].SetDefaultRowHeight(OfficeLength.Points(30D));
        document["Data"].Cell(20, 1).Value("new");
        byte[] saved = AssertSavesSameContent(document);
        // BrtRowHdr stores the height in twips after the row and its format.
        byte[] row = Records(saved, Worksheet).Single(static record => record.Type == 0 && BitConverter.ToInt32(record.Data, 0) == 19).Data;
        Assert.Equal(600, BitConverter.ToUInt16(row, 8));
    }

    [Fact]
    public void Moving_cells_is_refused_only_while_kept_content_would_name_the_wrong_cells() {
        using ExcelDocument created = ExcelDocument.Create();
        created.AddSheet("Data").Cell(2, 1).Value(1D);
        created["Data"].Cell(3, 1).Formula("A2+1");
        created.AddSheet("Other").Cell(1, 1).Value(2D);
        created.SetNamedRange("Area", "Data!$A$2");
        byte[] plain = Save(created);

        // A published name (fPublished in BrtName) stays a native record. Only one that names cells is in the way.
        byte[] Publish(byte[] workbook) => Rewrite(workbook, Workbook, static (record, write) => {
            if (record.Type == 39) record.Data[1] |= 0x80;
            write(record.Type, record.Data);
        });
        Assert.Contains("'Area'", Refusal(Publish(plain)));
        // PtgRef3d becomes the number 1 and seven unary plus tokens of the same length.
        byte[] constant = Rewrite(plain, Workbook, static (record, write) => {
            int token = record.Type == 39 ? Array.LastIndexOf(record.Data, (byte)0x3A) : -1;
            if (token >= 0) new byte[] { 0x1E, 1, 0, 0x12, 0x12, 0x12, 0x12, 0x12, 0x12 }.CopyTo(record.Data, token);
            write(record.Type, record.Data);
        });
        Assert.Null(Refusal(Publish(constant)));

        // Records before BrtEndSheet: a published range names cells of its own sheet, a consolidation those of any, and an unknown block might.
        static byte[] AddRecords(byte[] workbook, string part, params int[] types) => Rewrite(workbook, part, (record, write) => {
            if (record.Type == 130) foreach (int type in types) write(type, Array.Empty<byte>());
            write(record.Type, record.Data);
        });
        const string Other = "xl/worksheets/sheet2.bin";
        Assert.Contains("published", Refusal(AddRecords(plain, Worksheet, 554, 555)));
        Assert.Null(Refusal(AddRecords(plain, Other, 554, 555)));
        Assert.Contains("consolidation", Refusal(AddRecords(plain, Other, 495, 496)));
        using (ExcelDocument renamed = Load(Rewrite(plain, Other, static (record, write) => {
            if (record.Type == 130) {
                write(495, Array.Empty<byte>());
                write(499, new byte[19].Concat(Encoding.Unicode.GetBytes("Data")).ToArray());
                write(496, Array.Empty<byte>());
            }
            write(record.Type, record.Data);
        }))) {
            renamed["Other"].Cell(5, 1).Value("kept");
            Save(renamed);
            renamed["Data"].Name = "Input";
            Assert.Contains("consolidation", Assert.Throws<OfficeConversionException>(() => Save(renamed)).Message);
        }
        Assert.Contains("newer Excel version", Refusal(AddRecords(plain, Other, 35, 4000, 36)));

        // BrtBeginECParam starts with the source of the value: 1 is a constant and 2 a cell.
        const string WorkbookLinks = "xl/_rels/workbook.bin.rels";
        Assert.Contains("query", Refusal(AddPart(plain, WorkbookLinks, "connections", 0x8B, 0x02, 1, 2)));
        Assert.Null(Refusal(AddPart(plain, WorkbookLinks, "connections", 0x8B, 0x02, 1, 1)));
        Assert.Contains("history", Refusal(AddPart(plain, WorkbookLinks, "revisionHeaders")));
        Assert.Contains("pivot cache", Refusal(Rewrite(plain, Workbook, static (record, write) => {
            // BrtBeginPivotCacheID with the number 1 and a relationship that doesn't exist.
            if (record.Type == 132) write(386, new byte[] { 1, 0, 0, 0, 1, 0, 0, 0, (byte)'x', 0 });
            write(record.Type, record.Data);
        })));

        // Excel makes the list of cells with real-time data again.
        using ExcelDocument live = Load(AddPart(plain, WorkbookLinks, "volatileDependencies"));
        live["Data"].Cell(1, 1).Value("kept");
        Assert.True(PackageEntries.Exists(Save(live), "xl/volatileDependencies.bin"));
        live["Data"].InsertRows(1);
        Assert.False(PackageEntries.Exists(Save(live), "xl/volatileDependencies.bin"));
    }

    [Fact]
    public void Table_columns_can_be_inserted_and_deleted_and_kept_formulas_follow_them() {
        byte[] source;
        using (ExcelDocument created = CreateTableSource()) {
            created.SetNamedFormula("GrossTotal", "SUM(Prices[Gross])", save: false);
            ExcelSheet report = created["Report"];
            report.Cell(1, 1).Formula("SUM(Prices[Gross])");
            report.Cell(2, 1).Formula("SUM(Prices[[Net]:[Gross]])");
            report.Cell(3, 1).Formula("SUM(Prices[Net])");
            report.Cell(4, 1).Formula("ROWS(Prices)+GrossTotal");
            report.Cell(6, 1).Value("Code");
            report.Cell(6, 2).Value("Share");
            report.Cell(7, 1).Value("A");
            report.AddTable("A6:B7", hasHeaderRow: true, name: "Shares");
            report.Table("Shares").CalculatedColumn("Share", "SUM(Prices[Tax])/GrossTotal");
            source = Save(created);
        }

        using ExcelDocument document = Load(source);
        document["Data"].InsertColumns(3);
        byte[] inserted = AssertSavesSameContent(document);
        AssertContent(inserted, new[] { "Code", "Net", "Column3", "Tax", "Gross" }, "SUM(Prices[Gross])", "SUM(Prices[[Net]:[Gross]])", "SUM(Prices[Net])", "ROWS(Prices)+GrossTotal");

        // The next edit starts from the same document, and from the saved file.
        document["Data"].DeleteColumns(2);
        using ExcelDocument reloaded = Load(inserted);
        reloaded["Data"].DeleteColumns(2);
        foreach (ExcelDocument edited in new[] { document, reloaded })
            AssertContent(AssertSavesSameContent(edited), new[] { "Code", "Column3", "Tax", "Gross" }, "SUM(Prices[Gross])", "SUM(#REF!)", "SUM(#REF!)", "ROWS(Prices)+GrossTotal");

        static void AssertContent(byte[] workbook, string[] columns, params string[] formulas) {
            using ExcelDocument saved = Load(workbook);
            Assert.Equal(columns, Assert.Single(saved["Data"].GetTables()).Columns.Select(static column => column.Name));
            Assert.Equal(formulas, Enumerable.Range(1, 4).Select(row => saved["Report"].GetFormulaText(row, 1)));
            Assert.Equal("SUM(Prices[Tax])/GrossTotal", saved["Report"].GetFormulaText(7, 2));
            byte[] xlsx = ToXlsx(saved);
            Assert.Contains("SUM(Prices[Gross])", PackageEntries.ReadText(xlsx, "xl/workbook.xml"));
            Assert.Contains("SUM(Prices[Tax])/GrossTotal", PackageEntries.ReadText(xlsx, "xl/tables/table2.xml"));
        }
    }

    [Fact]
    public void A_column_that_takes_the_name_of_a_deleted_one_is_not_mistaken_for_it() {
        using ExcelDocument created = CreateTableSource();
        ExcelSheet report = created["Report"];
        report.Cell(1, 1).Formula("SUM(Prices[Net])");
        report.Cell(6, 1).Value("Code");
        report.Cell(6, 2).Value("Share");
        report.Cell(7, 1).Value("A");
        report.AddTable("A6:B7", hasHeaderRow: true, name: "Shares");
        report.Table("Shares").CalculatedColumn("Share", "SUM(Prices[Net])*2");
        using ExcelDocument document = Load(Save(created));
        document["Data"].DeleteColumns(2);
        document["Data"].Table("Prices").SetSchema(new[] { "Code", "Net", "Gross" });
        document["Report"].Cell(1, 1).Formula("SUM(Prices[Net])");
        document["Report"].Table("Shares").CalculatedColumn("Share", "SUM(Prices[Net])*2");
        using ExcelDocument saved = Load(Save(document));
        Assert.Contains("SUM(Prices[Net])*2", PackageEntries.ReadText(ToXlsx(saved), "xl/tables/table2.xml"));
        Assert.Equal("SUM(Prices[Net])", saved["Report"].GetFormulaText(1, 1));
        saved.Calculate();
        Assert.Equal(3D, saved["Report"].Cell(1, 1).GetValue<double>());
        Assert.Equal(6D, saved["Report"].Cell(7, 2).GetValue<double>());
    }

    [Fact]
    public void Renaming_a_column_leaves_the_formulas_of_other_columns_alone() {
        using ExcelDocument created = CreateTableSource();
        created["Data"].Table("Prices").SetSchema(new[] { "Code", "Net", "S", "Gross" });
        created["Report"].Cell(1, 1).Formula("_xlfn.IFS(Prices[Gross],1)");
        // An unknown function can be read but not written, so its formula has to stay as it is.
        using ExcelDocument document = Load(Rewrite(Save(created), Workbook, static (record, write) => {
            for (int index = 0; record.Type == 39 && index <= record.Data.Length - 6; index++) {
                if (Encoding.Unicode.GetString(record.Data, index, 6) == "IFS") Encoding.Unicode.GetBytes("NEW").CopyTo(record.Data, index);
            }
            write(record.Type, record.Data);
        }));
        Assert.Equal("_xlfn.NEW(Prices[Gross],1)", document["Report"].GetFormulaText(1, 1));
        document["Data"].Table("Prices").SetSchema(new[] { "Code", "Net", "Duty", "Gross" });
        using ExcelDocument saved = Load(Save(document));
        Assert.Equal("_xlfn.NEW(Prices[Gross],1)", saved["Report"].GetFormulaText(1, 1));
    }

    [Fact]
    public void A_removed_table_column_leaves_a_broken_reference_in_a_formula_that_could_not_be_read_and_stays_for_a_slicer() {
        using ExcelDocument created = CreateTableSource();
        created.SetNamedRange("Rate", "'Data'!$B$2", save: false);
        created["Report"].Cell(1, 1).Formula("ABS(Rate)*SUM(Prices[Gross])+SUM(Prices[[Tax]:[Gross]])");
        byte[] plain = Save(created);
        using ExcelDocument document = Load(HideFormulas(plain, "xl/worksheets/sheet2.bin"));
        Assert.Null(document["Report"].GetFormulaText(1, 1));
        document["Data"].Table("Prices").Resize("A1:C3");
        // With the function corrected, the formula can be read again. An area keeps the columns that are left, as in Excel.
        byte[] saved = Save(document);
        using ExcelDocument read = Load(HideFormulas(saved, "xl/worksheets/sheet2.bin", hide: false));
        Assert.EndsWith("*SUM(#REF!)+SUM(Prices[[Tax]:[Tax]])", read["Report"].GetFormulaText(1, 1));

        // BrtBeginTableSlicerCache: a blank header, then the ids of the column and the table.
        static byte[] Slicer(byte column) => new byte[] { 0x9D, 0x10, 16, 0, 0, 0, 0, column, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0 };
        foreach (byte column in new byte[] { 2, 3 }) {
            using ExcelDocument filtered = Load(AddPart(plain, "xl/_rels/workbook.bin.rels", "slicerCache", Slicer(column)));
            filtered["Data"].DeleteColumns(2);
            if (column == 2) Assert.Contains("a slicer filters it", Assert.Throws<OfficeConversionException>(() => Save(filtered)).Message);
            else Assert.Equal(Slicer(column), PackageEntries.ReadBytes(Save(filtered), "xl/slicerCache.bin"));
        }
        // A column that comes later doesn't take the place of the one that the slicer filters.
        using ExcelDocument replaced = Load(AddPart(plain, "xl/_rels/workbook.bin.rels", "slicerCache", Slicer(4)));
        replaced["Data"].Table("Prices").Resize("A1:C3");
        replaced["Data"].Table("Prices").Resize("A1:D3");
        Assert.Contains("a slicer filters it", Assert.Throws<OfficeConversionException>(() => Save(replaced)).Message);
    }

    private static byte[] AddPart(byte[] workbook, string owner, string kind, params byte[] content) => PackageEntries.RewriteXml(
        PackageEntries.RewriteXml(PackageEntries.Add(workbook, $"xl/{kind}.bin", content), owner, root => root.Add(new XElement(root.Name.Namespace + "Relationship",
            new XAttribute("Id", "rIdKept"), new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/" + kind), new XAttribute("Target", $"/xl/{kind}.bin")))),
        "[Content_Types].xml", root => root.Add(new XElement(root.Name.Namespace + "Override", new XAttribute("PartName", $"/xl/{kind}.bin"),
            new XAttribute("ContentType", "application/vnd.ms-excel." + kind))));

    private static ExcelDocument CreateTableSource() {
        ExcelDocument document = ExcelDocument.Create();
        ExcelSheet data = document.AddSheet("Data");
        string[] columns = { "Code", "Net", "Tax", "Gross" };
        for (int index = 0; index < columns.Length; index++) data.Cell(1, index + 1).Value(columns[index]);
        for (int row = 2; row <= 3; row++) {
            data.Cell(row, 1).Value("Item " + row);
            data.Cell(row, 2).Value(row * 10D);
            data.Cell(row, 3).Value(row - 1D);
        }
        data.AddTable("A1:D3", hasHeaderRow: true, name: "Prices");
        data.Table("Prices").CalculatedColumn("Gross", "[@Net]+[@Tax]");
        document.AddSheet("Report");
        return document;
    }

    private static string? Refusal(byte[] workbook) {
        using ExcelDocument document = Load(workbook);
        Save(document);
        document["Data"].InsertRows(1);
        try {
            Save(document);
            return null;
        } catch (OfficeConversionException refusal) {
            return refusal.Message;
        }
    }

    private static byte[] CreateSource() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).Value("Name");
        sheet.Cell(1, 2).Value("Amount");
        sheet.Cell(2, 1).RichText(new ExcelRichTextRun("Bold") { Bold = true }, new ExcelRichTextRun(" text"));
        sheet.Cell(2, 2).Value(1D);
        sheet.Cell(3, 1).Value("Second");
        sheet.Cell(3, 2).Value(2D);
        sheet.Cell(5, 2).Formula("SUM(B2:B3)");
        sheet.Cell(6, 3).Bold = true;
        sheet.SetExactRowHeight(3, OfficeLength.Points(25D));
        return document.ToBytes(ExcelFileFormat.Xlsb);
    }

    /// <summary>Saves the workbook and checks that the file reads back as the content the document holds.</summary>
    private static byte[] AssertSavesSameContent(ExcelDocument document) {
        // A new file made from the same document shows what an unedited package would hold.
        byte[] fresh;
        using (ExcelDocument copy = Load(ToXlsx(document))) fresh = Save(copy);
        using ExcelDocument expected = Load(fresh);
        using var output = new MemoryStream();
        document.Save(output, ExcelFileFormat.Xlsb);
        using ExcelDocument saved = Load(output.ToArray());
        Assert.Equal(Content(expected), Content(saved));
        return output.ToArray();
    }

    private static string[] Content(ExcelDocument document) {
        byte[] workbook = ToXlsx(document);
        string[] strings = PackageEntries.ReadXml(workbook, "xl/sharedStrings.xml").Root!.Elements().Select(static item => item.ToString(SaveOptions.DisableFormatting)).ToArray();
        XElement sheet = PackageEntries.ReadXml(workbook, "xl/worksheets/sheet1.xml").Root!;
        sheet.Elements().Where(static node => node.Name.LocalName == "dimension").Remove();
        foreach (XElement cell in sheet.Descendants().Where(static node => (string?)node.Attribute("t") == "s")) cell.SetValue(strings[(int)cell.Elements().Single()]);
        sheet.Descendants().Attributes("spans").Remove();
        return sheet.Elements().Concat(PackageEntries.ReadXml(workbook, "xl/workbook.xml").Descendants().Where(static node => node.Name.LocalName == "workbookProtection"))
            .Select(static node => node.ToString()).ToArray();
    }

    private static byte[] Rewrite(byte[] workbook, string part, Action<XlsbRecord, Action<int, byte[]>> rewrite) {
        using var output = new MemoryStream();
        foreach (XlsbRecord record in Records(workbook, part)) rewrite(record, (type, payload) => XlsbRecordWriter.Write(output, type, payload));
        return PackageEntries.Replace(workbook, part, output.ToArray());
    }

    private static IReadOnlyList<XlsbRecord> Records(byte[] workbook, string part) {
        using var input = new MemoryStream(PackageEntries.ReadBytes(workbook, part), writable: false);
        return XlsbRecordReader.ReadAll(input);
    }

    /// <summary>Turns ABS into a function that no version of Excel has, so that its formulas can't be read, or back.</summary>
    private static byte[] HideFormulas(byte[] workbook, string sheet, bool hide = true) {
        byte[] part = PackageEntries.ReadBytes(workbook, sheet);
        byte[] from = { 0x41, 24, 0 }, to = { 0x41, 0xFF, 0x0F }; // PtgFunc and the function number
        if (!hide) (from, to) = (to, from);
        int[] places = Enumerable.Range(0, part.Length - 2).Where(start => part[start] == from[0] && part[start + 1] == from[1] && part[start + 2] == from[2]).ToArray();
        Assert.NotEmpty(places);
        foreach (int place in places) to.CopyTo(part, place);
        return PackageEntries.Replace(workbook, sheet, part);
    }

    // Records that only an .xlsb file can hold are left out.
    private static byte[] ToXlsx(ExcelDocument document) => document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsx, LossPolicy = OfficeLossPolicy.Report });

    private static ExcelDocument Load(byte[] workbook) => ExcelDocument.Load(new MemoryStream(workbook));

    private static byte[] Save(ExcelDocument document) => document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
}
