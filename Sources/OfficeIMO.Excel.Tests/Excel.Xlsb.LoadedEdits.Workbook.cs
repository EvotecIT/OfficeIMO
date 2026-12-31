using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Write;
using System.Text;
using System.Xml.Linq;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Named styles, themes, macros and protection of a loaded .xlsb workbook as a whole.</summary>
public sealed partial class ExcelXlsbLoadedEditsTests {
    private const string Hash = "algorithmName='SHA-512' hashValue='AQIDBAUGBwg=' saltValue='CQoLDA==' spinCount='100000'";

    [Fact]
    public void A_named_style_and_a_theme_are_added_to_a_workbook_from_Excel() {
        byte[] source = Asset("XlsbCorpus", "excel-generated", "styles-dates-formulas.xlsb");
        using ExcelDocument original = Load(source);
        using ExcelDocument document = Load(source);
        document.DefineNamedStyle("Total line", new ExcelStyleDefinition { Bold = true, BackgroundColor = OfficeColor.Red });
        document.Sheets[0].ApplyNamedStyle("Total line", "Z90:Z91");
        document.ApplyTheme(OfficeTheme.Boardroom);

        byte[] saved = Save(document);
        using ExcelDocument reloaded = Load(saved);
        Assert.Contains(reloaded.GetNamedStyles(), static style => style.Name == "Total line");
        Assert.True(reloaded.Sheets[0].Cell(90, 26).GetStyle().Bold);
        byte[] before = ToXlsx(document), after = ToXlsx(reloaded);
        Assert.True(XNode.DeepEquals(PackageEntries.ReadXml(before, "xl/styles.xml").Root, PackageEntries.ReadXml(after, "xl/styles.xml").Root));
        string theme = PackageEntries.Names(after).Single(static name => name.StartsWith("xl/theme/theme", StringComparison.Ordinal));
        Assert.Equal("Boardroom", (string?)PackageEntries.ReadXml(after, theme).Root!.Attribute("name"));
        // The cell formats of the source keep their places, so every other cell keeps its look.
        byte[][] formats = CellFormats(source).Select(static record => record.Data).ToArray();
        Assert.Equal(formats, CellFormats(saved).Take(formats.Length).Select(static record => record.Data));

        // Both kinds of format have the same record; those of the cells come behind BrtBeginCellXFs.
        static IEnumerable<XlsbRecord> CellFormats(byte[] workbook) => Records(workbook, "xl/styles.bin").SkipWhile(static record => record.Type != 617).Where(static record => record.Type == 47);
    }

    /// <summary>With a version of a built-in theme, Excel shows that theme and not the one in the file.</summary>
    [Theory]
    [InlineData(ExcelFileFormat.Xlsb, false)]
    [InlineData(ExcelFileFormat.Xlsx, false)]
    [InlineData(ExcelFileFormat.Xlsx, true)]
    public void A_changed_theme_replaces_the_built_in_theme_of_a_workbook_from_Excel(ExcelFileFormat format, bool opensPackage) {
        byte[] source = Asset("XlsbCorpus", "excel-generated", "styles-dates-formulas.xlsb");
        if (format == ExcelFileFormat.Xlsx) source = ToXlsx(Load(source));
        Assert.NotEqual("0", Version(source));
        using ExcelDocument document = Load(source);
        if (opensPackage) Assert.True(document.Sheets[0].WorksheetMetadataRoot.Exists);
        Assert.Equal(Version(source), Version(document.ToBytes(new ExcelSaveOptions { Format = format })));

        document.ApplyTheme(OfficeTheme.Boardroom);

        Assert.Equal("0", Version(document.ToBytes(new ExcelSaveOptions { Format = format })));

        string Version(byte[] workbook) => format == ExcelFileFormat.Xlsb
            ? BitConverter.ToUInt32(Records(workbook, "xl/workbook.bin").Single(static record => record.Type == 153).Data, 4).ToString(System.Globalization.CultureInfo.InvariantCulture)
            : (string?)PackageEntries.ReadXml(workbook, "xl/workbook.xml").Descendants().Single(static node => node.Name.LocalName == "workbookPr").Attribute("defaultThemeVersion") ?? "0";
    }

    [Fact]
    public void An_imported_sheet_keeps_its_table_chart_rules_formulas_and_cell_styles() {
        using ExcelDocument other = ExcelDocument.Create();
        ExcelSheet origin = other.AddSheet("Origin");
        origin.Cell(1, 1).Value("Region");
        origin.Cell(1, 2).Value("Sales");
        for (int row = 2; row < 7; row++) {
            origin.Cell(row, 1).Value("Region " + row);
            origin.Cell(row, 2).Value(row * 10d);
        }
        origin.Cell(8, 2).Formula("SUM(B2:B6)");
        origin.AddTable("A1:B6", true, "Sales");
        origin.AddChart(OfficeChartType.ColumnClustered, "A1:B6");
        origin.Range("B2:B6").ConditionalFormat().ColorScale(OfficeColor.Red, OfficeColor.Green);
        other.DefineNamedStyle("Theirs", new ExcelStyleDefinition { Bold = true, BackgroundColor = OfficeColor.Yellow });
        origin.ApplyNamedStyle("Theirs", "A6:B6");
        using ExcelDocument document = Load(Asset("XlsbCorpus", "excel-generated", "tables.xlsb"));

        document.ImportSheet(origin, "Imported", options: new ExcelSheetImportOptions { CopyMode = ExcelWorksheetCopyMode.Package });
        using ExcelDocument saved = Load(Save(document));

        Assert.Equal(Describe(origin), Describe(saved["Imported"]));

        static string[] Describe(ExcelSheet sheet) {
            // A new formula is marked for calculation.
            IEnumerable<string> Content(IEnumerable<XElement> roots) => roots.SelectMany(static root => root.DescendantsAndSelf()).Select(node => node.Name.LocalName + " "
                + string.Join(" ", node.Attributes().Where(static item => !item.IsNamespaceDeclaration && item.Name.LocalName != "ca").Select(static item => item.Name.LocalName + "=" + item.Value).OrderBy(static item => item, StringComparer.Ordinal))
                + (node.HasElements ? "" : " " + node.Value));
            using ExcelDocument alone = ExcelDocument.Create();
            alone.ImportSheet(sheet, "Alone", options: new ExcelSheetImportOptions { CopyMode = ExcelWorksheetCopyMode.Package });
            byte[] package = ToXlsx(alone);
            string chart = PackageEntries.Names(package).Single(static name => name.IndexOf("/charts/chart", StringComparison.Ordinal) >= 0);
            string table = PackageEntries.Names(package).Single(static name => name.StartsWith("xl/tables/table", StringComparison.Ordinal));
            var cells = Enumerable.Range(1, 8).SelectMany(static row => new[] { (row, 1), (row, 2) }).Select(cell => {
                var style = sheet.Cell(cell.row, cell.Item2).GetStyle();
                return $"{cell}: {sheet.Cell(cell.row, cell.Item2).GetValue().Value} {style.Bold} {style.FillColorArgb}";
            });
            XElement worksheet = PackageEntries.ReadXml(package, "xl/worksheets/sheet1.xml").Root!;
            return Content(new[] { PackageEntries.ReadXml(package, chart).Root! }).Concat(cells)
                .Concat(Content(worksheet.Descendants().Where(static node => node.Name.LocalName is "conditionalFormatting" or "f")))
                .Append((string?)PackageEntries.ReadXml(package, table).Root!.Attribute("ref") ?? "").ToArray();
        }
    }

    [Theory]
    [InlineData(ExcelFileFormat.Xlsb, false)]
    [InlineData(ExcelFileFormat.Xlsx, false)]
    [InlineData(ExcelFileFormat.Xlsb, true)]
    public void Imported_cells_keep_named_styles_and_store_only_real_differences_as_their_own(ExcelFileFormat format, bool otherFont) {
        XNamespace main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        using ExcelDocument created = ExcelDocument.Create();
        created.AddSheet("Origin");
        using ExcelDocument other = Load(PackageEntries.RewriteXml(created.ToBytes(), "xl/styles.xml", root => {
            if (otherFont) root.Descendants(main + "name").First().SetAttributeValue("val", "Courier New");
        }));
        ExcelSheet origin = other["Origin"];
        origin.Cell(1, 1).Value("Plain");
        origin.Cell(2, 1).Value("Styled");
        origin.Cell(3, 1).Value("Direct").Bold(true).FillColor(OfficeColor.Yellow);
        other.DefineNamedStyle("Theirs", new ExcelStyleDefinition { Italic = true, BackgroundColor = OfficeColor.Orange });
        origin.ApplyNamedStyle("Theirs", "A2:A2");
        byte[] source = Asset("XlsbCorpus", "excel-generated", "tables.xlsb");
        using ExcelDocument document = Load(format == ExcelFileFormat.Xlsb ? source : ToXlsx(Load(source)));
        var options = new ExcelSheetImportOptions { CopyMode = ExcelWorksheetCopyMode.Package };

        document.ImportSheet(origin, "Imported", options: options);
        document.ImportSheet(origin, "Again", options: options);
        byte[] stored = format == ExcelFileFormat.Xlsb ? Save(document) : document.ToBytes();
        using ExcelDocument saved = Load(stored);
        XElement styles = PackageEntries.ReadXml(ToXlsx(saved), "xl/styles.xml").Root!;

        string[] names = styles.Descendants(main + "cellStyle").Select(static style => (string)style.Attribute("name")!).ToArray();
        Assert.Equal(new[] { "Normal", "Theirs" }, names);
        Assert.Equal(2, styles.Element(main + "cellStyleXfs")!.Elements().Count());
        // A source with another default font keeps it, and nothing else, as the plain cell's own.
        Assert.Equal(new[] { otherFont ? "Normal: Font" : "Normal: ", "Theirs: Fill Font", "Normal: Fill Font" }, new[] { 1, 2, 3 }.Select(Stored));

        string Stored(int row) {
            XElement cell = PackageEntries.ReadXml(ToXlsx(saved), "xl/worksheets/sheet2.xml").Descendants(main + "c")
                .Single(item => (string?)item.Attribute("r") == "A" + row);
            XElement xf = styles.Element(main + "cellXfs")!.Elements().ElementAt((int?)cell.Attribute("s") ?? 0);
            var own = xf.Attributes().Where(static item => item.Name.LocalName.StartsWith("apply", StringComparison.Ordinal) && item.Value is ("1" or "true"))
                .Select(static item => item.Name.LocalName.Substring(5)).OrderBy(static item => item, StringComparer.Ordinal);
            string parent = (string)styles.Descendants(main + "cellStyle").Single(style => (string?)style.Attribute("xfId") == (string?)xf.Attribute("xfId")).Attribute("name")!;
            return parent + ": " + string.Join(" ", own);
        }
    }

    [Fact]
    public void A_dynamic_array_is_added_beside_pictures_in_cells() {
        byte[] source = Asset("XlsbCorpus", "excel-generated", "pictures-in-cells.xlsb");
        using ExcelDocument document = Load(source);
        document.Sheets[0].SetDynamicArrayFormula("K60", "SEQUENCE(3)");

        byte[] workbook = ToXlsx(Load(Save(document)));
        XElement[] cells = PackageEntries.ReadXml(workbook, "xl/worksheets/sheet1.xml").Descendants().Where(static node => node.Name.LocalName == "c").ToArray();
        Assert.NotNull(cells.Single(static cell => (string?)cell.Attribute("r") == "K60").Attribute("cm"));
        XElement[] pictures = PackageEntries.ReadXml(ToXlsx(Load(source)), "xl/worksheets/sheet1.xml").Descendants().Where(static node => node.Attribute("vm") != null).ToArray();
        Assert.NotEmpty(pictures);
        Assert.Equal(pictures.Select(static cell => (string?)cell.Attribute("r")), cells.Where(static cell => cell.Attribute("vm") != null).Select(static cell => (string?)cell.Attribute("r")));
    }

    [Fact]
    public void Macros_are_added_replaced_and_removed_and_a_copied_sheet_gets_its_own_module() {
        byte[] source = Asset("ExcelPreservationCorpus", "excel-populated-macro.xlsb");
        using ExcelDocument document = Load(source);
        byte[] project = document.GetVbaProjectBytes()!;
        document.DuplicateSheet(document.Sheets[0], "Copy one");
        document.DuplicateSheet(document.Sheets[0], "Copy two");
        using ExcelDocument copied = Load(Save(document));
        Assert.True(copied.HasVbaProject);
        string?[] modules = PackageEntries.Names(ToXlsx(copied)).Where(static name => name.StartsWith("xl/worksheets/sheet", StringComparison.Ordinal))
            .Select(name => (string?)PackageEntries.ReadXml(ToXlsx(copied), name).Descendants().SingleOrDefault(static node => node.Name.LocalName == "sheetPr")?.Attribute("codeName")).ToArray();
        Assert.Equal(modules.Length, modules.Distinct(StringComparer.OrdinalIgnoreCase).Count());

        copied.RemoveVbaProject();
        byte[] without = Save(copied);
        Assert.DoesNotContain(PackageEntries.Names(without), static name => name.IndexOf("vba", StringComparison.OrdinalIgnoreCase) >= 0);

        using ExcelDocument plain = Load(CreateSource());
        plain.SetVbaProjectBytes(project);
        using ExcelDocument added = Load(Save(plain));
        Assert.Equal(project, added.GetVbaProjectBytes());
    }

    [Fact]
    public void Sheets_copied_beside_a_replaced_macro_project_get_modules_unless_it_has_them() {
        byte[] source = Asset("ExcelPreservationCorpus", "excel-populated-macro.xlsb");
        using ExcelDocument document = Load(source);
        OfficeVbaProject project = OfficeVbaProject.Load(document.GetVbaProjectBytes()!);
        project.AddModule("Added", "Attribute VB_Name = \"Added\"\r\n");
        document.SetVbaProjectBytes(project.Write().ToBytes());
        document.DuplicateSheet(document.Sheets[0], "Copy");
        using ExcelDocument copied = Load(Save(document));
        string[] names = CodeNames(copied);
        Assert.Equal(names.Length, names.Distinct(StringComparer.OrdinalIgnoreCase).Count());
        byte[] complete = copied.GetVbaProjectBytes()!;
        string[] modules = OfficeVbaProject.Load(complete).Modules.Select(static module => module.Name).ToArray();
        Assert.Contains("Added", modules);
        Assert.All(names, name => Assert.Contains(name, modules));

        // A standard module can have the code name of a removed sheet, and the stream of a module another name than the module.
        using ExcelDocument plain = Load(source);
        OfficeVbaProject other = OfficeVbaProject.Create();
        other.AddModule(names[0], "Sub Kept()\r\nEnd Sub\r\n");
        plain.SetVbaProjectBytes(other.Write().ToBytes());
        plain.RemoveSheet(plain.Sheets[0].Name);
        using ExcelDocument removed = Load(Save(plain));
        Assert.Contains(names[0], OfficeVbaProject.Load(removed.GetVbaProjectBytes()!).Modules.Select(static module => module.Name));

        // The complete project already has a module for the code name of the copy.
        using ExcelDocument again = Load(source);
        ExcelSheet copy = again.DuplicateSheet(again.Sheets[0], "Copy");
        copy.WorksheetMetadataRoot.Child(OfficeXmlNamespaces.SpreadsheetML, "sheetPr").SetAttribute("codeName", names.Except(CodeNames(again)).Single());
        again.SetVbaProjectBytes(complete);
        using ExcelDocument saved = Load(Save(again));
        Assert.Equal(complete, saved.GetVbaProjectBytes());
        Assert.Equal(names, CodeNames(saved));

        static string[] CodeNames(ExcelDocument document) => document.Sheets.Select(static sheet => sheet.WorksheetMetadataRoot.Child(OfficeXmlNamespaces.SpreadsheetML, "sheetPr").Attribute("codeName"))
            .Where(static name => !string.IsNullOrEmpty(name)).Select(static name => name!).ToArray();
    }

    [Fact]
    public void A_missing_collection_of_formats_is_added_between_the_others() {
        byte[] source = Asset("XlsbCorpus", "excel-generated", "styles-dates-formulas.xlsb");
        bool isFormat = false;
        // No stored workbook lacks its differential formats, which are optional.
        source = Rewrite(source, "xl/styles.bin", (record, write) => {
            isFormat |= record.Type == 505;
            if (!isFormat) write(record.Type, record.Data);
            isFormat &= record.Type != 506;
        });
        // The format of an Excel 2010 rule is the only change to the styles then.
        XlsbRecord[] records = Records(source, "xl/styles.bin").ToArray();
        using var part = new MemoryStream();
        foreach (XlsbRecord record in records) XlsbRecordWriter.Write(part, record.Type, record.Data);
        byte[] edited = XlsbStylesheetRewritePlan.AppendDifferentialFormats(part.ToArray(), 0, new[] { new XlsbGeneratedRecord(507, new byte[4]) }, int.MaxValue);
        int[] types = XlsbRecordReader.ReadAll(new MemoryStream(edited)).Select(static record => record.Type).ToArray();
        int[] expected = records.Select(static record => record.Type).ToArray();
        int start = Array.IndexOf(types, 505), end = Array.IndexOf(types, 506);
        Assert.Equal(expected, types.Take(start).Concat(types.Skip(end + 1)));
        Assert.Equal(620, types[start - 1]);
    }

    [Fact]
    public void A_password_to_modify_and_ranges_that_stay_editable_are_kept_and_changed() {
        using ExcelDocument plain = Load(CreateSource());
        plain["Data"].Protect();
        plain["Data"].SetAllowedEditRange("Amounts", new[] { "B2:B3", "D4" }, "secret");
        plain.SetWriteReservation(new ExcelWorkbookWriteReservationOptions { UserName = "Reviewer", Password = "secret", ReadOnlyRecommended = true });
        // Newer versions of Excel store a salted hash in place of the short one.
        byte[] salted = PackageEntries.RewriteXml(PackageEntries.RewriteXml(ToXlsx(plain), "xl/workbook.xml", static root => Salt(root, "fileSharing", "reservationPassword")),
            "xl/worksheets/sheet1.xml", static root => Salt(root, "protectedRange", "password"));
        foreach (byte[] workbook in new[] { ToXlsx(plain), salted }) {
            using ExcelDocument source = Load(workbook);
            using ExcelDocument document = Load(Save(source));
            document["Data"].Cell(8, 1).Value("Changed");
            byte[] saved = Save(document);
            Assert.Equal(Settings(workbook), Settings(ToXlsx(Load(saved))));

            using ExcelDocument edited = Load(saved);
            edited["Data"].SetAllowedEditRange("Notes", new[] { "F1:F9" });
            edited["Data"].RemoveAllowedEditRange("Amounts");
            edited.ClearWriteReservation();
            using ExcelDocument last = Load(Save(edited));
            Assert.False(last.GetWriteReservation().Exists);
            Assert.Equal("Notes", Assert.Single(last["Data"].GetAllowedEditRanges()).Name);
        }

        static void Salt(XElement root, string name, string password) {
            XElement element = root.Descendants().Single(node => node.Name.LocalName == name);
            element.Attribute(password)!.Remove();
            element.Add(XElement.Parse($"<a {Hash}/>").Attributes());
        }

        static string[] Settings(byte[] workbook) => new[] { ("xl/workbook.xml", "fileSharing"), ("xl/worksheets/sheet1.xml", "protectedRange") }
            .Select(part => PackageEntries.ReadXml(workbook, part.Item1).Descendants().Single(node => node.Name.LocalName == part.Item2))
            .SelectMany(static node => node.Attributes()).Where(static attribute => !attribute.IsNamespaceDeclaration)
            .Select(static attribute => attribute.Name.LocalName + "=" + attribute.Value).OrderBy(static text => text, StringComparer.Ordinal).ToArray();
    }

    [Fact]
    public void Ranges_for_named_users_can_be_added_and_changed() {
        // The descriptor of the example in MS-DTYP 2.5.1.4, without its audit entry.
        const string users = "O:BAG:BAD:P(A;OICI;GRGX;;;BU)(A;OICI;GA;;;BA)(A;OICI;GA;;;SY)(A;OICI;GA;;;CO)";
        byte[] entries = Convert.FromBase64String("AgBgAAQAAAAAAxgAAAAAoAECAAAAAAAFIAAAACECAAAAAxgAAAAAEAECAAAAAAAFIAAAACACAAAAAxQAAAAAEAEBAAAAAAAFEgAAAAADFAAAAAAQAQEAAAAAAAMAAAAA");
        const string person = "D:(A;;CC;;;S-1-5-21-1004336348-1177238915-682003330-1001)(D;;0x3;;;WD)";
        using ExcelDocument plain = Load(CreateSource());
        plain["Data"].Protect();
        using ExcelDocument document = Load(Save(plain));
        document["Data"].SetAllowedEditRange("Amounts", new[] { "B2:B3" }, "secret", users);
        byte[] saved = Save(document);
        string record = BitConverter.ToString(Records(saved, Worksheet).Single(static item => item.Type == 536).Data);
        Assert.EndsWith(BitConverter.ToString(entries), record);
        using ExcelDocument reloaded = Load(saved);
        reloaded["Data"].SetAllowedEditRange("Notes", new[] { "F1:F9" }, null, person);
        using ExcelDocument last = Load(Save(reloaded));
        Assert.Equal(new[] { users, person.Replace("0x3", "CCDC") }, last["Data"].GetAllowedEditRanges().Select(static range => range.SecurityDescriptor));

        // The administrators of a domain have another identifier in each one.
        last["Data"].SetAllowedEditRange("Notes", new[] { "F1:F9" }, null, "D:(A;;CC;;;DA)");
        Assert.Contains("DA", Assert.Throws<OfficeConversionException>(() => Save(last)).Message);
    }

    [Fact]
    public void A_range_with_damaged_users_stays_and_blocks_only_changes_to_the_ranges() {
        using ExcelDocument plain = Load(CreateSource());
        plain["Data"].Protect();
        plain["Data"].SetAllowedEditRange("Amounts", new[] { "B2:B3" }, null, "D:(A;;CC;;;WD)");
        byte[] native = Array.Empty<byte>();
        byte[] source = Rewrite(Save(plain), Worksheet, (record, write) => {
            // The last sub-authority count of the descriptor, larger than the descriptor.
            if (record.Type == 536) (native = record.Data)[record.Data.Length - 11] = 9;
            write(record.Type, record.Data);
        });
        using ExcelDocument document = Load(source);
        document["Data"].Cell(8, 1).Value("Changed");
        Assert.Equal(native, Records(Save(document), Worksheet).Single(static record => record.Type == 536).Data);
        document["Data"].SetAllowedEditRange("Notes", new[] { "F1:F9" });
        Assert.Contains("could not be read", Assert.Throws<OfficeConversionException>(() => Save(document)).Message);
    }

    [Fact]
    public void Workbook_properties_are_changed_and_nothing_else() {
        byte[] source = Asset("XlsbCorpus", "excel-generated", "styles-dates-formulas.xlsb");
        using ExcelDocument document = Load(source);
        OfficeXmlNode properties = OfficeIMO.Excel.OpenXml.ExcelPartRef.Workbook(document).Root.Child(OfficeXmlNamespaces.SpreadsheetML, "workbookPr");
        properties.SetAttribute("hidePivotFieldList", "1");
        properties.SetAttribute("updateLinks", "never");
        properties.SetAttribute("showObjects", "placeholders");
        byte[] saved = Save(document);
        XElement read = PackageEntries.ReadXml(ToXlsx(Load(saved)), "xl/workbook.xml").Descendants().Single(static node => node.Name.LocalName == "workbookPr");
        Assert.Equal(new[] { "1", "never", "placeholders" }, new[] { "hidePivotFieldList", "updateLinks", "showObjects" }.Select(name => (string?)read.Attribute(name)));
        Assert.Equal(Describe(source), Describe(saved));

        static string[] Describe(byte[] workbook) => Records(workbook, "xl/workbook.bin").Where(static record => record.Type != 153).Select(static record => record.Type + " " + BitConverter.ToString(record.Data))
            .Concat(PackageEntries.Names(workbook).Where(static name => name.EndsWith(".bin", StringComparison.Ordinal) && name != "xl/workbook.bin").Select(name => name + " " + BitConverter.ToString(PackageEntries.ReadBytes(workbook, name)))).ToArray();
    }

    [Fact]
    public void Printer_settings_are_added_kept_and_removed() {
        byte[] settings = { 1, 2, 3, 4 };
        using ExcelDocument document = Load(CreateSource());
        document["Data"].PageSetup.Orientation = OfficePageOrientation.Landscape;
        using ExcelDocument oriented = Load(Save(document));
        ExcelSheet sheet = oriented["Data"];
        OfficeIMO.Excel.OpenXml.ExcelPartRef.WorksheetForMetadata(sheet).AddNewPart(OfficeIMO.Excel.OpenXml.ExcelPartKind.PrinterSettings, "rIdPrinter").Feed(settings);
        sheet.WorksheetMetadataRoot.Child(OfficeXmlNamespaces.SpreadsheetML, "pageSetup").SetAttribute(OfficeXmlNamespaces.Relationships, "id", "rIdPrinter");
        byte[] added = Save(oriented);
        Assert.Equal(settings, PackageEntries.ReadBytes(added, Part(added)!));

        using ExcelDocument changed = Load(added);
        changed["Data"].PageSetup.Orientation = OfficePageOrientation.Portrait;
        byte[] kept = Save(changed);
        Assert.Equal(settings, PackageEntries.ReadBytes(kept, Part(kept)!));
        changed.RemoveHiddenData(new OfficeHiddenDataOptions { Kinds = OfficeHiddenDataKinds.PrinterSettings });
        byte[] removed = Save(changed);
        Assert.Null(Part(removed));
        Assert.Equal(OfficePageOrientation.Portrait, Load(removed)["Data"].PageSetup.Orientation);

        static string? Part(byte[] workbook) => PackageEntries.Names(workbook).SingleOrDefault(static name => name.IndexOf("printerSettings", StringComparison.Ordinal) >= 0);
    }

    [Fact]
    public void Sheets_and_names_of_a_link_can_be_removed_and_reordered() {
        using ExcelDocument created = Load(CreateSource());
        ExcelSheet data = created["Data"];
        created.SetNamedRange("Rate", "'Data'!$B$2", save: false);
        data.Cell(10, 1).Formula("[First.xlsx]Data!A1");
        data.Cell(11, 1).Formula("[First.xlsx]More!A1");
        OfficeXmlNode names = Link(created).Child(OfficeXmlNamespaces.SpreadsheetML, "sheetNames");
        OfficeXmlNode defined = names.Parent.InsertBefore(names.CreateElement(OfficeXmlNamespaces.SpreadsheetML, "definedNames"), names.NextSibling);
        foreach (string name in new[] { "Gone", "Kept" }) {
            OfficeXmlNode item = defined.Append(defined.CreateElement(OfficeXmlNamespaces.SpreadsheetML, "definedName"));
            item.SetAttribute("name", name);
            item.SetAttribute("refersTo", "=More!$A$1");
        }
        data.Cell(12, 1).Formula("Rate+[1]!Kept+[1]More!B2");
        data.Cell(13, 1).Formula("Rate+[1]!Gone+[1]Data!B2");
        created.SetNamedRange("Ratx", "'Data'!$B$3", data, save: false);
        byte[] plain = Save(created);
        // Two names that are the same leave the formulas that use one of them unreadable.
        using ExcelDocument document = Load(PackageEntries.Replace(plain, Workbook, ReplaceName(PackageEntries.ReadBytes(plain, Workbook), "Ratx", "Rate")));
        document["Data"].Cell(10, 1).Formula("[First.xlsx]More!A1*2");
        OfficeXmlNode link = Link(document);
        link.Child(OfficeXmlNamespaces.SpreadsheetML, "sheetNames").FirstChild.Remove();
        link.Child(OfficeXmlNamespaces.SpreadsheetML, "definedNames").FirstChild.Remove();
        OfficeXmlNode cache = link.Child(OfficeXmlNamespaces.SpreadsheetML, "sheetDataSet");
        if (cache.Exists) cache.Remove();

        byte[] saved = Save(document);
        using ExcelDocument read = Load(PackageEntries.Replace(saved, Workbook, ReplaceName(PackageEntries.ReadBytes(saved, Workbook), "Rate", "Ratx")));
        Assert.Equal("[First.xlsx]More!A1", read["Data"].GetFormulaText(11, 1));
        Assert.Contains("+[1]!Kept+[1]More!B2", PackageEntries.ReadText(ToXlsx(read), "xl/worksheets/sheet1.xml"));
        Assert.Contains("+#REF!", PackageEntries.ReadText(ToXlsx(read), "xl/worksheets/sheet1.xml"));

        static OfficeXmlNode Link(ExcelDocument workbook) => workbook.ExternalLinkParts().Single().Part.Root.Child(OfficeXmlNamespaces.SpreadsheetML, "externalBook");
    }

    private static byte[] Asset(params string[] path) => File.ReadAllBytes(Path.Combine(new[] { RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents" }.Concat(path).ToArray()));
}
