using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using System.IO.Compression;
using System.Xml.Linq;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Pictures, charts, notes, threads and tables added to, edited in and removed from a workbook loaded from XLSB.</summary>
public sealed class ExcelXlsbLoadedRelatedPartsTests {
    [Fact]
    public void Content_added_to_a_loaded_xlsb_can_be_saved_edited_and_removed_again() {
        using ExcelDocument document = Load(CreateSource());
        AddContent(document["Data"], "Codes");
        AddContent(document.AddSheet("Added"), "MoreCodes");

        byte[] first = Save(document);
        AssertContent(first, "Data", "Codes", "Note");
        AssertContent(first, "Added", "MoreCodes", "Note");
        AssertPackageIsConsistent(first);

        // The document stays in use after a save, and a copy opened from the file behaves the same.
        document["Data"].AddComment("E1", "Edited", "Alice");
        AssertContent(Save(document), "Data", "Codes", "Edited");
        using ExcelDocument reopened = Load(first);
        ExcelSheet sheet = reopened["Data"];
        sheet.Images.Single().Remove();
        sheet.Charts.Single().Remove();
        sheet.ClearComment("E1");
        Assert.True(sheet.RemoveTable("Codes"));

        byte[] removed = Save(reopened);
        AssertPackageIsConsistent(removed);
        using ExcelDocument final = Load(removed);
        Assert.Empty(final["Data"].Images);
        Assert.Empty(final["Data"].Charts);
        Assert.Empty(final["Data"].GetComments());
        Assert.Empty(final["Data"].GetTables());
        Assert.Equal(7d, final["Data"].Cell(1, 1).GetValue<double>());
        AssertContent(removed, "Added", "MoreCodes", "Note");
        Assert.Equal(new[] { 1, 1, 1 }, new[] { "/tables/", "/media/", "/comments" }.Select(kind => Parts(removed).Keys.Count(name => name.Contains(kind))));
    }

    [Fact]
    public void Editing_one_drawing_of_a_loaded_xlsb_leaves_the_parts_of_other_sheets_alone() {
        using ExcelDocument created = Load(CreateSource());
        AddContent(created["Data"], "Codes");
        AddContent(created.AddSheet("Other"), "MoreCodes");
        byte[] source = Save(created);

        using ExcelDocument document = Load(source);
        document["Data"].AddImage(20, 2, Picture(OfficeColor.Red), new ExcelImageOptions { ContentType = "image/png" });
        byte[] edited = Save(document);

        Assert.Equal(2, Load(edited)["Data"].Images.Count());
        Dictionary<string, byte[]> before = Parts(source), after = Parts(edited);
        string[] changed = before.Keys.Where(name => !after.TryGetValue(name, out byte[]? bytes) || !bytes.SequenceEqual(before[name])).ToArray();
        Assert.DoesNotContain(changed, name => name.StartsWith("xl/worksheets/", StringComparison.Ordinal) || name.StartsWith("xl/charts/", StringComparison.Ordinal)
            || name.StartsWith("xl/tables/", StringComparison.Ordinal) || name.StartsWith("xl/comments", StringComparison.Ordinal));
        Assert.Single(changed, name => name.StartsWith("xl/drawings/drawing", StringComparison.Ordinal));
        AssertPackageIsConsistent(edited);
    }

    [Theory]
    [InlineData("cell")]
    [InlineData("table column")]
    [InlineData("pivot table")]
    public void A_name_or_table_that_the_file_still_uses_cannot_be_removed(string user) {
        using ExcelDocument created = Load(CreateSource());
        ExcelSheet data = created["Data"];
        AddContent(data, "Codes");
        AddContent(created.AddSheet("Other"), "Users");
        created.SetNamedRange("Rate", "'Data'!$A$1", save: false);
        // A name of a sheet may share the name of the table.
        created.SetNamedRange("Codes", "'Data'!$A$1", data, save: false);
        if (user == "cell") created["Other"].Cell(1, 1).Formula("ROWS(Codes)+Rate");
        if (user == "table column") created["Other"].Table("Users").CalculatedColumn("Count", "SUM(Codes[Count])*Rate");
        byte[] source = Save(created);
        if (user == "pivot table") {
            data.AddPivotTable(data, "A10:B11", "H1", new ExcelPivotTableOptions { Name = "Report", RowFields = { "Code" }, DataFields = { new ExcelPivotDataField("Count") } });
            // The pivot table takes its data from the table by name, as Excel writes it.
            source = PackageEntries.RewriteAll(created.ToBytes(ExcelFileFormat.Xlsx), static (name, text) => name.Contains("pivotCacheDefinition") && name.EndsWith(".xml", StringComparison.Ordinal)
                ? System.Text.RegularExpressions.Regex.Replace(text, "(<[^<>]*worksheetSource )[^<>]*>", "$1name=\"Codes\"/>") : null);
            using ExcelDocument converted = Load(source);
            source = Save(converted);
        }

        using ExcelDocument table = Load(source);
        Assert.True(table["Data"].RemoveTable("Codes"));
        OfficeConversionException refusal = Assert.Throws<OfficeConversionException>(() => Save(table));
        Assert.Contains(refusal.Report.Diagnostics, static finding => finding.Code == "xlsb-write-table" && finding.Message.Contains("Codes"));

        using ExcelDocument name = Load(source);
        Assert.True(name.RemoveNamedRange("Rate"));
        Assert.True(name.RemoveNamedRange("Codes", name["Data"]));
        if (user == "pivot table") {
            Assert.Null(Load(Save(name)).GetNamedRange("Rate"));
        } else {
            refusal = Assert.Throws<OfficeConversionException>(() => Save(name));
            Assert.Contains(refusal.Report.Diagnostics, static finding => finding.Code == "xlsb-write-defined-name" && finding.Message.Contains("Rate"));
        }
    }

    [Fact]
    public void A_table_goes_together_with_the_name_that_used_it() {
        using ExcelDocument created = Load(CreateSource());
        AddContent(created["Data"], "Codes");
        created.SetNamedFormula("Size", "ROWS(Codes[Count])", save: false);
        using ExcelDocument document = Load(Save(created));
        document["Data"].Charts.Single().Remove();
        Assert.True(document["Data"].RemoveTable("Codes"));
        Assert.Throws<OfficeConversionException>(() => Save(document));
        Assert.True(document.RemoveNamedRange("Size"));
        using ExcelDocument saved = Load(Save(document));
        Assert.Empty(saved["Data"].GetTables());
    }

    [Fact]
    public void Formulas_do_not_refer_to_a_table_that_is_left_out() {
        using ExcelDocument document = Load(CreateSource());
        ExcelSheet data = document["Data"];
        AddContent(data, "Codes");
        data.Table("Codes").CalculatedColumn("Count", "LET(x,1,x+4)");
        document.SetNamedFormula("Size", "ROWS(Codes[Count])", save: false);
        data.Cell(1, 2).Formula("SUM(Codes[Count])");
        data.Cell(1, 3).Formula("Size*2");
        data.Cell(1, 4).Formula("A1*2");

        using ExcelDocument saved = Load(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb, LossPolicy = OfficeLossPolicy.Report }));
        ExcelSheet sheet = saved["Data"];
        Assert.Empty(sheet.GetTables());
        Assert.Null(sheet.GetFormulaText(1, 2));
        Assert.Null(sheet.GetFormulaText(1, 3));
        Assert.Equal("A1*2", sheet.GetFormulaText(1, 4));
    }

    [Fact]
    public void A_table_that_has_to_stay_keeps_its_names_and_can_be_used_by_new_ones() {
        using ExcelDocument created = Load(CreateSource());
        AddContent(created["Data"], "Codes");
        created.SetNamedRange("Rate", "'Data'!$A$1", save: false);
        created["Data"].Table("Codes").CalculatedColumn("Count", "Rate*2");
        created.AddSheet("Other").Cell(1, 1).Formula("SUM(Codes[Count])");

        using ExcelDocument document = Load(Save(created));
        ExcelSheet data = document["Data"];
        Assert.True(data.RemoveTable("Codes"));
        data.Cell(11, 2).Value(4);
        Assert.True(document.RemoveNamedRange("Rate"));
        document.SetNamedFormula("Size", "ROWS(Codes[Count])", save: false);
        document["Other"].Cell(2, 1).Formula("Size*2");

        byte[] saved = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb, LossPolicy = OfficeLossPolicy.Report });
        using ExcelDocument reloaded = Load(saved);
        Assert.NotNull(reloaded.GetNamedRange("Rate"));
        Assert.Equal("SUM(Codes[Count])", reloaded["Other"].GetFormulaText(1, 1));
        Assert.Equal("Size*2", reloaded["Other"].GetFormulaText(2, 1));
        using var archive = new ZipArchive(new MemoryStream(reloaded.ToBytes(ExcelFileFormat.Xlsx)), ZipArchiveMode.Read);
        using var reader = new StreamReader(archive.Entries.Single(static entry => entry.FullName.StartsWith("xl/tables/", StringComparison.Ordinal)).Open());
        Assert.Contains("Rate*2</", reader.ReadToEnd());
    }

    [Theory]
    [InlineData("conditional formatting")]
    [InlineData("validation")]
    [InlineData("table column")]
    public void A_name_goes_together_with_the_only_feature_that_used_it(string feature) {
        const string rejected = "LET(x,1,x+4)";
        using ExcelDocument created = Load(CreateSource());
        ExcelSheet data = created["Data"];
        AddContent(data, "Codes");
        created.SetNamedRange("Rate", "'Data'!$A$1", save: false);
        Use(created, "Rate>1");
        byte[] source = Save(created);

        using ExcelDocument removed = Load(source);
        Clear(removed);
        Assert.True(removed.RemoveNamedRange("Rate"));
        Assert.Null(Load(Save(removed)).GetNamedRange("Rate"));

        // An edit that can't be written leaves the loaded formula in the file, so its name stays too.
        using ExcelDocument refused = Load(source);
        Clear(refused);
        Use(refused, rejected);
        Assert.True(refused.RemoveNamedRange("Rate"));
        using ExcelDocument reported = Load(refused.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb, LossPolicy = OfficeLossPolicy.Report }));
        if (feature == "validation") {
            // Validations are left out one by one, so nothing goes back to the loaded one.
            Assert.Null(reported.GetNamedRange("Rate"));
            return;
        }
        Assert.NotNull(reported.GetNamedRange("Rate"));
        using var archive = new ZipArchive(new MemoryStream(reported.ToBytes(ExcelFileFormat.Xlsx)), ZipArchiveMode.Read);
        string part = feature == "table column" ? "xl/tables/" : "xl/worksheets/sheet";
        Assert.Contains(archive.Entries.Where(entry => entry.FullName.StartsWith(part, StringComparison.Ordinal)), static entry => {
            using var reader = new StreamReader(entry.Open());
            return reader.ReadToEnd().Contains(">Rate&gt;1<");
        });

        void Use(ExcelDocument document, string formula) {
            ExcelSheet sheet = document["Data"];
            if (feature == "conditional formatting") sheet.Range("A1:A5").ConditionalFormat().Formula(formula, OfficeColor.Red);
            if (feature == "validation") sheet.Range("A1:A5").Validation().CustomFormula(formula);
            if (feature == "table column") {
                sheet.Table("Codes").CalculatedColumn("Count", formula);
                sheet.Cell(11, 2).Value(3d);
            }
        }

        void Clear(ExcelDocument document) {
            ExcelSheet sheet = document["Data"];
            if (feature == "conditional formatting") sheet.ClearConditionalFormatting();
            if (feature == "validation") sheet.RemoveDataValidations();
            if (feature == "table column") sheet.Table("Codes").ClearCalculatedColumn("Count");
        }
    }

    [Fact]
    public void Notes_are_added_and_removed_beside_form_controls() {
        using ExcelDocument created = Load(CreateSource());
        created["Data"].AddComment("B2", "Note", "Alice");
        byte[] source = PackageEntries.RewriteXml(Save(created), "xl/worksheets/_rels/sheet1.bin.rels",
            static root => root.Elements().Single(static item => ((string)item.Attribute("Type")!).EndsWith("/comments", StringComparison.Ordinal)).Remove());
        string notes = PackageEntries.Names(source).Single(static item => item.IndexOf("comments", StringComparison.OrdinalIgnoreCase) >= 0);
        source = PackageEntries.RewriteXml(PackageEntries.Remove(source, notes), "[Content_Types].xml",
            root => root.Elements().Single(item => (string?)item.Attribute("PartName") == "/" + notes).Remove());
        string name = PackageEntries.Names(source).Single(static item => item.EndsWith(".vml", StringComparison.Ordinal));
        source = PackageEntries.Replace(source, name, System.Text.Encoding.UTF8.GetBytes(PackageEntries.ReadText(source, name).Replace("ObjectType=\"Note\"", "ObjectType=\"Button\"")));
        using ExcelDocument document = Load(source);
        document["Data"].AddComment("C3", "First", "Alice");
        byte[] saved = Save(document);
        Assert.Equal(new[] { "Button", "Note" }, Shapes(saved));
        Assert.Equal(Parts(source)["xl/worksheets/sheet1.bin"], Parts(saved)["xl/worksheets/sheet1.bin"]);
        AssertPackageIsConsistent(saved);

        // The same document can be saved again, and so can the file.
        document["Data"].AddComment("D4", "Second", "Alice");
        Assert.Equal(new[] { "Button", "Note", "Note" }, Shapes(Save(document)));
        using ExcelDocument reloaded = Load(saved);
        Assert.Equal("First", Assert.Single(reloaded["Data"].GetComments()).Text);
        reloaded["Data"].ClearComment("C3");
        byte[] cleared = Save(reloaded);
        Assert.Equal(new[] { "Button" }, Shapes(cleared));
        Assert.Equal(Parts(source)["xl/worksheets/sheet1.bin"], Parts(cleared)["xl/worksheets/sheet1.bin"]);
        reloaded["Data"].AddComment("E5", "Third", "Alice");
        Assert.Equal(new[] { "Button", "Note" }, Shapes(Save(reloaded)));
        Assert.DoesNotContain(PackageEntries.Names(cleared), static item => item.IndexOf("comments", StringComparison.OrdinalIgnoreCase) >= 0);

        string[] Shapes(byte[] workbook) {
            XElement[] shapes = PackageEntries.ReadXml(workbook, name).Descendants().Where(static node => node.Name.LocalName == "shape").ToArray();
            Assert.Equal(shapes.Length, shapes.Select(static shape => (string?)shape.Attribute("id")).Distinct().Count());
            return shapes.Select(static shape => (string)shape.Elements().Single(static node => node.Name.LocalName == "ClientData").Attribute("ObjectType")!).ToArray();
        }
    }

    [Fact]
    public void Notes_that_a_loaded_xlsb_cannot_take_are_reported() {
        using ExcelDocument font = Load(CreateSource());
        font["Data"].AddComment("C3", new[] { new ExcelRichTextRun("New") { FontSize = OfficeLength.Points(500) } }, "Alice");
        AssertNoteIsLeftOut(font);

        static byte[] SaveReported(ExcelDocument document) => document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb, LossPolicy = OfficeLossPolicy.Report });

        static void AssertNoteIsLeftOut(ExcelDocument document) {
            OfficeConversionException refusal = Assert.Throws<OfficeConversionException>(() => Save(document));
            Assert.Contains(refusal.Report.Diagnostics, static finding => finding.Code == "xlsb-write-comment");
            using ExcelDocument saved = Load(SaveReported(document));
            Assert.Empty(saved["Data"].GetComments());
            Assert.Equal(7d, saved["Data"].Cell(1, 1).GetValue<double>());
        }
    }

    [Fact]
    public void Threaded_comments_survive_native_xlsb_generation_and_later_edits() {
        using ExcelDocument created = ExcelDocument.Create();
        ExcelSheet sheet = created.AddSheet("Data");
        string id = sheet.AddThreadedComment("A1", "Discuss", "Alice").Id;
        sheet.ReplyToThreadedComment(id, "Agreed", "Bob");
        byte[] source = Save(created);
        AssertThreads(source, "Alice|Discuss", "Bob|Agreed");

        using ExcelDocument loaded = Load(source);
        loaded["Data"].ReplyToThreadedComment(id, "Done", "Carol");
        byte[] edited = Save(loaded);
        AssertThreads(edited, "Alice|Discuss", "Bob|Agreed", "Carol|Done");
        AssertPackageIsConsistent(edited);

        using ExcelDocument reloaded = Load(edited);
        AssertThreads(reloaded.ToBytes(ExcelFileFormat.Xlsx), "Alice|Discuss", "Bob|Agreed", "Carol|Done");
    }

    private static void AssertThreads(byte[] workbook, params string[] expected) {
        using ExcelDocument document = Load(workbook);
        IReadOnlyList<ExcelThreadedCommentInfo> threads = document["Data"].GetThreadedComments();
        Assert.Equal(expected, threads.Select(thread => thread.Author + "|" + thread.Text));
        Assert.All(threads.Skip(1), reply => Assert.Equal(threads[0].Id, reply.ParentId));
    }

    private static byte[] CreateSource() {
        using ExcelDocument document = ExcelDocument.Create();
        document.AddSheet("Data").Cell(1, 1).Value(7d);
        return Save(document);
    }

    private static void AddContent(ExcelSheet sheet, string table) {
        sheet.Cell(10, 1).Value("Code");
        sheet.Cell(10, 2).Value("Count");
        sheet.Cell(11, 1).Value("A");
        sheet.Cell(11, 2).Value(3d);
        sheet.AddTable("A10:B11", hasHeaderRow: true, name: table);
        sheet.AddImage(3, 2, Picture(OfficeColor.Blue), new ExcelImageOptions { ContentType = "image/png" });
        sheet.AddChart(OfficeChartType.ColumnClustered, "A10:B11", new ExcelChartOptions { Row = 14, Column = 1, Title = "Counts" });
        sheet.AddComment("E1", new[] { new ExcelRichTextRun("Note") { Bold = true, FontFamily = "Courier New" } }, "Alice");
    }

    private static void AssertContent(byte[] workbook, string sheetName, string table, string note) {
        using ExcelDocument document = Load(workbook);
        ExcelSheet sheet = document[sheetName];
        Assert.Equal(table, Assert.Single(sheet.GetTables()).Name);
        Assert.Equal(Picture(OfficeColor.Blue), Assert.Single(sheet.Images).ToBytes());
        Assert.Single(sheet.Charts);
        ExcelCommentInfo comment = Assert.Single(sheet.GetComments());
        Assert.Equal(note, comment.Text);
        if (note == "Note") Assert.Equal("Courier New", Assert.Single(comment.RichTextRuns).FontFamily);
    }

    // Every relationship reaches a part, every part has a content type and nothing declares or describes a missing part.
    private static void AssertPackageIsConsistent(byte[] workbook) {
        Dictionary<string, byte[]> parts = Parts(workbook);
        XElement types = XElement.Load(new MemoryStream(parts["[Content_Types].xml"]));
        string[] overrides = types.Elements().Where(type => type.Name.LocalName == "Override").Select(type => ((string)type.Attribute("PartName")!).TrimStart('/')).ToArray();
        Assert.Equal(overrides.Length, overrides.Distinct(StringComparer.OrdinalIgnoreCase).Count());
        Assert.All(overrides, name => Assert.Contains(name, parts.Keys));
        var reached = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (string relationships in parts.Keys.Where(name => name.EndsWith(".rels", StringComparison.Ordinal))) {
            string owner = relationships.Replace("_rels/", string.Empty).Replace(".rels", string.Empty);
            if (owner.Length != 0) Assert.Contains(owner, parts.Keys);
            foreach (XElement relationship in XElement.Load(new MemoryStream(parts[relationships])).Elements()) {
                if ((string?)relationship.Attribute("TargetMode") == "External") continue;
                var target = new Uri(new Uri("http://package/" + owner), (string)relationship.Attribute("Target")!);
                reached.Add(Uri.UnescapeDataString(target.AbsolutePath).TrimStart('/'));
            }
        }
        Assert.All(reached, name => Assert.Contains(name, parts.Keys));
        Assert.All(parts.Keys.Where(name => !name.EndsWith(".rels", StringComparison.Ordinal) && name != "[Content_Types].xml"), name => Assert.Contains(name, reached));
    }

    private static Dictionary<string, byte[]> Parts(byte[] workbook) {
        using var archive = new ZipArchive(new MemoryStream(workbook), ZipArchiveMode.Read);
        return archive.Entries.ToDictionary(entry => entry.FullName, entry => PackageEntries.ReadBytes(workbook, entry.FullName));
    }

    private static ExcelDocument Load(byte[] workbook) => ExcelDocument.Load(new MemoryStream(workbook));

    private static byte[] Save(ExcelDocument document) => document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });

    private static byte[] Picture(OfficeColor color) {
        var image = new OfficeRasterImage(4, 2, OfficeColor.Transparent);
        image.Fill(color);
        return OfficePngWriter.Encode(image);
    }
}
