using OfficeIMO.Excel;
using OfficeIMO.Excel.Xlsb.Biff12;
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
    public void An_editable_range_for_named_users_stays_and_blocks_only_changes_to_the_ranges() {
        using ExcelDocument plain = Load(CreateSource());
        plain["Data"].Protect();
        plain["Data"].SetAllowedEditRange("Amounts", new[] { "B2:B3" });
        byte[] descriptor = Encoding.Unicode.GetBytes("D:(A;;CC;;;WD)");
        byte[] native = Array.Empty<byte>();
        byte[] source = Rewrite(Save(plain), Worksheet, (record, write) => {
            // The descriptor is the last field, a length and its text.
            if (record.Type == 536) native = record.Data.Take(record.Data.Length - 4).Concat(BitConverter.GetBytes(descriptor.Length / 2)).Concat(descriptor).ToArray();
            write(record.Type, record.Type == 536 ? native : record.Data);
        });
        using ExcelDocument document = Load(source);
        document["Data"].Cell(8, 1).Value("Changed");
        Assert.Equal(native, Records(Save(document), Worksheet).Single(static record => record.Type == 536).Data);
        document["Data"].SetAllowedEditRange("Notes", new[] { "F1:F9" });
        Assert.Contains("named users", Assert.Throws<OfficeConversionException>(() => Save(document)).Message);
    }

    private static byte[] Asset(params string[] path) => File.ReadAllBytes(Path.Combine(new[] { RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents" }.Concat(path).ToArray()));
}
