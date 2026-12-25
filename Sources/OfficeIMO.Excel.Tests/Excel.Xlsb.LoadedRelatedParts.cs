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
