using System.Xml.Linq;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Projection;
using OfficeIMO.Excel.Xlsb.Write;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Slicers and timelines in XLSB workbooks.</summary>
public class ExcelXlsbFilterControlTests {
    private const string RegionCache = "xl/slicerCaches/slicerCache1.bin";
    private static readonly ExcelSaveOptions Report = new() { LossPolicy = OfficeLossPolicy.Report };

    [Fact]
    public void Slicers_and_timelines_are_the_same_after_saving_and_loading() {
        using ExcelDocument created = Create();
        string[] expected = Describe(created);
        Assert.Equal(9, expected.Length); // four caches, four views and one drawing
        byte[] xlsb = created.ToBytes(ExcelFileFormat.Xlsb);
        using (ExcelDocument loaded = Load(xlsb)) {
            AssertSame(expected, loaded);
            // An edit elsewhere leaves the native parts alone.
            loaded["First"].Cell(5, 5).Value("changed");
            byte[] saved = loaded.ToBytes(ExcelFileFormat.Xlsb);
            foreach (string part in PackageEntries.Names(xlsb).Where(static name => name.IndexOf("slicer", StringComparison.OrdinalIgnoreCase) >= 0 || name.IndexOf("timeline", StringComparison.OrdinalIgnoreCase) >= 0)) {
                Assert.Equal(PackageEntries.ReadBytes(xlsb, part), PackageEntries.ReadBytes(saved, part));
            }
        }
        using ExcelDocument converted = Load(Load(xlsb).ToBytes(ExcelFileFormat.Xlsx));
        AssertSame(expected, Load(converted.ToBytes(ExcelFileFormat.Xlsb)));
    }

    [Fact]
    public void Slicers_of_a_loaded_workbook_can_be_added_and_removed_and_follow_their_sheets() {
        using ExcelDocument document = Load(Create().ToBytes(ExcelFileFormat.Xlsb));
        document.RemoveSheet("First");
        document.AddSheet("More");
        document.AddSlicer("P", "Product", "More", new ExcelSlicerViewOptions { Name = "Products", Caption = "Goods", ItemColumns = 2 });
        Assert.True(document.RemovePivotInteraction("Regions"));
        string[] expected = Describe(document);
        byte[] saved = document.ToBytes(ExcelFileFormat.Xlsb);
        AssertSame(expected, Load(saved));

        // The saved workbook goes on from its new parts.
        Assert.True(document.RemovePivotInteraction("Dates"));
        Assert.True(document.RemovePivotInteraction("Products"));
        expected = Describe(document);
        byte[] again = document.ToBytes(ExcelFileFormat.Xlsb);
        AssertSame(expected, Load(again));
        Assert.DoesNotContain(PackageEntries.Names(again), static name => name.Contains("timeline"));
    }

    [Fact]
    public void The_records_have_the_layout_that_Excel_writes() {
        static string PivotCache(byte[] package) => PackageEntries.Names(package).Single(static name => name.Contains("pivotCacheDefinition") && !name.Contains("_rels"));
        byte[] created = Create().ToBytes(ExcelFileFormat.Xlsx);
        byte[] xlsx = PackageEntries.RewriteXml(created, PivotCache(created), static root => root.Elements().Single(static node => node.Name.LocalName == "extLst").Add(
            XElement.Parse($"<ext xmlns=\"{root.Name.NamespaceName}\" uri=\"{{9F748A41-CAEA-4470-BF7A-CE61E8FFA7F9}}\"><v:cacheVersionInfo xmlns:v=\"http://schemas.microsoft.com/office/spreadsheetml/2022/pivotVersionInfo\"><v:lastRefreshFeature>Autorefresh</v:lastRefreshFeature></v:cacheVersionInfo></ext>")));
        byte[] xlsb = Load(xlsx).ToBytes(ExcelFileFormat.Xlsb);
        XlsbRecord Find(string part, int type) => XlsbRecordReader.ReadAll(new MemoryStream(PackageEntries.ReadBytes(xlsb, part))).First(record => record.Type == type);
        byte[] reference = Find("xl/workbook.bin", 1072).Data;
        // The relationship id has a length of two bytes.
        Assert.Equal((8, reference.Length), (BitConverter.ToInt32(reference, 0), 6 + BitConverter.ToUInt16(reference, 4) * 2));
        Assert.Equal(9, Find(RegionCache, 1100).Data.Length);
        Assert.Equal("Autorefresh", System.Text.Encoding.Unicode.GetString(Find(PivotCache(xlsb), 5114).Data, 8, 22));
        byte[] converted = Load(xlsb).ToBytes(ExcelFileFormat.Xlsx);
        Assert.Contains("Autorefresh", PackageEntries.ReadText(converted, PivotCache(converted)));
    }

    [Fact]
    public void A_slicer_that_cannot_be_written_goes_with_its_drawing_object() {
        // A slicer of an OLAP cube has data that the workbook doesn't hold.
        byte[] xlsx = PackageEntries.RewriteXml(Create().ToBytes(ExcelFileFormat.Xlsx), "xl/slicerCaches/slicerCache.xml",
            static root => root.Descendants().Single(static node => node.Name.LocalName == "tabular").ReplaceWith(new XElement(root.Name.Namespace + "olap", new XAttribute("pivotCacheId", 1))));
        using ExcelDocument document = Load(xlsx);
        Assert.Contains("slicer", Assert.Throws<OfficeConversionException>(() => document.ToBytes(ExcelFileFormat.Xlsb)).Message);
        using ExcelDocument loaded = Load(document.ToBytes(ExcelFileFormat.Xlsb, Report));
        using ExcelDocument without = Create();
        without.RemovePivotInteraction("Regions");
        AssertSame(Describe(without), loaded);
    }

    [Theory]
    [InlineData(RegionCache, true)] // a pivot table number that no sheet has
    [InlineData(RegionCache, false)] // a record after the last one
    [InlineData("xl/slicers/slicer1.bin", false)]
    public void Slicers_that_cannot_be_read_stay_in_the_file_and_are_left_out_of_other_formats(string part, bool changesNumber) {
        byte[] damaged = Rewrite(Create().ToBytes(ExcelFileFormat.Xlsb), part, record => {
            if (changesNumber && record.Type == 1085) record.Data[4] = 99;
            return null;
        }, changesNumber ? -1 : 1171);
        using ExcelDocument document = Load(damaged);
        Assert.Contains(document.XlsbImportDiagnostics, static item => item.Code == "xlsb-filter-controls-preserved");
        Assert.Empty(document.GetPivotInteractions());
        Assert.DoesNotContain(Describe(document), static line => line.Contains("frame"));
        document["Data"].Cell(2, 4).Value(11d);
        byte[] saved = document.ToBytes(ExcelFileFormat.Xlsb);
        foreach (string name in new[] { RegionCache, "xl/slicers/slicer1.bin", "xl/drawings/drawing1.xml" }) Assert.Equal(PackageEntries.ReadBytes(damaged, name), PackageEntries.ReadBytes(saved, name));
        document["Views"].AddImage(20, 20, File.ReadAllBytes(Path.Combine(RepositoryTestPaths.Find(), "Assets", "OfficeIMO.png")), new ExcelImageOptions { ContentType = "image/png" });
        Assert.Throws<OfficeConversionException>(() => document.ToBytes(ExcelFileFormat.Xlsb));
    }

    [Fact]
    public void Custom_slicer_and_timeline_styles_stay_with_their_slicers_and_timelines() {
        byte[] xlsx = CreateWithStyles();
        using ExcelDocument document = Load(xlsx);
        string[] expected = Describe(document);
        Assert.Equal(13, expected.Length); // with two style lists and their formats
        byte[] xlsb = document.ToBytes(ExcelFileFormat.Xlsb);
        using ExcelDocument loaded = Load(xlsb);
        AssertSame(expected, loaded);
        // Changed cell formatting keeps the native styles.
        loaded["First"].Cell(1, 1).SetBold();
        AssertSame(expected, Load(loaded.ToBytes(ExcelFileFormat.Xlsb)));
    }

    [Fact]
    public void A_slicer_style_that_cannot_be_read_stays_in_the_file() {
        byte[] xlsb = Rewrite(Load(CreateWithStyles()).ToBytes(ExcelFileFormat.Xlsb), "xl/styles.bin", static record => record.Type == 1171 ? new byte[2] : null);
        using ExcelDocument document = Load(xlsb);
        document["First"].Cell(1, 1).Value(2);
        Assert.Equal(PackageEntries.ReadBytes(xlsb, "xl/styles.bin"), PackageEntries.ReadBytes(document.ToBytes(ExcelFileFormat.Xlsb), "xl/styles.bin"));
    }

    [Fact]
    public void Another_default_style_is_kept_without_custom_styles() {
        byte[] xlsx = PackageEntries.RewriteXml(CreateWithStyles(), "xl/styles.xml", static root => {
            foreach (XElement extension in root.Descendants().Where(static node => node.Name.LocalName == "ext").ToList()) {
                XElement styles = extension.Elements().Single();
                if (styles.Name.LocalName == "dxfs") extension.Remove();
                styles.Elements().Remove();
                if (styles.Name.LocalName == "slicerStyles") styles.SetAttributeValue("defaultSlicerStyle", "SlicerStyleDark3");
                if (styles.Name.LocalName == "timelineStyles") styles.SetAttributeValue("defaultTimelineStyle", "TimeSlicerStyleDark2");
            }
        });
        string[] lines = Describe(Load(Load(xlsx).ToBytes(ExcelFileFormat.Xlsb)));
        Assert.Contains("slicerStyles(defaultSlicerStyle=SlicerStyleDark3)", lines);
        Assert.Contains("timelineStyles(defaultTimelineStyle=TimeSlicerStyleDark2)", lines);
    }

    [Fact]
    public void A_custom_style_is_not_named_when_the_file_is_written_without_the_formatting() {
        byte[] xlsx = PackageEntries.RewriteXml(CreateWithStyles(), "xl/styles.xml", static root => {
            XNamespace main = root.Name.Namespace;
            root.Elements(main + "dxfs").Remove();
            root.Element(main + "cellStyles")!.AddAfterSelf(new XElement(main + "dxfs", new XAttribute("other", 1)));
        });
        using ExcelDocument document = Load(xlsx);
        Assert.Contains(Describe(document), static line => line.Contains("style=Mine"));
        string[] written = Describe(Load(document.ToBytes(ExcelFileFormat.Xlsb, Report)));
        Assert.Equal(4, written.Count(static line => line.StartsWith("slicer(", StringComparison.Ordinal) || line.StartsWith("timeline(", StringComparison.Ordinal)));
        Assert.DoesNotContain(written, static line => line.Contains("style=Mine") || line.Contains("style=Months"));
    }

    [Fact]
    public void Former_timeline_styles_and_escaped_pivot_table_names_are_understood() {
        byte[] xlsx = Create().ToBytes(ExcelFileFormat.Xlsx);
        foreach (string part in PackageEntries.Names(xlsx).Where(static name => name.EndsWith(".xml", StringComparison.Ordinal) && !name.Contains("_rels"))) {
            if (!part.StartsWith("xl/slicerCaches/", StringComparison.Ordinal) && !part.StartsWith("xl/timeline", StringComparison.Ordinal) && !part.StartsWith("xl/pivotTables/", StringComparison.Ordinal)) continue;
            xlsx = PackageEntries.RewriteXml(xlsx, part, static root => {
                foreach (XElement node in root.DescendantsAndSelf()) {
                    if (node.Name.LocalName is "pivotTable" or "pivotTableDefinition") node.SetAttributeValue("name", "P_x005F_x0041_");
                    if (node.Name.LocalName == "timeline") node.SetAttributeValue("style", "TimelineStyleLight2");
                }
            });
        }
        string[] expected = Describe(Load(xlsx)).Select(static line => line.Replace("=TimelineStyle", "=TimeSlicerStyle")).ToArray();
        Assert.Contains(expected, static line => line.Contains("TimeSlicerStyleLight2"));
        byte[] xlsb = Load(xlsx).ToBytes(ExcelFileFormat.Xlsb);
        using ExcelDocument loaded = Load(xlsb);
        Assert.DoesNotContain(loaded.XlsbImportDiagnostics, static item => item.Code == "xlsb-filter-controls-preserved");
        AssertSame(expected, loaded);
    }

    [Fact]
    public void Unknown_content_in_the_lists_of_slicers_is_reported() {
        byte[] created = Create().ToBytes(ExcelFileFormat.Xlsx);
        foreach (string part in new[] { "xl/workbook.xml", "xl/worksheets/sheet3.xml" }) {
            byte[] xlsx = PackageEntries.RewriteXml(created, part, static root => root.Descendants().First(static node => node.Name.LocalName is "slicerCaches" or "slicerList").Add(new XElement(XName.Get("other", "urn:other"))));
            using ExcelDocument document = Load(xlsx);
            Assert.Throws<OfficeConversionException>(() => document.ToBytes(ExcelFileFormat.Xlsb));
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void A_drawing_object_with_two_slicers_is_removed_as_a_whole(bool isUtf16) {
        const string drawing = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
        XDocument document = PackageEntries.ReadXml(Create().ToBytes(ExcelFileFormat.Xlsx), "xl/drawings/drawing1.xml");
        XElement frame = document.Descendants(XName.Get("graphicFrame", drawing)).First();
        frame.AddAfterSelf(new XElement(frame));
        System.Text.Encoding encoding = isUtf16 ? System.Text.Encoding.Unicode : System.Text.Encoding.UTF8;
        byte[]? without = XlsbFilterControlMarkup.RemoveFrames(encoding.GetPreamble().Concat(encoding.GetBytes(document.Root!.ToString())).ToArray(), static (_, _) => false);
        Assert.Empty(XDocument.Load(new MemoryStream(without!)).Root!.Elements());
    }

    [Fact]
    public void The_lists_of_caches_follow_the_blocks_of_views() {
        // Views have blocks of their own, and the data model stands among the last blocks without one around it.
        int[] types = { 131, 135, 158, 35, 9999, 36, 136, 143, 144, 397, 35, 9998, 36, 35, 1036, 36, 2121, 35, 9997, 36, 2122, 35, 9996, 36, 132 };
        using var workbook = new MemoryStream();
        foreach (int type in types) XlsbRecordWriter.Write(workbook, type, Array.Empty<byte>());
        byte[] rewritten = XlsbFilterControlKind.RewriteWorkbook(workbook.ToArray(), new[] { (XlsbFilterControlKind.Workbook[0], "rId9") }, 10_000);
        List<int> expected = types.ToList();
        expected.InsertRange(expected.IndexOf(2121), new[] { 35, 1070, 1072, 1073, 1071, 36 });
        Assert.Equal(expected, XlsbRecordReader.ReadAll(new MemoryStream(rewritten)).Select(static record => record.Type));
    }

    [Fact]
    public void Theme_and_palette_colors_are_stored_with_their_rgb_value() {
        using ExcelDocument created = ExcelDocument.Create();
        created.AddSheet("Data").Cell(1, 1).SetBold();
        byte[] xlsx = PackageEntries.RewriteXml(created.ToBytes(ExcelFileFormat.Xlsx), "xl/theme/theme1.xml",
            static root => root.Descendants().Single(static node => node.Name.LocalName == "accent1").Elements().Single().SetAttributeValue("val", "156082"));
        xlsx = PackageEntries.RewriteXml(xlsx, "xl/styles.xml", static root => {
            XNamespace main = root.Name.Namespace;
            root.Elements(main + "dxfs").Remove();
            root.Element(main + "cellStyles")!.AddAfterSelf(new XElement(main + "dxfs", new XElement(main + "dxf", new XElement(main + "fill", new XElement(main + "patternFill", new XAttribute("patternType", "solid"),
                new XElement(main + "fgColor", new XAttribute("theme", 4), new XAttribute("tint", "0.79998168889431442")), new XElement(main + "bgColor", new XAttribute("indexed", 65)))))));
        });
        byte[] xlsb = Load(xlsx).ToBytes(ExcelFileFormat.Xlsb);
        byte[] format = XlsbRecordReader.ReadAll(new MemoryStream(PackageEntries.ReadBytes(xlsb, "xl/styles.bin"))).Single(static record => record.Type == 507).Data;
        // Kind, number, tint and the resulting color with its opacity. Excel rounds this tint to C0E6F5.
        string hex = BitConverter.ToString(format).Replace("-", string.Empty);
        Assert.Contains("07046566C1E5F5FF", hex);
        Assert.Contains("03410000FFFFFFFF", hex);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void The_data_of_a_slicer_cache_is_read_with_and_without_its_reserved_bytes(bool reserved) {
        byte[] xlsb = Create().ToBytes(ExcelFileFormat.Xlsb);
        using var part = new MemoryStream();
        foreach (XlsbRecord record in XlsbRecordReader.ReadAll(new MemoryStream(PackageEntries.ReadBytes(xlsb, RegionCache)))) {
            byte[] data = record.Type == 1100 ? record.Data.Skip(record.Data.Length - 5).ToArray() : record.Data;
            XlsbRecordWriter.Write(part, record.Type, record.Type == 1100 && reserved ? new byte[4].Concat(data).ToArray() : data);
        }
        using ExcelDocument created = Create();
        AssertSame(Describe(created), Load(PackageEntries.Replace(xlsb, RegionCache, part.ToArray())));
    }

    private static ExcelDocument Create() {
        ExcelDocument document = ExcelDocument.Create();
        document.AddSheet("First").Cell(1, 1).Value(1);
        ExcelSheet data = document.AddSheet("Data");
        string[] headers = { "Region", "Product", "Date", "Units" };
        for (int column = 1; column <= 4; column++) data.Cell(1, column).Value(headers[column - 1]);
        for (int row = 2; row <= 9; row++) {
            data.Cell(row, 1).Value(row % 3 == 0 ? "East" : row % 3 == 1 ? "West" : "North");
            data.Cell(row, 2).Value(row % 2 == 0 ? "Tea" : "Milk & more");
            data.Cell(row, 3).Value(new DateTime(2026, row, 1));
            data.Cell(row, 4).Value(row * 2d);
        }
        data.AddTable("A1:D9", hasHeaderRow: true, name: "Sales");
        data.AddPivotTable("A1:D9", "H2", options: new ExcelPivotTableOptions { Name = "P", RowFields = new[] { "Region" }, DataFields = new[] { new ExcelPivotDataField("Units", ExcelPivotDataFunction.Sum) } });
        document.AddSheet("Views");
        document.AddSlicer("P", "Region", "Views", new ExcelSlicerViewOptions { Name = "Regions", Row = 2, Column = 2 });
        document.AddSlicer("P", "Units", "Views", new ExcelSlicerViewOptions { Name = "Amounts", Row = 2, Column = 12, ShowCaption = false });
        document.AddSlicer("Sales", "Product", "Views", new ExcelSlicerViewOptions { Name = "TableProducts", Row = 2, Column = 6 });
        document.AddPivotTimeline("P", "Date", "Views", new ExcelTimelineViewOptions { Name = "Dates", Row = 16, Column = 2 });
        return document;
    }

    private static byte[] CreateWithStyles() {
        const string fill = "<dxf><font><b/><color rgb=\"FF112233\"/></font><fill><patternFill patternType=\"solid\"><fgColor theme=\"4\"/><bgColor theme=\"4\"/></patternFill></fill></dxf>";
        byte[] xlsx = Create().ToBytes(ExcelFileFormat.Xlsx);
        xlsx = PackageEntries.RewriteXml(xlsx, "xl/styles.xml", static root => {
            root.Elements().Where(static node => node.Name.LocalName == "tableStyles").Remove();
            root.Add(XElement.Parse($"<styles xmlns=\"{root.Name.NamespaceName}\"><tableStyles count=\"2\"><tableStyle name=\"Mine\" pivot=\"0\" table=\"0\" count=\"3\"/><tableStyle name=\"Months\" pivot=\"0\" table=\"0\" count=\"1\"/></tableStyles>"
                + "<extLst><ext uri=\"{46F421CA-312F-682f-3DD2-61675219B42D}\" xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\"><x14:dxfs count=\"2\"><dxf><font><i/></font><fill><gradientFill degree=\"90\"><stop position=\"0\"><color rgb=\"FFF8E162\"/></stop><stop position=\"1\"><color theme=\"5\"/></stop></gradientFill></fill></dxf>" + fill + "</x14:dxfs></ext>"
                + "<ext uri=\"{EB79DEF2-80B8-43e5-95BD-54CBDDF9020C}\" xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\"><x14:slicerStyles defaultSlicerStyle=\"SlicerStyleLight1\"><x14:slicerStyle name=\"Mine\"><x14:slicerStyleElements>"
                + "<x14:slicerStyleElement type=\"selectedItemWithData\" dxfId=\"1\"/><x14:slicerStyleElement type=\"hoveredSelectedItemWithNoData\" dxfId=\"0\"/></x14:slicerStyleElements></x14:slicerStyle></x14:slicerStyles></ext>"
                + "<ext uri=\"{A0A4C193-F2C1-4fcb-8827-314CF55A85BB}\" xmlns:x15=\"http://schemas.microsoft.com/office/spreadsheetml/2010/11/main\"><x15:dxfs count=\"1\">" + fill + "</x15:dxfs></ext>"
                + "<ext uri=\"{9260A510-F301-46a8-8635-F512D64BE5F5}\" xmlns:x15=\"http://schemas.microsoft.com/office/spreadsheetml/2010/11/main\"><x15:timelineStyles defaultTimelineStyle=\"TimeSlicerStyleLight1\"><x15:timelineStyle name=\"Months\"><x15:timelineStyleElements>"
                + "<x15:timelineStyleElement type=\"timeLevel\" dxfId=\"0\"/></x15:timelineStyleElements></x15:timelineStyle></x15:timelineStyles></ext></extLst></styles>").Elements());
        });
        foreach (string part in PackageEntries.Names(xlsx).Where(static name => name.StartsWith("xl/slicers/", StringComparison.Ordinal) || name.StartsWith("xl/timelines/", StringComparison.Ordinal))) {
            xlsx = PackageEntries.RewriteXml(xlsx, part, static root => root.Elements().First().SetAttributeValue("style", root.Name.LocalName == "timelines" ? "Months" : "Mine"));
        }
        return xlsx;
    }

    private static byte[] Rewrite(byte[] package, string part, Func<XlsbRecord, byte[]?> change, int appended = -1) {
        using var output = new MemoryStream();
        foreach (XlsbRecord record in XlsbRecordReader.ReadAll(new MemoryStream(PackageEntries.ReadBytes(package, part)))) XlsbRecordWriter.Write(output, record.Type, change(record) ?? record.Data);
        if (appended >= 0) XlsbRecordWriter.Write(output, appended, Array.Empty<byte>());
        return PackageEntries.Replace(package, part, output.ToArray());
    }

    private static ExcelDocument Load(byte[] workbook) => ExcelDocument.Load(new MemoryStream(workbook));

    private static void AssertSame(string[] expected, ExcelDocument document) => Assert.Equal(string.Join("\n", expected), string.Join("\n", Describe(document)));

    /// <summary>The caches and views as an XLSX workbook has them, with sheets by name, and the drawing objects that show them.</summary>
    private static string[] Describe(ExcelDocument document) {
        byte[] xlsx = document.ToBytes(ExcelFileFormat.Xlsx, Report);
        Dictionary<string, string> sheets = PackageEntries.ReadXml(xlsx, "xl/workbook.xml").Descendants().Where(static node => node.Name.LocalName == "sheet")
            .ToDictionary(static sheet => sheet.Attribute("sheetId")!.Value, static sheet => sheet.Attribute("name")!.Value);
        var lines = new List<string>();
        foreach (string name in PackageEntries.Names(xlsx).Where(static name => name.EndsWith(".xml", StringComparison.Ordinal) && !name.Contains("_rels"))) {
            if (name.StartsWith("xl/drawings/", StringComparison.Ordinal)) {
                string[] frames = PackageEntries.ReadXml(xlsx, name).Descendants().Where(static node => node.Name.LocalName is "slicer" or "timeslicer").Select(static node => node.Name.LocalName + " " + node.Attribute("name")!.Value).ToArray();
                if (frames.Length != 0) lines.Add("frames " + string.Join(", ", frames));
            }
            if (name == "xl/styles.xml") {
                foreach (XElement extension in PackageEntries.ReadXml(xlsx, name).Root!.Elements().Where(static node => node.Name.LocalName == "extLst").Elements()) lines.Add(Write(extension.Elements().Single()));
            }
            if (!name.StartsWith("xl/slicer", StringComparison.Ordinal) && !name.StartsWith("xl/timeline", StringComparison.Ordinal)) continue;
            XElement root = PackageEntries.ReadXml(xlsx, name).Root!;
            bool isView = root.Name.LocalName is "slicers" or "timelines";
            foreach (XElement item in isView ? root.Elements() : new[] { root }) lines.Add(Write(item));
        }
        return lines.OrderBy(static line => line, StringComparer.Ordinal).ToArray();

        string Write(XElement node) => node.Name.LocalName + "(" + string.Join(" ", node.Attributes().Where(static attribute => !attribute.IsNamespaceDeclaration && !IsDefault(attribute))
            .Select(attribute => attribute.Name.LocalName + "=" + (attribute.Name.LocalName == "tabId" ? sheets[attribute.Value] : attribute.Value)).OrderBy(static text => text, StringComparer.Ordinal)
            .Concat(node.Elements().Select(Write))) + ")";
    }

    private static bool IsDefault(XAttribute attribute) => (attribute.Name.LocalName, attribute.Value) is ("sortOrder", "ascending") or ("crossFilter", "showItemsWithDataAtTop")
        or ("showCaption", "1") or ("lockedPosition", "0") or ("columnCount", "1") or ("level", "0") or ("startItem", "0") or ("customListSort", "1") or ("showMissing", "1");
}
