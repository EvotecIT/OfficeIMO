using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Word;
using Xunit;
using Dgm = DocumentFormat.OpenXml.Drawing.Diagrams;
using Dsp = DocumentFormat.OpenXml.Office.Drawing;
using Ole = DocumentFormat.OpenXml.Vml.Office.OleObject;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeIMO.Tests;

/// <summary>Word can't open a file in which two charts or diagrams refer to the same part, and turns the second of two such objects into a picture.</summary>
public class WordContentCopies {
    [Theory]
    [InlineData("table", 2)]
    [InlineData("row", 2)]
    [InlineData("list", 2)]
    [InlineData("section", 2)]
    [InlineData("first section", 2)]
    [InlineData("mail merge rows", 3)]
    [InlineData("mail merge blocks", 4)]
    [InlineData("template blocks", 4)]
    [InlineData("appended document", 2)]
    public void CopiedChartsGetTheirOwnPartAndWorkbook(string copy, int expected) {
        byte[] saved;
        using (WordDocument document = CreateCopies(copy)) {
            Assert.Equal(expected, document.Charts.Count);
            document.Charts[expected - 1].Title = "Changed";
            Assert.Equal(Enumerable.Repeat("Original", expected - 1).Append("Changed"), document.Charts.Select(chart => chart.Title));
            saved = document.ToBytes();
        }

        using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(saved), false);
        MainDocumentPart main = package.MainDocumentPart!;
        List<ChartPart> parts = main.Document!.Descendants<C.ChartReference>().Select(chart => (ChartPart)main.GetPartById(chart.Id!)).ToList();
        Assert.Equal(expected, parts.Select(part => part.Uri).Distinct().Count());
        Assert.Equal(expected, parts.Select(part => part.EmbeddedPackagePart!.Uri).Distinct().Count());
        // A repeated template leaves no chart part behind that nothing refers to.
        Assert.Equal(expected, main.ChartParts.Count());
        uint[] ids = main.Document.Descendants<DocumentFormat.OpenXml.Drawing.Wordprocessing.DocProperties>().Select(drawing => drawing.Id!.Value).ToArray();
        Assert.Equal(expected, ids.Distinct().Count());
    }

    [Fact]
    public void SavingRepairsChartsThatShareAPart() {
        byte[] shared;
        using (WordDocument document = CreateCopies("row")) {
            using var stream = new MemoryStream();
            byte[] saved = document.ToBytes();
            stream.Write(saved, 0, saved.Length);
            using (WordprocessingDocument package = WordprocessingDocument.Open(stream, true)) {
                MainDocumentPart main = package.MainDocumentPart!;
                C.ChartReference[] charts = main.Document!.Descendants<C.ChartReference>().ToArray();
                main.DeletePart(charts[1].Id!);
                charts[1].Id = charts[0].Id;
            }
            shared = stream.ToArray();
        }

        using WordDocument loaded = WordDocument.Load(new MemoryStream(shared));
        using WordprocessingDocument repaired = WordprocessingDocument.Open(new MemoryStream(loaded.ToBytes()), false);
        Assert.Equal(2, repaired.MainDocumentPart!.Document!.Descendants<C.ChartReference>()
            .Select(chart => repaired.MainDocumentPart.GetPartById(chart.Id!).Uri).Distinct().Count());
    }

    [Fact]
    public void ChartsInHeadersTheRedlineSplitsGetTheirOwnPart() {
        using var folder = new TemporaryFolder();
        string source = folder.File("source.docx"), target = folder.File("target.docx"), output = folder.File("redline.docx");
        WriteHeaders(source, "Before", sections: 1);
        WriteHeaders(target, "After", sections: 2);
        WordDocumentComparer.Compare(source, target, output, new WordComparisonOptions { RevisionAuthor = "Author" });

        using WordprocessingDocument package = WordprocessingDocument.Open(output, false);
        // Several sections can refer to one header.
        List<Uri> parts = package.MainDocumentPart!.HeaderParts.GroupBy(header => header.Uri).Select(headers => headers.First())
            .SelectMany(header => header.Header!.Descendants<C.ChartReference>().Select(chart => header.GetPartById(chart.Id!).Uri)).ToList();
        Assert.True(parts.Count > 1);
        Assert.Equal(parts.Count, parts.Distinct().Count());
    }

    [Theory]
    [InlineData("row")]
    [InlineData("template blocks")]
    [InlineData("linked header")]
    [InlineData("appended document")]
    [InlineData("shared by an earlier version")]
    public void CopiedDiagramsAndObjectsGetTheirOwnParts(string copy) {
        using var folder = new TemporaryFolder();
        byte[] saved = CreateObjectCopies(copy, folder);

        using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(saved), false);
        MainDocumentPart main = package.MainDocumentPart!;
        List<OpenXmlPart> stories = copy == "linked header" ? main.HeaderParts.GroupBy(part => part.Uri).Select(parts => (OpenXmlPart)parts.First()).ToList() : new List<OpenXmlPart> { main };
        var diagrams = stories.SelectMany(story => story.RootElement!.Descendants<Dgm.RelationshipIds>().Select(ids => (Story: story, Ids: ids))).ToList();
        Assert.Equal(2, diagrams.Count);
        foreach (Func<Dgm.RelationshipIds, string> reference in new Func<Dgm.RelationshipIds, string>[] {
            ids => ids.DataPart!.Value!, ids => ids.LayoutPart!.Value!, ids => ids.StylePart!.Value!, ids => ids.ColorPart!.Value! })
            Assert.Equal(2, diagrams.Select(diagram => diagram.Story.GetPartById(reference(diagram.Ids)).Uri).Distinct().Count());
        // The data names the relationship of the drawing that Office stores with the diagram.
        List<Uri> drawings = diagrams.Select(diagram => {
            var data = (DiagramDataPart)diagram.Story.GetPartById(diagram.Ids.DataPart!.Value!);
            return Assert.IsType<DiagramPersistLayoutPart>(diagram.Story.GetPartById(
                data.DataModelRoot!.Descendants<Dsp.DataModelExtensionBlock>().Single().RelId!.Value!)).Uri;
        }).ToList();
        Assert.Equal(2, drawings.Distinct().Count());

        var objects = stories.SelectMany(story => story.RootElement!.Descendants<Ole>().Select(ole => (Story: story, Ole: ole))).ToList();
        Assert.Equal(2, objects.Select(item => item.Story.GetPartById(item.Ole.Id!.Value!).Uri).Distinct().Count());
        // A header is a story of its own, so its shape ids don't meet those of another one.
        if (copy != "linked header") Assert.Equal(2, objects.Select(item => item.Ole.ShapeId!.Value).Distinct().Count());
        Assert.All(objects, item => Assert.Equal(item.Ole.ShapeId!.Value,
            item.Ole.Parent!.Descendants<DocumentFormat.OpenXml.Vml.Shape>().Single().Id!.Value));
    }

    /// <summary>Word keeps one object for each shape id, and earlier versions gave every object the same one.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AddedObjectsGetTheirOwnShapes(bool savedByAnEarlierVersion) {
        using var folder = new TemporaryFolder();
        using WordDocument document = WordDocument.Create();
        AddObject(document.AddParagraph(), folder);
        AddObject(document.AddParagraph(), folder);
        byte[] saved = document.ToBytes();
        if (savedByAnEarlierVersion) {
            using WordDocument loaded = WordDocument.Load(new MemoryStream(WordPackageXml.EditSaved(saved, package => {
                foreach (Ole ole in package.MainDocumentPart!.Document!.Descendants<Ole>()) {
                    ole.ShapeId = "_x0000_i1029";
                    ole.Parent!.Descendants<DocumentFormat.OpenXml.Vml.Shape>().Single().Id = "_x0000_i1029";
                }
            })));
            saved = loaded.ToBytes();
        }
        using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(saved), false);
        Ole[] objects = package.MainDocumentPart!.Document!.Descendants<Ole>().ToArray();
        Assert.Equal(2, objects.Select(ole => ole.ShapeId!.Value).Distinct().Count());
        Assert.All(objects, ole => Assert.Equal(ole.ShapeId!.Value, ole.Parent!.Descendants<DocumentFormat.OpenXml.Vml.Shape>().Single().Id!.Value));
    }

    /// <summary>Word writes the content of a text box twice, and both copies refer to the same parts. Two charts in the box need a part each.</summary>
    [Fact]
    public void SavingKeepsTheChartsOfATextBoxAndItsFallbackOnTheSameParts() {
        using WordDocument document = WordDocument.Create();
        AddChart(document.AddParagraph());
        byte[] saved = WordPackageXml.EditSaved(document.ToBytes(), package => {
            var run = package.MainDocumentPart!.Document!.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Single().Parent!;
            OpenXmlElement drawing = run.FirstChild!;
            while (drawing is not DocumentFormat.OpenXml.Wordprocessing.Drawing) drawing = drawing.NextSibling()!;
            var alternate = new AlternateContent();
            run.ReplaceChild(alternate, drawing);
            alternate.Append(new AlternateContentChoice(drawing, drawing.CloneNode(true)) { Requires = "wps" },
                new AlternateContentFallback(drawing.CloneNode(true), drawing.CloneNode(true)));
        });
        using WordDocument loaded = WordDocument.Load(new MemoryStream(saved));
        loaded.AddParagraph("Changed");
        using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(loaded.ToBytes()), false);
        string[] charts = package.MainDocumentPart!.Document!.Descendants<C.ChartReference>().Select(chart => chart.Id!.Value!).ToArray();
        Assert.Equal(4, charts.Length);
        Assert.Equal(charts.Take(2), charts.Skip(2));
        Assert.Equal(2, package.MainDocumentPart.ChartParts.Count());
    }

    private static byte[] CreateObjectCopies(string copy, TemporaryFolder folder) {
        using WordDocument document = WordDocument.Create();
        switch (copy) {
            case "row":
            case "shared by an earlier version":
                WordTable table = document.AddTable(1, 1);
                AddObjects(table.Rows[0].Cells[0].Paragraphs[0], folder);
                table.AddRowFromTemplate(table.Rows[0]);
                if (copy == "row") break;
                byte[] shared = WordPackageXml.EditSaved(document.ToBytes(), package => {
                    MainDocumentPart main = package.MainDocumentPart!;
                    Dgm.RelationshipIds[] diagrams = main.Document!.Descendants<Dgm.RelationshipIds>().ToArray();
                    foreach (OpenXmlAttribute attribute in diagrams[1].GetAttributes()) main.DeletePart(attribute.Value!);
                    foreach (OpenXmlAttribute attribute in diagrams[0].GetAttributes()) diagrams[1].SetAttribute(attribute);
                    Ole[] objects = main.Document.Descendants<Ole>().ToArray();
                    main.DeletePart(objects[1].Id!.Value!);
                    objects[1].Id = objects[0].Id;
                    objects[1].ShapeId = objects[0].ShapeId;
                    objects[1].Parent!.Descendants<DocumentFormat.OpenXml.Vml.Shape>().Single().Id = objects[0].ShapeId;
                });
                using (WordDocument loaded = WordDocument.Load(new MemoryStream(shared))) return loaded.ToBytes();
            case "template blocks":
                document.AddParagraph("{{#each Items}}");
                AddObjects(document.AddParagraph(), folder);
                document.AddParagraph("{{/each Items}}");
                WordTemplate.Apply(document, new Dictionary<string, object?> { ["Items"] = new[] { new Dictionary<string, object?>(), new Dictionary<string, object?>() } });
                break;
            case "linked header":
                AddObjects(document.PageSetup.Header.AddParagraph(), folder);
                document.AddParagraph("First");
                WordSection section = document.AddSection();
                document.AddParagraph("Second");
                section.PageSetup.LinkHeaderToPrevious(OfficeHeaderFooterKind.Default, linked: false);
                break;
            case "appended document":
                AddObjects(document.AddParagraph(), folder);
                using (WordDocument other = WordDocument.Load(new MemoryStream(document.ToBytes()))) document.AppendDocument(other);
                break;
        }
        return document.ToBytes();
    }

    private static void AddObjects(WordParagraph paragraph, TemporaryFolder folder) {
        paragraph.AddSmartArt(WordSmartArtType.CustomSmartArt1);
        AddObject(paragraph, folder);
    }

    private static void AddObject(WordParagraph paragraph, TemporaryFolder folder) {
        string workbook = folder.File("book.xlsx"), icon = folder.File("icon.png");
        File.WriteAllBytes(workbook, OfficeIMO.OpenXml.Internal.OfficeOpenXmlChartWriter.BuildWorkbook(
            new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Value", new[] { 1D, 2D }) }), OfficeChartType.ColumnClustered));
        File.WriteAllBytes(icon, Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=="));
        paragraph.AddEmbeddedObject(workbook, new WordEmbeddedObjectOptions { IconPath = icon });
    }

    internal static WordDocument CreateCopies(string copy) {
        WordDocument document = WordDocument.Create();
        document.AddParagraph("Copies of a chart: " + copy);
        switch (copy) {
            case "table":
                ChartTable(document).Clone();
                break;
            case "row":
                WordTable table = ChartTable(document);
                table.AddRowFromTemplate(table.Rows[0]);
                break;
            case "list":
                WordList list = document.AddList(WordListStyle.Bulleted);
                var data = new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Value", new[] { 1D, 2D }) });
                new WordChart(document, list.AddItem("Item"), "Original", width: OfficeLength.Points(200D), height: OfficeLength.Points(120D))
                    .ConfigureSharedData(OfficeChartType.ColumnClustered, data, OfficeIMO.OpenXml.Internal.OfficeOpenXmlChartWriter.BuildWorkbook(data, OfficeChartType.ColumnClustered));
                list.Clone();
                break;
            case "section":
                AddChart(document.AddParagraph());
                document.Sections[0].Duplicate();
                break;
            case "first section":
                AddChart(document.AddParagraph());
                document.AddSection();
                document.AddParagraph("Second section");
                document.Sections[0].Duplicate();
                break;
            case "mail merge rows":
                WordMailMerge.ExecuteTableRows(ChartTable(document), 0,
                    Enumerable.Range(1, 3).Select(index => (IDictionary<string, string>)new Dictionary<string, string> { ["Name"] = "Row " + index }));
                break;
            case "mail merge blocks":
                AddNestedBlocks(document);
                var inner = new[] { new WordMailMergeBlockData(new Dictionary<string, string>()), new WordMailMergeBlockData(new Dictionary<string, string>()) };
                var regions = new Dictionary<string, IEnumerable<WordMailMergeBlockData>> { ["Inner"] = inner };
                WordMailMerge.ExecuteRepeatingBlockRegions(document, new Dictionary<string, IEnumerable<WordMailMergeBlockData>> {
                    ["Outer"] = new[] { new WordMailMergeBlockData(new Dictionary<string, string>(), regions), new WordMailMergeBlockData(new Dictionary<string, string>(), regions) }
                });
                break;
            case "template blocks":
                AddNestedBlocks(document);
                var item = new Dictionary<string, object?> { ["Inner"] = new[] { new Dictionary<string, object?>(), new Dictionary<string, object?>() } };
                WordTemplate.Apply(document, new Dictionary<string, object?> { ["Outer"] = new[] { item, item } });
                break;
            case "appended document":
                AddChart(document.AddParagraph());
                using (WordDocument other = WordDocument.Load(new MemoryStream(document.ToBytes()))) document.AppendDocument(other);
                break;
            default:
                throw new ArgumentOutOfRangeException(nameof(copy), copy, null);
        }
        return document;
    }

    private static void AddNestedBlocks(WordDocument document) {
        document.AddParagraph("{{#each Outer}}");
        document.AddParagraph("{{#each Inner}}");
        AddChart(document.AddParagraph());
        document.AddParagraph("{{/each Inner}}");
        document.AddParagraph("{{/each Outer}}");
    }

    private static WordTable ChartTable(WordDocument document) {
        WordTable table = document.AddTable(1, 1);
        AddChart(table.Rows[0].Cells[0].Paragraphs[0]);
        return table;
    }

    private static void AddChart(WordParagraph paragraph) =>
        paragraph.AddChart(OfficeChartType.ColumnClustered,
            new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Value", new[] { 1D, 2D }) }),
            new WordChartOptions { Title = "Original", Width = OfficeLength.Points(200D), Height = OfficeLength.Points(120D) });

    private static void WriteHeaders(string path, string text, int sections) {
        using WordDocument document = WordDocument.Create(path);
        AddChart(document.PageSetup.Header.AddParagraph(text));
        document.AddParagraph("Body");
        for (int index = 1; index < sections; index++) {
            document.AddSection();
            document.AddParagraph("Section " + index);
        }
        document.Save();
    }

    private sealed class TemporaryFolder : IDisposable {
        private readonly string _path = Path.Combine(Path.GetTempPath(), "OfficeIMO-" + Guid.NewGuid().ToString("N"));
        internal TemporaryFolder() => Directory.CreateDirectory(_path);
        internal string File(string name) => Path.Combine(_path, name);
        public void Dispose() => Directory.Delete(_path, recursive: true);
    }
}
