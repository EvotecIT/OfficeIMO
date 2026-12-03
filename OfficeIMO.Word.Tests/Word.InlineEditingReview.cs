using System.IO.Compression;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using Xunit;
using ChartReference = DocumentFormat.OpenXml.Drawing.Charts.ChartReference;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void InlineEditing_RetainedHyperlinkAndTextBoxStillEditAfterValidation(bool header) {
        using var document = WordDocument.Create();
        WordParagraph paragraph = header ? document.Sections[0].PageSetup.Header.AddParagraph("Header") : document.AddParagraph("Body");
        WordHyperLink link = paragraph.AddHyperLink("Before", new Uri("https://example.test/retained"));
        WordTextBox box = paragraph.AddTextBox("Caption", WordImageTextWrapping.Square);
        document.ValidateDocument();

        link.Text = "After";
        box.Description = "Updated description";

        using var saved = WordDocument.Load(new MemoryStream(document.ToBytes()));
        var paragraphs = header ? saved.Sections[0].PageSetup.Header.Paragraphs : saved.Paragraphs;
        Assert.Equal("After", paragraphs.Select(p => p.Hyperlink).First(item => item != null)!.Text);
        Assert.Equal("Updated description", paragraphs.Select(p => p.TextBox).First(item => item != null)!.Description);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void InlineEditing_RetainedControlWatermarkAndGroupStillEditAfterPropertiesAreRead(bool header) {
        using var document = WordDocument.Create();
        WordCheckBox checkBox = document.AddParagraph().AddCheckBox(tag: "approval");
        WordSection section = document.Sections[0];
        WordWatermark watermark = header
            ? new WordWatermark(document, section, section.PageSetup.Header, WordWatermarkStyle.Text, "Draft")
            : section.AddWatermark(WordWatermarkStyle.Text, "Draft");
        WordShapeGroup group = document.AddParagraph().AddShapeGroup(new[] {
            new WordShapeGroupItem(WordShapeType.Rectangle, OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Points(20), OfficeLength.Points(10)),
            new WordShapeGroupItem(WordShapeType.Ellipse, OfficeLength.Points(20), OfficeLength.Zero, OfficeLength.Points(20), OfficeLength.Points(10))
        });
        _ = document.Properties.Title;
        checkBox.IsChecked = true;
        watermark.Text = "Approved";
        group.Remove();

        using var saved = new MemoryStream(document.ToBytes());
        using var reopened = WordDocument.Load(saved);
        Assert.True(reopened.Paragraphs.Select(p => p.CheckBox).First(item => item != null)!.IsChecked);
        using var zip = new ZipArchive(new MemoryStream(saved.ToArray()), ZipArchiveMode.Read);
        Assert.DoesNotContain(InlineEditingXml(zip, "word/document.xml").Descendants(), n => n.Name.LocalName == "wgp");
        Assert.Contains(zip.Entries.Where(e => e.FullName == "word/document.xml" || e.FullName.StartsWith("word/header", StringComparison.Ordinal))
            .SelectMany(e => InlineEditingXml(zip, e.FullName).Descendants()),
            n => n.Name.LocalName == "textpath" && (string?)n.Attribute("string") == "Approved");
    }

    [Fact]
    public void InlineEditing_RetainedContentControlStillEditsAfterAddingTable() {
        using var document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph();
        WordCheckBox checkBox = paragraph.AddCheckBox(tag: "approval");
        Assert.Empty(document.OpenXmlSdkFallbacks);

        document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text = "Table text";
        checkBox.IsChecked = true;

        using var reopened = WordDocument.Load(new MemoryStream(document.ToBytes()));
        Assert.True(reopened.Paragraphs.Select(p => p.CheckBox).Single(c => c?.Tag == "approval")!.IsChecked);
        Assert.Equal("Table text", Assert.Single(reopened.Tables).Rows[0].Cells[0].Paragraphs[0].Text);
    }

    [Fact]
    public void InlineEditing_DeepTextBoxParagraphRemainsEditableAfterSdkHandoff() {
        using var document = WordDocument.Create();
        WordTextBox box = document.AddTextBox("Outer");
        for (int depth = 0; depth < 128; depth++)
            box = box.Paragraphs[0].AddTextBox("Nested", WordImageTextWrapping.Square);
        WordParagraph retained = box.Paragraphs[0];
        Assert.Empty(document.OpenXmlSdkFallbacks);

        WordprocessingDocument package = document._wordprocessingDocument;
        retained.Text = "Deepest edit";

        Assert.Contains(package.MainDocumentPart!.Document.Descendants<Text>(), t => t.Text == "Deepest edit");
    }

    [Fact]
    public void InlineEditing_VisibleRunTextSkipsVendorMarkupAndInactiveBranches() {
        using var fixture = WordDocument.Create();
        var run = new Run {
            InnerXml = """
                <w:t xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">Before</w:t>
                <vendor:extension xmlns:vendor="urn:officeimo:review" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:t>Hidden</w:t></vendor:extension>
                <mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                                     xmlns:vendor="urn:officeimo:review"
                                     xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <mc:Choice Requires="vendor"><w:t>Inactive</w:t></mc:Choice>
                  <mc:Fallback><w:t>Fallback</w:t><vendor:extension><w:t>Also hidden</w:t></vendor:extension></mc:Fallback>
                </mc:AlternateContent>
                <w:t xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">After</w:t>
                """
        };
        WordPartXml.EditDocument(fixture, root => {
            root.AddNamespaceDeclaration("vendor", "urn:officeimo:review");
            root.MCAttributes = new MarkupCompatibilityAttributes { Ignorable = "vendor" };
            root.Body!.PrependChild(new Paragraph(run));
        });
        using var document = WordDocument.Load(new MemoryStream(fixture.ToBytes()));

        Assert.Equal("BeforeFallbackAfter", document.Paragraphs[0].Text);
        Assert.Empty(document.OpenXmlSdkFallbacks);
    }

    [Fact]
    public void InlineEditing_RetainedEquationAndBreaksStillEditAfterOpeningPackage() {
        using var document = WordDocument.Create();
        WordEquation equation = document.AddParagraph().AddEquation("""
            <m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
              <m:r><m:t>before</m:t></m:r>
            </m:oMath>
            """);
        var paragraph = document.AddParagraph("Kept");
        WordBreak pageBreak = paragraph.AddBreak(WordBreakType.Page).Break!;
        WordTabChar tab = paragraph.AddTab().Tab!;

        equation.Text = "after";
        pageBreak.Remove();
        tab.Remove();

        using var zip = new ZipArchive(new MemoryStream(document.ToBytes()), ZipArchiveMode.Read);
        var saved = InlineEditingXml(zip, "word/document.xml");
        XNamespace m = "http://schemas.openxmlformats.org/officeDocument/2006/math";
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        Assert.Equal("after", Assert.Single(saved.Descendants(m + "t")).Value);
        Assert.Empty(saved.Descendants(w + "br"));
        Assert.Empty(saved.Descendants(w + "tab"));
        Assert.Contains(saved.Descendants(w + "t"), node => node.Value == "Kept");
    }

    [Fact]
    public void InlineEditing_RemovingHyperlinkRunKeepsSiblingsAndSharedTarget() {
        var target = new Uri("https://example.test/shared");
        using var fixture = WordDocument.Create();
        WordParagraph paragraph = fixture.AddParagraph("Outside");
        WordHyperLink link = WordHyperLink.AddHyperLink(paragraph, new[] {
            fixture.AddParagraph("First"), fixture.AddParagraph("Second")
        }, target);
        WordHyperLink shared = fixture.AddParagraph().AddHyperLink("Shared", target);
        shared.Id = link.Id;
        using var document = WordDocument.Load(new MemoryStream(fixture.ToBytes()));
        var retained = document.Paragraphs.Select(p => p.Hyperlink).First(item => item != null)!;

        retained.Runs[0].Remove();

        using var output = new MemoryStream(document.ToBytes());
        using var reopened = WordprocessingDocument.Open(output, false);
        MainDocumentPart main = reopened.MainDocumentPart!;
        Hyperlink[] links = main.Document.Descendants<Hyperlink>().ToArray();
        Assert.Equal(new[] { "Second", "Shared" }, links.Select(item => item.InnerText));
        Assert.Equal(links[0].Id!.Value, links[1].Id!.Value);
        Assert.Equal(target, Assert.Single(main.HyperlinkRelationships, r => r.Id == links[0].Id!.Value).Uri);
        Assert.Contains(main.Document.Body!.Elements<Paragraph>().First().Elements<Run>(), run => run.InnerText == "Outside");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void InlineEditing_RemoveSelectedControlKeepsRunsAndTerminalExtension(bool openSdk) {
        using var fixture = WordDocument.Create();
        const string w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        var paragraph = new Paragraph {
            InnerXml = $"""
                <w:r xmlns:w="{w}"><w:t>Before</w:t></w:r>
                <w:sdt xmlns:w="{w}"><w:sdtPr><w:tag w:val="remove"/></w:sdtPr><w:sdtContent><w:r><w:t>Remove</w:t></w:r></w:sdtContent></w:sdt>
                <w:sdt xmlns:w="{w}"><w:sdtPr><w:tag w:val="keep"/></w:sdtPr><w:sdtContent><w:r><w:t>Keep</w:t></w:r></w:sdtContent></w:sdt>
                <w:r xmlns:w="{w}"><w:t>After</w:t></w:r>
                <v:extLst xmlns:v="urn:officeimo:review"><v:marker>Preserve</v:marker></v:extLst>
                """
        };
        WordPartXml.EditBody(fixture, body => body.PrependChild(paragraph));
        using var document = WordDocument.Load(new MemoryStream(fixture.ToBytes()));
        WordParagraph selected = document.Paragraphs.SelectMany(p => new[] {p}.Concat(p.GetRuns()))
            .First(p => p.StructuredDocumentTag?.Tag == "remove");
        if (openSdk) _ = document._wordprocessingDocument;
        selected.Remove();

        using var zip = new ZipArchive(new MemoryStream(document.ToBytes()), ZipArchiveMode.Read);
        var saved = InlineEditingXml(zip, "word/document.xml").Descendants(XName.Get("p", w)).First();
        Assert.Equal(new[] { "Before", "Keep", "After" }, saved.Descendants(XName.Get("t", w)).Select(n => n.Value));
        Assert.Equal("Preserve", saved.Elements().Last().Value);
        Assert.Equal("keep", (string?)Assert.Single(saved.Descendants(XName.Get("tag", w))).Attribute(XName.Get("val", w)));
    }

    [Fact]
    public void InlineEditing_SharedHeaderWithTableIsReplacedOnceAcrossSdkOpening() {
        using var fixture = WordDocument.Create();
        var later = fixture.AddSection();
        fixture.AddSection();
        var header = later.PageSetup.Header;
        header.AddParagraph("TOKEN header");
        string referenceId = string.Empty;
        WordPartXml.EditDocument(fixture, root => {
            var section = root.Descendants<SectionProperties>().ToArray();
            var reference = Assert.Single(section[1].Elements<HeaderReference>());
            section[2].PrependChild(reference.CloneNode(true));
            referenceId = reference.Id!.Value!;
        });
        WordPackageXml.Edit(fixture, WordPartXml.MainPart(fixture).GetPartById(referenceId)!, xml => new Header(xml),
            header => header.Append(new Table(new TableProperties(), new TableGrid(new GridColumn()),
                new TableRow(new TableCell(new Paragraph(new Run(new Text("TOKEN cell"))))))));
        using var document = WordDocument.Load(new MemoryStream(fixture.ToBytes()));

        int count = document.ReplaceAll("TOKEN", "TOKEN filled");

        using var reopened = WordprocessingDocument.Open(new MemoryStream(document.ToBytes()), false);
        var headerWithTable = reopened.MainDocumentPart!.HeaderParts.Single(p => p.Header.Elements<Table>().Any());
        Assert.Equal(new[] { "TOKEN filled header", "TOKEN filled cell" },
            headerWithTable.Header.Descendants<Text>().Select(node => node.Text));
        Assert.Equal(2, count);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void InlineEditing_RemovingChartPrunesItsWorkbookAndKeepsSharedParts(bool openSdk) {
        using var fixture = WordDocument.Create();
        var chartData = new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("Series", new[] { 3d }) });
        fixture.AddChart(OfficeChartType.ColumnClustered, chartData);
        fixture.AddChart(OfficeChartType.ColumnClustered, chartData);
        MainDocumentPart main = fixture._wordprocessingDocument.MainDocumentPart!;
        var drawings = main.Document.Descendants<ChartReference>().ToArray();
        drawings[0].Ancestors<Run>().First().PrependChild(new Text("Remove chart"));
        var removed = (ChartPart)main.GetPartById(drawings[0].Id!.Value!);
        var kept = (ChartPart)main.GetPartById(drawings[1].Id!.Value!);
        var workbook = removed.EmbeddedPackagePart!;
        var shared = removed.AddNewPart<ImagePart>("image/png");
        shared.FeedData(new MemoryStream(new byte[] { 4, 5, 6 }));
        kept.AddPart(shared);
        string removedPath = removed.Uri.OriginalString.TrimStart('/');
        string workbookPath = workbook.Uri.OriginalString.TrimStart('/');
        string sharedPath = shared.Uri.OriginalString.TrimStart('/');
        using var document = WordDocument.Load(new MemoryStream(fixture.ToBytes()));
        if (openSdk) _ = document._wordprocessingDocument;
        document.Paragraphs.First(p => p.Text == "Remove chart").Remove();

        byte[] bytes = document.ToBytes();
        using var zip = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
        Assert.Null(zip.GetEntry(removedPath));
        Assert.Null(zip.GetEntry(workbookPath));
        Assert.NotNull(zip.GetEntry(sharedPath));
        using var reopened = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        Assert.Single(reopened.MainDocumentPart!.ChartParts);
        Assert.Single(reopened.MainDocumentPart.Document.Descendants<ChartReference>());
    }

    [Theory]
    [InlineData("image")]
    [InlineData("diagram")]
    [InlineData("ole")]
    [InlineData("package")]
    public void InlineEditing_RemovingParagraphPrunesItsDirectAssets(string kind) {
        using var fixture = WordDocument.Create();
        const string relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
        (string relationshipType, string contentType, string name) = kind switch {
            "image" => (relationships + "image", "image/png", "/word/media/image.png"),
            "diagram" => (relationships + "diagramData", "application/vnd.openxmlformats-officedocument.drawingml.diagramData+xml",
                "/word/diagrams/data.xml"),
            "ole" => (relationships + "oleObject", "application/vnd.openxmlformats-officedocument.oleObject", "/word/embeddings/oleObject.bin"),
            _ => (relationships + "package", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "/word/embeddings/package.xlsx")
        };
        byte[] payload = kind == "diagram"
            ? System.Text.Encoding.UTF8.GetBytes("<dgm:dataModel xmlns:dgm='http://schemas.openxmlformats.org/drawingml/2006/diagram'/>")
            : new byte[] { 1, 2, 3 };
        (WordPartView asset, string id) = WordPackageXml.AddPart(fixture, WordPartXml.MainPart(fixture).PartName,
            relationshipType, contentType, name, payload);
        string element = kind switch {
            "image" => $"<a:blip xmlns:a='http://schemas.openxmlformats.org/drawingml/2006/main' r:embed='{id}'/>",
            "diagram" => $"<dgm:relIds xmlns:dgm='http://schemas.openxmlformats.org/drawingml/2006/diagram' r:dm='{id}'/>",
            _ => $"<o:OLEObject xmlns:o='urn:schemas-microsoft-com:office:office' r:id='{id}'/>"
        };
        var run = new Run {
            InnerXml = $"""
                <w:t xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">Remove asset</w:t>
                <w:object xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">{element}</w:object>
                """
        };
        WordPartXml.EditBody(fixture, body => body.PrependChild(new Paragraph(run)));
        fixture.AddParagraph("Retained");
        string partName = asset.PartName.TrimStart('/');
        using var document = WordDocument.Load(new MemoryStream(fixture.ToBytes()));

        document.Paragraphs.First(p => p.Text == "Remove asset").Remove();

        byte[] saved = document.ToBytes();
        using var zip = new ZipArchive(new MemoryStream(saved), ZipArchiveMode.Read);
        Assert.Null(zip.GetEntry(partName));
        using var reopened = WordprocessingDocument.Open(new MemoryStream(saved), false);
        Assert.DoesNotContain(reopened.MainDocumentPart!.Parts, child => child.RelationshipId == id);
        Assert.Contains("Retained", reopened.MainDocumentPart.Document.Body!.InnerText);
    }

    [Fact]
    public void InlineEditing_BareSchemeColorStillResolvesWithoutThemePart() {
        using var fixture = WordDocument.Create();
        fixture.AddShapeDrawing(WordShapeType.Rectangle, OfficeLength.Points(24), OfficeLength.Points(24))
            .FillColor = OfficeColor.Accent1;
        if (WordPackageXml.Parts(fixture, WordPackageView.ThemeRelationshipType).FirstOrDefault() is { } theme)
            WordPackageXml.DeletePart(fixture, theme);
        using var document = WordDocument.Load(new MemoryStream(fixture.ToBytes()));

        using var reopened = WordDocument.Load(new MemoryStream(document.ToBytes()));
        WordShape shape = reopened.Paragraphs.Select(p => p.Shape).First(item => item != null)!;
        Assert.Equal(OfficeColor.Accent1.Resolve(OfficeTheme.Default), shape.FillColor);
    }

    [Fact]
    public void InlineEditing_SvgInsideVendorExtensionWrapperIsReadAfterSave() {
        using var fixture = WordDocument.Create();
        byte[] png = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAEElEQVR4nGP4z8APRAwQCgAhVgQ5cqX/DQAAAABJRU5ErkJggg==");
        fixture.AddParagraph().AddImage(new MemoryStream(png), "fallback.png");
        byte[] vector = System.Text.Encoding.UTF8.GetBytes("<svg xmlns='http://www.w3.org/2000/svg' width='1' height='1'/>");
        string svgId = WordPartXml.MainPart(fixture).AddImagePart("image/svg+xml", new MemoryStream(vector));
        WordPartXml.EditDocument(fixture, root => {
            var blip = root.Descendants<DocumentFormat.OpenXml.Drawing.Blip>().Single();
            var list = blip.GetFirstChild<DocumentFormat.OpenXml.Drawing.BlipExtensionList>() ??
                blip.AppendChild(new DocumentFormat.OpenXml.Drawing.BlipExtensionList());
            list.Append(new DocumentFormat.OpenXml.Drawing.BlipExtension {
                Uri = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}",
                InnerXml = $"""
                    <v:wrapper xmlns:v="urn:officeimo:review"
                               xmlns:svg="http://schemas.microsoft.com/office/drawing/2016/SVG/main"
                               xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                      <svg:svgBlip r:embed="{svgId}"/>
                    </v:wrapper>
                    """
            });
        });
        using var document = WordDocument.Load(new MemoryStream(fixture.ToBytes()));

        using var reopened = WordDocument.Load(new MemoryStream(document.ToBytes()));
        WordImage image = reopened.Paragraphs.Select(p => p.Image).First(item => item != null)!;
        Assert.Equal(vector, image.ToBytes());
    }

    [Fact]
    public void InlineEditing_WatermarkGeometryKeepsColonsInOtherStyleValues() {
        using var fixture = WordDocument.Create();
        fixture.Sections[0].AddWatermark(WordWatermarkStyle.Text, "Draft");
        WordPartXml.EditDocument(fixture, root => {
            var vml = root.Descendants<DocumentFormat.OpenXml.Vml.Shape>().Single();
            vml.Style = vml.Style?.Value + ";vendor-setting:urn:officeimo:watermark";
        });
        using var document = WordDocument.Load(new MemoryStream(fixture.ToBytes()));

        Assert.Single(document.Sections[0].Watermarks).Width = OfficeLength.Points(80);

        using var reopened = WordprocessingDocument.Open(new MemoryStream(document.ToBytes()), false);
        var shape = reopened.MainDocumentPart!.Document.Descendants<DocumentFormat.OpenXml.Vml.Shape>().Single();
        Assert.Contains("vendor-setting:urn:officeimo:watermark", shape.Style!.Value);
        Assert.Contains("width:80pt", shape.Style.Value);
    }

    [Fact]
    public void InlineEditing_ReattachesDetachedListItemBeforeSaving() {
        using var document = WordDocument.Create();
        WordList list = document.AddListBulleted();
        WordParagraph item = list.AddItem("List item");
        document.AddParagraph("Outside");
        item.ParagraphNode.Remove();

        document.AddParagraph(item);

        using var reopened = WordDocument.Load(new MemoryStream(document.ToBytes()));
        Assert.Equal(new[] { "Outside", "List item" }, reopened.Paragraphs.Select(paragraph => paragraph.Text));
        Assert.True(reopened.Paragraphs.Last().IsListItem);
    }

    private static XDocument InlineEditingXml(ZipArchive zip, string partName) {
        using var stream = zip.GetEntry(partName)!.Open();
        return XDocument.Load(stream);
    }
}
