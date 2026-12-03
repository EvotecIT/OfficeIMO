using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Word.OpenXml;
using OfficeIMO.OpenXml.Internal;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData("solid", "#FF0000")]
    [InlineData("pct50", "#800080")]
    [InlineData("clear", "#0000FF")]
    public void DocumentStyles_TableRegionResolvesTheAuthoredShadingPattern(string pattern, string color) {
        using WordDocument document = WordDocument.Create();
        WordStyle style = document.Styles.AddTableStyle("PatternedTable", "Patterned Table");
        WordTableStyleRegionFormat region = style.GetTableRegion(WordTableStyleRegion.WholeTable);
        region.FillColor = OfficeColor.Parse("#0000FF");
        OfficeXmlNode shading = style.Node.WChild("tcPr").WChild("shd");
        shading.SetAttribute(WordXml.W, "val", pattern);
        shading.SetAttribute(WordXml.W, "color", "FF0000");

        Assert.Equal(OfficeColor.Parse(color), region.FillColor);
    }

    [Fact]
    public void StyleImportUsesLivePackageAfterEnumeratingRequestedIds() {
        using WordDocument source = WordDocument.Create();
        source.Styles.AddParagraphStyle("ImportAfterEnumeration");
        using WordDocument target = WordDocument.Create();

        target.Styles.Import(source, styleIds: GetRequestedIds());

        Assert.True(target.Styles.Contains("ImportAfterEnumeration"));
        using WordDocument reopened = WordDocument.Load(new MemoryStream(target.ToBytes()));
        Assert.True(reopened.Styles.Contains("ImportAfterEnumeration"));

        IEnumerable<string> GetRequestedIds() {
            yield return "ImportAfterEnumeration";
        }
    }

    [Fact]
    public void StyleRemovalReachesTypedCompatibilityContentAndLeavesOpaqueMarkupIntact() {
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        XNamespace mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        XNamespace other = "urn:officeimo:style-extension";
        byte[] input;
        using (WordDocument author = WordDocument.Create()) {
            author.Styles.AddCharacterStyle("Drop");
            author.AddParagraphFromXml($"""
                <w:p xmlns:w="{w}" xmlns:mc="{mc}" xmlns:x="{other}">
                  <mc:AlternateContent><mc:Choice Requires="x">
                    <w:r><w:rPr><w:rStyle w:val="Drop"/></w:rPr><w:t>Text</w:t></w:r>
                    <x:container><w:r><w:rPr><w:rStyle w:val="Drop"/></w:rPr><w:t>Text</w:t></w:r></x:container>
                  </mc:Choice><mc:Fallback><w:r><w:rPr><w:rStyle w:val="Drop"/></w:rPr><w:t>Text</w:t></w:r></mc:Fallback></mc:AlternateContent>
                </w:p>
                """);
            input = author.ToBytes();
        }

        using WordDocument document = WordDocument.Load(new MemoryStream(input));
        Assert.True(document.Styles.Remove("Drop"));
        using var archive = new ZipArchive(new MemoryStream(document.ToBytes()), ZipArchiveMode.Read);
        using Stream part = archive.GetEntry("word/document.xml")!.Open();
        XElement alternate = XElement.Load(part).Descendants(mc + "AlternateContent").Single();
        Assert.Null(alternate.Element(mc + "Choice")!.Element(w + "r")!.Element(w + "rPr")!.Element(w + "rStyle"));
        Assert.Null(alternate.Element(mc + "Fallback")!.Element(w + "r")!.Element(w + "rPr")!.Element(w + "rStyle"));
        Assert.Equal("Drop", (string?)alternate.Descendants(other + "container").Single()
            .Descendants(w + "rStyle").Single().Attribute(w + "val"));
    }

    [Fact]
    public void DocumentStyles_ImportIgnoresExtensionDefinitionsAndKeepsExtensionLast() {
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        XNamespace extension = "urn:officeimo:style-extension-test";
        using var sourceBytes = Package("Imported", "SourceGhost");
        using var targetBytes = Package(null, "TargetGhost");
        using WordDocument source = WordDocument.Load(sourceBytes, new WordLoadOptions { AccessMode = DocumentAccessMode.ReadOnly });
        using WordDocument target = WordDocument.Load(targetBytes);

        Assert.Throws<KeyNotFoundException>(() => target.Styles.Import(source, styleIds: new[] { "SourceGhost" }));
        WordStyleImportReport report = target.Styles.Import(source, styleIds: new[] { "Imported" });
        Assert.Equal("Imported", Assert.Single(report.Added));
        Assert.Empty(source.OpenXmlSdkFallbacks);
        Assert.Empty(target.OpenXmlSdkFallbacks);
        using var saved = new MemoryStream(target.ToBytes());
        using var archive = new ZipArchive(saved, ZipArchiveMode.Read);
        using Stream part = archive.GetEntry("word/styles.xml")!.Open();
        XElement styles = XElement.Load(part);
        Assert.Equal(extension + "extLst", styles.Elements().Last().Name);
        Assert.Equal("TargetGhost", (string?)styles.Elements().Last().Element(w + "style")!.Attribute(w + "styleId"));
        Assert.Single(styles.Elements(w + "style"), style => (string?)style.Attribute(w + "styleId") == "Imported");

        Assert.True(target.Styles.Remove("Imported"));
        Assert.False(target.Styles.Contains("Imported"));
        Assert.Empty(target.OpenXmlSdkFallbacks);

        MemoryStream Package(string? visible, string hidden) {
            var bytes = new MemoryStream();
            using (var doc = WordDocument.Create()) doc.Save(bytes);
            using (var zip = new ZipArchive(bytes, ZipArchiveMode.Update, leaveOpen: true)) {
                ZipArchiveEntry entry = zip.GetEntry("word/styles.xml")!;
                XElement styles;
                using (Stream input = entry.Open()) styles = XElement.Load(input);
                if (visible != null) styles.Add(Style(visible));
                styles.Add(new XElement(extension + "extLst", Style(hidden)));
                entry.Delete();
                using Stream output = zip.CreateEntry("word/styles.xml").Open();
                styles.Save(output);
            }
            bytes.Position = 0;
            return bytes;
        }

        XElement Style(string id) => new(w + "style", new XAttribute(w + "type", "paragraph"),
            new XAttribute(w + "styleId", id), new XElement(w + "name", new XAttribute(w + "val", id)));
    }

    [Fact]
    public void DocumentStyles_CreatedEditedAndAppliedStylesSurviveReopen() {
        using var stream = new MemoryStream();
        using (WordDocument document = WordDocument.Create(stream)) {
            WordList list = document.AddList(WordListStyle.Numbered);
            WordStyle baseStyle = document.Styles.AddParagraphStyle("ReportBody", "Report Body");
            baseStyle.FontFamily = "Georgia";
            baseStyle.LineSpacing = WordLineSpacing.Multiple(1.5);

            WordStyle step = document.Styles.AddParagraphStyle("ReportStep", "Report Step");
            step.BasedOnStyleId = baseStyle.StyleId;
            step.NextStyleId = baseStyle.StyleId;
            step.Underline = WordUnderlineStyle.Double;
            step.IndentationAfter = OfficeLength.Points(18);
            step.IndentationFirstLine = OfficeLength.Points(9);
            step.ShadingFillColor = OfficeColor.Parse("#FFF2CC");
            step.Borders.BottomStyle = WordBorderStyle.Single;
            step.Borders.BottomSize = OfficeLength.Points(1);
            step.SetList(list, level: 1);

            WordStyle term = document.Styles.AddCharacterStyle("ReportTerm", "Report Term");
            term.Bold = true;
            term.CapsStyle = WordCapsStyle.SmallCaps;
            term.LinkedStyleId = step.StyleId;
            step.LinkedStyleId = term.StyleId;

            WordStyle grid = document.Styles.AddTableStyle("ReportGrid", "Report Grid");
            grid.SetTableBorders(WordBorderStyle.Single, OfficeLength.Points(0.5), OfficeColor.Parse("#9FC5E8"));
            grid.GetTableRegion(WordTableStyleRegion.FirstRow).Bold = true;
            grid.GetTableRegion(WordTableStyleRegion.FirstRow).FillColor = OfficeColor.Parse("#0B5394");

            document.AddParagraph("Check the totals").SetStyle(step)
                .AddText(" carefully").SetCharacterStyle(term);
            document.AddTable(2, 2).SetStyle(grid);
            document.Save();
        }

        stream.Position = 0;
        using WordDocument reopened = WordDocument.Load(stream);
        WordStyle saved = reopened.Styles.Get("Report Step")!;
        Assert.Equal("ReportStep", saved.StyleId);
        Assert.Equal(WordStyleType.Paragraph, saved.Type);
        Assert.True(saved.IsCustom);
        Assert.Equal("ReportBody", saved.BasedOnStyleId);
        Assert.Equal("ReportBody", saved.NextStyleId);
        Assert.Equal("ReportTerm", saved.LinkedStyleId);
        Assert.Equal(WordUnderlineStyle.Double, saved.Underline);
        Assert.Equal(OfficeLength.Points(18), saved.IndentationAfter);
        Assert.Equal(OfficeLength.Points(9), saved.IndentationFirstLine);
        Assert.Equal(OfficeColor.Parse("#FFF2CC"), saved.ShadingFillColor);
        Assert.Equal(WordBorderStyle.Single, saved.Borders.BottomStyle);
        Assert.Equal(1, saved.ListLevel);
        Assert.NotNull(saved.List);
        Assert.Equal(WordLineSpacing.Multiple(1.5), reopened.Styles["ReportBody"].LineSpacing);
        Assert.Equal("Georgia", reopened.Styles["ReportBody"].FontFamily);
        Assert.Equal(WordCapsStyle.SmallCaps, reopened.Styles["ReportTerm"].CapsStyle);
        Assert.True(reopened.Styles["ReportGrid"].GetTableRegion(WordTableStyleRegion.FirstRow).Bold);
        Assert.Equal(OfficeColor.Parse("#0B5394"), reopened.Styles["ReportGrid"].GetTableRegion(WordTableStyleRegion.FirstRow).FillColor);

        WordParagraph paragraph = reopened.Paragraphs.First(item => item.Text == "Check the totals");
        Assert.Equal("ReportStep", paragraph.StyleId);
        Assert.Equal("ReportTerm", reopened.Paragraphs.First(item => item.Text == " carefully").CharacterStyleId);
        Assert.Equal("ReportGrid", reopened.Tables[0].Xml().TableProperties!.TableStyle!.Val!.Value);
        using (var package = WordprocessingDocument.Open(new MemoryStream(reopened.ToBytes(), writable: false), false)) {
            Assert.Empty(new OpenXmlValidator().Validate(package));
        }
    }

    [Fact]
    public void DocumentStyles_BelongToTheirDocument() {
        using WordDocument first = WordDocument.Create();
        using WordDocument second = WordDocument.Create();

        WordStyle style = first.Styles.AddParagraphStyle("OnlyInFirst");

        Assert.False(second.Styles.Contains("OnlyInFirst"));
        Assert.Throws<ArgumentException>(() => second.AddParagraph("Elsewhere").SetStyle(style));
        Assert.Throws<ArgumentException>(() => first.Styles.AddParagraphStyle("OnlyInFirst"));
        Assert.Throws<ArgumentException>(() => first.Styles.AddCharacterStyle("Other", "onlyinfirst"));
        Assert.Throws<ArgumentException>(() => first.AddParagraph("Wrong type").SetCharacterStyle(style));
    }

    [Fact]
    public void DocumentStyles_BasingOnAnExistingCycleDoesNotHang() {
        using WordDocument document = WordDocument.Create();
        WordStyle first = document.Styles.AddParagraphStyle("CycleA");
        WordStyle second = document.Styles.AddParagraphStyle("CycleB");
        second.BasedOnStyleId = first.StyleId;
        // A loaded document can already contain a cycle the setter would refuse to create.
        OfficeXmlNode firstStyle = first.Node;
        firstStyle.GetOrAddChild(WordXml.W, "basedOn", WordStyle.StyleOrder).SetAttribute(WordXml.W, "val", second.StyleId);
        WordStyle third = document.Styles.AddParagraphStyle("CycleC");

        third.BasedOnStyleId = first.StyleId;

        Assert.Equal("CycleA", third.BasedOnStyleId);
    }

    [Fact]
    public void DocumentStyles_ImportRenamesAStyleWhoseNameATargetStyleOfAnotherTypeUses() {
        using WordDocument source = WordDocument.Create();
        source.Styles.AddParagraphStyle("NoteParagraph", "Note").Bold = true;

        using WordDocument target = WordDocument.Create();
        target.Styles.AddCharacterStyle("NoteCharacter", "Note");

        WordStyleImportReport report = target.Styles.Import(source, WordStyleConflictMode.KeepTarget, new[] { "NoteParagraph" });

        Assert.Equal("NoteParagraph_1", report.Renamed["NoteParagraph"]);
        Assert.Equal(WordStyleType.Character, target.Styles.Get("Note")!.Type);
        Assert.Equal("Note 1", target.Styles["NoteParagraph_1"].Name);
        Assert.True(target.Styles["NoteParagraph_1"].Bold);
    }

    [Fact]
    public void DocumentStyles_ImportNeverRenamesOntoTheIdentifierOfAnotherImportedStyle() {
        using WordDocument source = WordDocument.Create();
        source.Styles.AddParagraphStyle("Note", "Note");
        source.Styles.AddParagraphStyle("Note_1", "Other").Italic = true;

        using WordDocument target = WordDocument.Create();
        target.Styles.AddCharacterStyle("NoteCharacter", "Note");

        WordStyleImportReport report = target.Styles.Import(source, WordStyleConflictMode.KeepTarget, new[] { "Note", "Note_1" });

        Assert.Equal("Note_2", report.Renamed["Note"]);
        Assert.Contains("Note_1", report.Added);
        Assert.True(target.Styles["Note_1"].Italic);
        Assert.Equal(target.Styles.Count, target.Styles.Select(style => style.StyleId).Distinct(StringComparer.Ordinal).Count());
    }

    [Fact]
    public void DocumentStyles_RemovingAStyleClearsListLevelsLinkedToIt() {
        using WordDocument document = WordDocument.Create();
        WordList list = document.AddList(WordListStyle.Numbered);
        list.AddItem("Item");
        document.Styles.AddParagraphStyle("ListHeading");
        // Word links a list level to a paragraph style with w:pStyle.
        WordPartXml.EditNumbering(document, numbering => numbering.Descendants<Level>().First()
            .ParagraphStyleIdInLevel = new ParagraphStyleIdInLevel { Val = "ListHeading" });

        Assert.True(document.Styles.Remove("ListHeading"));

        Assert.DoesNotContain(WordPartXml.Numbering(document)!
            .Descendants<ParagraphStyleIdInLevel>(), link => link.Val?.Value == "ListHeading");
    }

    [Fact]
    public void DocumentStyles_RemovingAStyleRebasesDependentsAndClearsReferences() {
        using WordDocument document = WordDocument.Create();
        WordStyle parent = document.Styles.AddParagraphStyle("Parent");
        WordStyle middle = document.Styles.AddParagraphStyle("Middle");
        middle.BasedOnStyleId = parent.StyleId;
        WordStyle child = document.Styles.AddParagraphStyle("Child");
        child.BasedOnStyleId = middle.StyleId;
        child.NextStyleId = middle.StyleId;
        WordParagraph paragraph = document.AddParagraph("Uses middle").SetStyle(middle);

        Assert.Throws<ArgumentException>(() => parent.BasedOnStyleId = child.StyleId);
        Assert.True(document.Styles.Remove("Middle"));

        Assert.False(document.Styles.Contains("Middle"));
        Assert.Equal("Parent", child.BasedOnStyleId);
        Assert.Null(child.NextStyleId);
        Assert.Null(paragraph.StyleId);
        Assert.Throws<InvalidOperationException>(() => middle.Bold = true);
        Assert.Throws<InvalidOperationException>(() => document.Styles.Remove("Normal"));
        Assert.False(document.Styles.Remove("Middle"));
    }

    [Fact]
    public void DocumentStyles_ImportFromWordTemplateMatchesLocalizedBuiltInStylesByName() {
        using WordDocument template = WordDocument.Load(Path.Combine(_directoryDocuments, "ExampleTemplate.dotx"),
            new WordLoadOptions { AccessMode = DocumentAccessMode.ReadOnly });
        using WordDocument document = WordDocument.Create();

        WordStyleImportReport report = document.Styles.Import(template, styleIds: new[] { "Liste", "Titel" });

        // Word's German template names its built-in styles in English, so they map onto this document's own.
        Assert.Contains("Normal", report.Kept);
        Assert.Contains("Title", report.Kept);
        Assert.Contains("Liste", report.Added);
        Assert.Contains("Textbody", report.Added);
        Assert.Contains("Heading", report.Added);
        Assert.False(document.Styles.Contains("Standard"));
        Assert.Equal("Textbody", document.Styles["Liste"].BasedOnStyleId);
        Assert.Equal("Normal", document.Styles["Textbody"].BasedOnStyleId);
        Assert.Throws<KeyNotFoundException>(() => document.Styles.Import(template, styleIds: new[] { "Missing" }));
    }

    [Theory]
    [InlineData(WordStyleConflictMode.KeepTarget)]
    [InlineData(WordStyleConflictMode.Overwrite)]
    [InlineData(WordStyleConflictMode.Rename)]
    public void DocumentStyles_ImportResolvesConflictsAndCarriesDependenciesAndLists(WordStyleConflictMode mode) {
        using WordDocument source = WordDocument.Create();
        WordList sourceList = source.AddList(WordListStyle.Numbered);
        sourceList.AddItem("Source list item");
        WordStyle sourceBase = source.Styles.AddParagraphStyle("BrandBase", "Brand Base");
        sourceBase.FontFamily = "Georgia";
        WordStyle sourceBrand = source.Styles.AddParagraphStyle("Brand");
        sourceBrand.BasedOnStyleId = sourceBase.StyleId;
        sourceBrand.Bold = true;
        sourceBrand.SetList(sourceList);
        WordStyle sourceTable = source.Styles.AddParagraphStyle("Grid", "Source Grid");
        sourceTable.Italic = true;

        using var targetStream = new MemoryStream();
        int targetList;
        using (WordDocument target = WordDocument.Create(targetStream)) {
            WordList bullets = target.AddList(WordListStyle.Bulleted);
            bullets.AddItem("Target list item");
            targetList = bullets.NumberId;
            target.Styles.AddParagraphStyle("Brand").Italic = true;
            // Same identifier, different type: never kept or overwritten.
            target.Styles.AddCharacterStyle("Grid", "Target Grid");

            WordStyleImportReport report = target.Styles.Import(source, mode, new[] { "Brand", "Grid" });

            Assert.Equal(new[] { "BrandBase" }, report.Added);
            Assert.Contains("Normal", report.Kept);
            Assert.Equal("Grid_1", report.Renamed["Grid"]);
            Assert.Equal(WordStyleType.Character, target.Styles["Grid"].Type);
            Assert.True(target.Styles["Grid_1"].Italic);
            switch (mode) {
                case WordStyleConflictMode.KeepTarget:
                    Assert.Contains("Brand", report.Kept);
                    Assert.True(target.Styles["Brand"].Italic);
                    Assert.Null(target.Styles["Brand"].Bold);
                    break;
                case WordStyleConflictMode.Overwrite:
                    Assert.Contains("Brand", report.Replaced);
                    Assert.True(target.Styles["Brand"].Bold);
                    Assert.Null(target.Styles["Brand"].Italic);
                    Assert.Equal("BrandBase", target.Styles["Brand"].BasedOnStyleId);
                    break;
                case WordStyleConflictMode.Rename:
                    Assert.Equal("Brand_1", report.Renamed["Brand"]);
                    Assert.Equal("Brand 1", target.Styles["Brand_1"].Name);
                    Assert.True(target.Styles["Brand_1"].Bold);
                    Assert.True(target.Styles["Brand"].Italic);
                    break;
            }
            target.Save();
        }

        targetStream.Position = 0;
        using WordDocument reopened = WordDocument.Load(targetStream);
        using (var package = WordprocessingDocument.Open(new MemoryStream(reopened.ToBytes(), writable: false), false)) {
            Assert.Empty(new OpenXmlValidator().Validate(package));
        }
        Numbering numbering = WordPartXml.Numbering(reopened)!;
        Assert.Equal(numbering.Elements<NumberingInstance>().Count(), numbering.Elements<NumberingInstance>().Select(item => item.NumberID!.Value).Distinct().Count());
        Assert.Equal(numbering.Elements<AbstractNum>().Count(), numbering.Elements<AbstractNum>().Select(item => item.AbstractNumberId!.Value).Distinct().Count());
        string? importedBrand = mode switch {
            WordStyleConflictMode.Overwrite => "Brand",
            WordStyleConflictMode.Rename => "Brand_1",
            _ => null
        };
        if (importedBrand != null) {
            // The imported style numbers with its own copy of the source list, not with the target's list.
            int importedList = reopened.Styles[importedBrand].List!.NumberId;
            Assert.NotEqual(targetList, importedList);
            NumberingInstance instance = Assert.Single(numbering.Elements<NumberingInstance>(), item => item.NumberID!.Value == importedList);
            Assert.Contains(numbering.Elements<AbstractNum>(), item => item.AbstractNumberId!.Value == instance.AbstractNumId!.Val!.Value);
        }
    }

    [Fact]
    public void DocumentStyles_GetOrAddReturnsTheDocumentsDefinitionOrAddsTheLibraryOne() {
        using var stream = new MemoryStream();
        using (WordDocument document = WordDocument.Create(stream)) {
            WordStyle heading = document.Styles.GetOrAdd(WordParagraphStyles.Heading2);
            heading.ThemeColor = WordThemeColor.Accent2;
            Assert.Equal(heading.Node, document.Styles.GetOrAdd(WordParagraphStyles.Heading2).Node);
            Assert.Equal(WordStyleType.Table, document.Styles.GetOrAdd(WordTableStyle.GridTable1Light).Type);
            document.AddParagraph("Styled").Style = WordParagraphStyles.Heading2;
            document.Save();
        }

        stream.Position = 0;
        using WordDocument reopened = WordDocument.Load(stream);
        Assert.Equal(WordThemeColor.Accent2, reopened.Styles["Heading2"].ThemeColor);
        Assert.Equal(reopened.Theme.GetColor(WordThemeColor.Accent2), reopened.Styles["Heading2"].Color);
    }
}
