using System.IO.Compression;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>
/// A refreshed table of contents keeps its text for an empty table in a glossary placeholder. The placeholder's name
/// comes from the glossary, so refreshing the same document always writes the same parts.
/// </summary>
public sealed class WordTocPlaceholderNameTests {
    private const string WordEmptyText = "No table of contents entries found.";

    [Fact]
    public void RefreshingTheSameDocumentTwiceWritesTheSameParts() {
        byte[] source = CreateSource(tables: 1, WordEmptyText);

        Assert.Equal(PackageEntries(Refresh(source)), PackageEntries(Refresh(source)));
    }

    [Fact]
    public void RefreshNamesTheNewPlaceholderAndReusesItOnTheNextRefresh() {
        byte[] refreshed = Refresh(CreateSource(tables: 1, WordEmptyText));

        Assert.Equal(new[] { "OfficeIMO_TocPlaceholder_1" }, PlaceholderReferences(refreshed));
        Assert.Equal(new[] { ("OfficeIMO_TocPlaceholder_1", WordEmptyText) }, GlossaryParts(refreshed));

        byte[] again = Refresh(refreshed);
        Assert.Equal(new[] { "OfficeIMO_TocPlaceholder_1" }, PlaceholderReferences(again));
        Assert.Equal(new[] { ("OfficeIMO_TocPlaceholder_1", WordEmptyText) }, GlossaryParts(again));
    }

    [Fact]
    public void AnAppendedTableKeepsItsOwnEmptyText() {
        using var appended = new MemoryStream();
        using (WordDocument destination = WordDocument.Load(new MemoryStream(Refresh(CreateSource(tables: 1, WordEmptyText)))))
        using (WordDocument source = WordDocument.Load(new MemoryStream(Refresh(CreateSource(tables: 1, "Keine Einträge gefunden."))))) {
            destination.AppendDocument(source);
            destination.Save(appended);
        }

        Assert.Equal(new[] { "OfficeIMO_TocPlaceholder_1", "OfficeIMO_TocPlaceholder_2" }, PlaceholderReferences(appended.ToArray()));
        Assert.Equal(new[] { ("OfficeIMO_TocPlaceholder_1", WordEmptyText), ("OfficeIMO_TocPlaceholder_2", "Keine Einträge gefunden.") },
            GlossaryParts(appended.ToArray()));
    }

    [Fact]
    public void EachTableGetsTheFirstNameTheGlossaryDoesNotUse() {
        // Glossary parts no table points at, such as one left by a removed table, keep their names and text.
        byte[] source = CreateSource(tables: 2, WordEmptyText, placeholder: null,
            ("DefaultPlaceholder_-1854013440", "Click here to enter text."), ("OfficeIMO_TocPlaceholder_1", "Left by another table"));

        byte[] refreshed = Refresh(source);

        Assert.Equal(new[] { "OfficeIMO_TocPlaceholder_2", "OfficeIMO_TocPlaceholder_3" }, PlaceholderReferences(refreshed));
        Assert.Equal(new[] {
            ("DefaultPlaceholder_-1854013440", "Click here to enter text."),
            ("OfficeIMO_TocPlaceholder_1", "Left by another table"),
            ("OfficeIMO_TocPlaceholder_2", WordEmptyText),
            ("OfficeIMO_TocPlaceholder_3", WordEmptyText)
        }, GlossaryParts(refreshed));
        Assert.Equal(PackageEntries(refreshed), PackageEntries(Refresh(source)));
        Assert.Equal(GlossaryParts(refreshed), GlossaryParts(Refresh(refreshed)));
    }

    [Fact]
    public void ExistingPlaceholderKeepsItsNameAndText() {
        // The name an earlier version gave the placeholder.
        const string name = "OfficeIMO_TocPlaceholder_0f8fad5bd9cb469fa165708677289d0c";
        byte[] source = CreateSource(tables: 1, "Nothing to list yet", placeholder: name, (name, "Nothing to list yet"));

        byte[] refreshed = Refresh(source);

        Assert.Equal(new[] { name }, PlaceholderReferences(refreshed));
        Assert.Equal(new[] { (name, "Nothing to list yet") }, GlossaryParts(refreshed));
        using WordDocument reopened = WordDocument.Load(new MemoryStream(refreshed));
        Assert.Equal("Nothing to list yet", reopened.TableOfContents!.TextNoContent);
    }

    [Fact]
    public void EmptyTableTextSurvivesEntriesReplacingIt() {
        byte[] refreshed = Refresh(CreateSource(tables: 1, "Keine Eintr\u00e4ge gefunden."));

        using WordDocument reopened = WordDocument.Load(new MemoryStream(refreshed));
        WordTableOfContents contents = reopened.TableOfContents!;
        Assert.DoesNotContain("Keine", Assert.Single(reopened.InspectFields(), field => field.FieldType == WordFieldType.TOC).ResultText);
        Assert.Equal("Keine Eintr\u00e4ge gefunden.", contents.TextNoContent);
        Assert.Equal(new[] { ("OfficeIMO_TocPlaceholder_1", "Keine Eintr\u00e4ge gefunden.") }, GlossaryParts(refreshed));
        Assert.True(reopened.IsWordSchemaValid(), string.Join("; ", reopened.ValidateDocument()));
    }

    private static byte[] Refresh(byte[] bytes) {
        using WordDocument document = WordDocument.Load(new MemoryStream(bytes));
        document.UpdateFields(new WordFieldUpdateOptions { TablesOfContentsOnly = true });
        return document.ToBytes();
    }

    /// <summary>Writes tables of contents as Word does, each a field with the text for an empty table, then one heading.</summary>
    private static byte[] CreateSource(int tables, string emptyText, string? placeholder = null, params (string Name, string Text)[] glossary) {
        using var stream = new MemoryStream();
        using (WordprocessingDocument package = WordprocessingDocument.Create(stream, DocumentFormat.OpenXml.WordprocessingDocumentType.Document)) {
            MainDocumentPart main = package.AddMainDocumentPart();
            var body = new Body();
            for (int index = 0; index < tables; index++) {
                var properties = new SdtProperties();
                if (index == 0 && placeholder != null) properties.Append(new SdtPlaceholder(new DocPartReference { Val = placeholder }));
                properties.Append(new SdtContentDocPartObject(new DocPartGallery { Val = "Table of Contents" }, new DocPartUnique()));
                body.Append(new SdtBlock(properties, new SdtContentBlock(new Paragraph(
                    new SimpleField(new Run(new Text(emptyText))) { Instruction = " TOC \\o \"1-3\" \\h \\z \\u " }))));
            }
            body.Append(
                new Paragraph(new ParagraphProperties(new OutlineLevel { Val = 0 }), new Run(new Text("Heading"))),
                new SectionProperties(new PageSize { Width = 11906, Height = 16838 }));
            main.Document = new Document(body);

            if (glossary.Length > 0) {
                var parts = new DocParts();
                foreach ((string name, string text) in glossary) {
                    parts.Append(new DocPart(
                        new DocPartProperties(new DocPartName { Val = name }, new DocPartTypes(new DocPartType { Val = DocPartValues.SdtPlaceholder })),
                        new DocPartBody(new Paragraph(new Run(new Text(text))))));
                }
                main.AddNewPart<GlossaryDocumentPart>().GlossaryDocument = new GlossaryDocument(parts);
            }
        }
        return stream.ToArray();
    }

    /// <summary>Every part's name and content. The package itself also carries the time it was written.</summary>
    private static (string Name, string Content)[] PackageEntries(byte[] bytes) {
        using var archive = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
        return archive.Entries.Select(entry => {
            using Stream content = entry.Open();
            using var copy = new MemoryStream();
            content.CopyTo(copy);
            return (entry.FullName, Convert.ToBase64String(copy.ToArray()));
        }).ToArray();
    }

    private static string[] PlaceholderReferences(byte[] bytes) {
        using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        return package.MainDocumentPart!.Document!.Body!.Elements<SdtBlock>()
            .Select(table => table.SdtProperties!.GetFirstChild<SdtPlaceholder>()!.DocPartReference!.Val!.Value!).ToArray();
    }

    private static (string Name, string Text)[] GlossaryParts(byte[] bytes) {
        using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        GlossaryDocumentPart? glossary = package.MainDocumentPart!.GlossaryDocumentPart;
        if (glossary == null) return Array.Empty<(string, string)>();
        return glossary.GlossaryDocument!.DocParts!.Elements<DocPart>()
            .Select(part => (part.DocPartProperties!.DocPartName!.Val!.Value!, part.DocPartBody!.InnerText)).ToArray();
    }
}
