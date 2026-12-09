using System.Xml;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Load settings that apply to parts a document reads after it has loaded, and Strict translation limits.</summary>
public sealed partial class WordOwnedLoadPaths {
    private const string AlternateRun = "<w:r><mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\"><mc:Choice Requires=\"w14\"><w:t>choice</w:t></mc:Choice><mc:Fallback><w:t>fallback</w:t></mc:Fallback></mc:AlternateContent></w:r>";

    [Fact]
    public void MarkupCompatibilityProcessingReachesPartsReadAfterLoad() {
        byte[] source = PackageEntries.RewriteAll(CreateWithFootNote(), (name, xml) => name != "word/footnotes.xml" ? null : xml
            .Replace("Note text</w:t></w:r>", "Note text</w:t></w:r>" + AlternateRun));
        Assert.Contains("mc:AlternateContent", PackageEntries.ReadText(source, "word/footnotes.xml"));
        var options = new WordLoadOptions {
            PackageOptions = new OfficeOpenXmlPackageOptions {
                MarkupCompatibilityMode = OfficeOpenXmlMarkupCompatibilityMode.ProcessLoadedPartsOnly,
                MarkupCompatibilityTargetVersion = OfficeOpenXmlFileFormatVersion.Office2013
            }
        };

        byte[] saved;
        using (WordDocument document = LoadOwned(source, options)) {
            // Office 2013 does not read the Office 2010 namespace, so the footnote reads its fallback.
            Assert.Equal("Note textfallback", NoteText(document));
            saved = document.ToBytes();
        }

        string footnotes = PackageEntries.ReadText(saved, "word/footnotes.xml");
        Assert.DoesNotContain("AlternateContent", footnotes);
        Assert.Contains("<w:t>fallback</w:t>", footnotes);
    }

    [Fact]
    public void MarkupCompatibilityProcessingRejectsKeptMarkupThatMustBeUnderstood() {
        var options = new WordLoadOptions {
            PackageOptions = new OfficeOpenXmlPackageOptions {
                MarkupCompatibilityMode = OfficeOpenXmlMarkupCompatibilityMode.ProcessAllParts,
                MarkupCompatibilityTargetVersion = OfficeOpenXmlFileFormatVersion.Office2010
            }
        };
        const string Vendor = "xmlns:v1=\"urn:example:vendor\"";
        byte[] required = PackageEntries.RewriteAll(Create("Plain"), (name, xml) => name != "word/document.xml" ? null : xml
            .Replace("<w:body>", "<w:body><w:p " + Vendor + " mc:MustUnderstand=\"v1\"><w:r><w:t>Required</w:t></w:r></w:p>"));
        Assert.Throws<XmlException>(() => WordDocument.Load(new MemoryStream(required), options));

        // A requirement in a branch that is not selected requires nothing.
        byte[] discarded = PackageEntries.RewriteAll(Create("Plain"), (name, xml) => name != "word/document.xml" ? null : xml
            .Replace("<w:body>", "<w:body><w:p><w:r><mc:AlternateContent><mc:Choice Requires=\"w15\" " + Vendor + " mc:MustUnderstand=\"v1\"><w:t>choice</w:t></mc:Choice><mc:Fallback><w:t>fallback</w:t></mc:Fallback></mc:AlternateContent></w:r></w:p>"));
        using WordDocument document = LoadOwned(discarded, options);
        Assert.Equal("fallback", document.Paragraphs[0].Text);
    }

    [Fact]
    public void ChoicesThatRequireOnlyStandardNamespacesAreRead() {
        byte[] source = PackageEntries.RewriteAll(Create("Plain"), (name, xml) => name != "word/document.xml" ? null : xml
            .Replace("<w:body>", "<w:body><w:p><w:r><mc:AlternateContent><mc:Choice Requires=\"w\"><w:t>choice</w:t></mc:Choice><mc:Fallback><w:t>fallback</w:t></mc:Fallback></mc:AlternateContent></w:r></w:p>"));

        using WordDocument document = LoadOwned(source);

        Assert.Equal("choice", document.Paragraphs[0].Text);
    }

    [Fact]
    public void NotePartsOverTheCharacterLimitAreRejectedWhenRead() {
        var limited = new WordLoadOptions { PackageOptions = new OfficeOpenXmlPackageOptions { MaxCharactersInPart = 100_000 } };
        string padding = "<!--" + new string('p', 120_000) + "-->";
        byte[] source = CreateWithFootNote();
        using (WordDocument withinLimit = LoadOwned(source, limited)) {
            Assert.Equal("Note text", NoteText(withinLimit));
        }

        byte[] oversized = PackageEntries.RewriteAll(source, (name, xml) => name != "word/footnotes.xml" ? null
            : xml.Insert(xml.IndexOf("<w:footnotes", StringComparison.Ordinal), padding));
        using WordDocument document = LoadOwned(oversized, limited);
        Assert.Throws<XmlException>(() => NoteText(document));
    }

    [Fact]
    public void StrictTranslationKeepsAttributeValuesThatAreData() {
        const string StrictWordprocessing = "http://purl.oclc.org/ooxml/wordprocessingml/main";
        const string Item = "<?xml version=\"1.0\" encoding=\"UTF-8\"?><record xmlns=\"urn:example:records\" schema=\"" + StrictWordprocessing + "\"/>";
        byte[] strict = PackageEntries.RewriteAll(Create("Strict"), (name, xml) => name switch {
            "word/document.xml" => xml.Replace(TransitionalWordprocessing, StrictWordprocessing),
            _ => null
        });
        strict = AddParts(strict, new() { ["customXml/item1.xml"] = Item },
            contentTypes: "<Override PartName=\"/customXml/item1.xml\" ContentType=\"application/xml\"/>");

        byte[] saved;
        using (WordDocument document = LoadOwned(strict)) {
            Assert.Equal("Strict", document.Paragraphs[0].Text);
            saved = document.ToBytes();
        }

        Assert.DoesNotContain("purl.oclc.org", PackageEntries.ReadText(saved, "word/document.xml"));
        Assert.Contains("schema=\"" + StrictWordprocessing + "\"", PackageEntries.ReadText(saved, "customXml/item1.xml"));
    }

    private static byte[] CreateWithFootNote() {
        using var stream = new MemoryStream();
        using (WordDocument document = WordDocument.Create(stream)) {
            document.AddParagraph("Plain").AddFootNote("Note text");
            document.Save();
        }
        return stream.ToArray();
    }

    private static string NoteText(WordDocument document) =>
        string.Concat(document.FootNotes.Single().Paragraphs!.Select(paragraph => paragraph.Text));
}
