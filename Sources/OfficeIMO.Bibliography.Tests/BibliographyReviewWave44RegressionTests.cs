using System.Xml.Linq;

namespace OfficeIMO.Bibliography.Tests;

public sealed class BibliographyReviewWave44RegressionTests {
    [Theory]
    [InlineData("Record", false)]
    [InlineData("RECORD", true)]
    public void Accepted_EndNote_record_names_survive_strict_canonical_edits(string recordName, bool withAttributes) {
        string attributes = withAttributes ? " custom=\"value\"" : string.Empty;
        string source = "<xml><records><" + recordName + attributes + "><rec-number>1</rec-number><ref-type name=\"Book\">6</ref-type><titles><title>Before</title></titles></" + recordName + "></records></xml>";
        BibliographyDocument document = BibliographyDocument.Parse(source, new BibliographyLoadOptions { Format = BibliographyFormat.EndNoteXml });
        document.Items[0].Title = "After";

        BibliographyWriteResult written = document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail });
        BibliographyDocument reopened = BibliographyDocument.Parse(written.Content, new BibliographyLoadOptions { Format = BibliographyFormat.EndNoteXml });

        XElement record = Assert.Single(XDocument.Parse(written.Content).Root!.Element("records")!.Elements());
        Assert.Equal(recordName, record.Name.LocalName);
        Assert.Equal("After", Assert.Single(reopened.Items).Title);
        BibliographyNativeField carrier = Assert.Single(reopened.Items[0].NativeFields, field => field.Name == "@record-attributes");
        Assert.StartsWith("<" + recordName, carrier.Value, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void Additional_EndNote_URLs_keep_their_position_among_native_fields(bool interleavedFields) {
        string source = interleavedFields
            ? "<xml><records><record><rec-number>1</rec-number><ref-type name=\"Book\">6</ref-type><custom>first</custom><urls><related-urls><url>primary</url><url>extra</url></related-urls></urls><other>last</other></record></records></xml>"
            : "<xml><records><record><rec-number>1</rec-number><ref-type name=\"Book\">6</ref-type><titles><title>Original</title></titles><urls><related-urls><url>https://one.example</url><url>https://two.example</url></related-urls></urls></record></records></xml>";
        BibliographyDocument document = BibliographyDocument.Parse(source, new BibliographyLoadOptions { Format = BibliographyFormat.EndNoteXml });
        BibliographyItem item = Assert.Single(document.Items);
        string[] expectedOrder = interleavedFields
            ? new[] { "custom=first", "url=extra", "other=last" }
            : new[] { "url=https://two.example" };
        Assert.Equal(expectedOrder, item.NativeFields.Select(field => field.Name + "=" + field.Value));
        item.Title = "Edited";

        BibliographyWriteResult written = document.Write(new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail });
        BibliographyItem reopened = Assert.Single(BibliographyDocument.Parse(written.Content, new BibliographyLoadOptions { Format = BibliographyFormat.EndNoteXml }).Items);

        Assert.Equal(expectedOrder, reopened.NativeFields.Select(field => field.Name + "=" + field.Value));
        Assert.Equal(interleavedFields ? "primary" : "https://one.example", reopened.Url);
        Assert.Equal(interleavedFields ? "extra" : "https://two.example", Assert.Single(reopened.NativeFields, field => field.Name == "url").Value);
    }
}
