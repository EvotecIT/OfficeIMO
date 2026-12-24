using System.IO.Compression;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Minimized damaged .doc files: each must load or be rejected as invalid data, never fail another way.</summary>
public class WordLegacyDocMalformedInputTests {
    private static MemoryStream Fixture(string name) {
        using FileStream file = File.OpenRead(Path.Combine(AppContext.BaseDirectory, "Documents", "Fuzzing", name));
        using var gzip = new GZipStream(file, CompressionMode.Decompress);
        var buffer = new MemoryStream();
        gzip.CopyTo(buffer);
        buffer.Position = 0;
        return buffer;
    }

    [Fact]
    public void LegacyDoc_CharacterFormattingPastTheStreamIsRejectedAsInvalidData() {
        OfficeInvalidFileException error = Assert.Throws<OfficeInvalidFileException>(() => WordDocument.Load(Fixture("doc-character-formatting-overflow.doc.gz")));
        Assert.Equal(OfficeLimitOwners.Word, error.Owner);
    }

    [Fact]
    public void LegacyDoc_FibShorterThanItsDeclaredFieldsStillLoads() {
        using WordDocument document = WordDocument.Load(Fixture("doc-short-fib.doc.gz"));

        using WordDocument reloaded = WordDocument.Load(new MemoryStream(document.ToBytes()));
        Assert.Equal(document.Paragraphs.Count, reloaded.Paragraphs.Count);
    }

    [Fact]
    public void LegacyDoc_ControlCharactersInPropertiesBecomeReplacementCharacters() {
        using WordDocument document = WordDocument.Load(Fixture("doc-property-control-characters.doc.gz"));

        using WordDocument reloaded = WordDocument.Load(new MemoryStream(document.ToBytes()));
        OfficeDocumentProperties properties = reloaded.Properties;
        string?[] values = [properties.Author, properties.Title, properties.Description, properties.Category,
            properties.Keywords, properties.Subject, properties.LastModifiedBy];
        Assert.Contains(values, value => value?.Contains('\uFFFD') == true);
    }

    [Fact]
    public void LegacyDoc_FieldsNestedPastTheLimitAreRefused() {
        // Thousands of fields open inside each other's results; following them all overflowed the stack.
        OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() => WordDocument.Load(Fixture("doc-nested-fields.doc.gz")));
        Assert.Equal(OfficeLimitOwners.Word, error.Owner);
    }

    [Fact]
    public void LegacyDoc_ControlCharactersInStyleNamesStillLoad() {
        using WordDocument document = WordDocument.Load(Fixture("doc-style-names-control-characters.doc.gz"));

        Assert.NotEmpty(document.Paragraphs);
    }

    [Fact]
    public void LegacyDoc_ControlCharactersInFontNamesBecomeReplacementCharacters() {
        using WordDocument document = WordDocument.Load(Fixture("doc-font-name-control-characters.doc.gz"));

        using var package = new ZipArchive(new MemoryStream(document.ToBytes()), ZipArchiveMode.Read);
        Assert.Contains(package.Entries.Where(entry => entry.FullName.EndsWith(".xml", StringComparison.Ordinal)), entry => {
            using var reader = new StreamReader(entry.Open());
            return reader.ReadToEnd().Contains('\uFFFD');
        });
    }
}
