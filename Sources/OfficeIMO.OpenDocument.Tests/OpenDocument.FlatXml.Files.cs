using System.Text;
using System.Text.RegularExpressions;
using Xunit;

namespace OfficeIMO.OpenDocument.Tests;

public class OpenDocumentFlatXmlFileTests {
    [Theory]
    [InlineData(".fodt", OdfDocumentKind.Text)]
    [InlineData(".fods", OdfDocumentKind.Spreadsheet)]
    [InlineData(".fodp", OdfDocumentKind.Presentation)]
    [InlineData(".fodg", OdfDocumentKind.Graphics)]
    public void FlatExtensionsSaveAndLoadFlatXmlWhilePackageExtensionsStayZip(string extension, OdfDocumentKind kind) {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-flat-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string flatPath = Path.Combine(directory, "document" + extension);
            OdfDocument created = kind switch {
                OdfDocumentKind.Spreadsheet => OdsDocument.Create(flatPath),
                OdfDocumentKind.Presentation => OdpDocument.Create(flatPath),
                OdfDocumentKind.Graphics => OdgDocument.Create(flatPath),
                _ => OdtDocument.Create(flatPath)
            };
            created.Properties.Title = "Flat file";
            created.Save();
            Assert.Equal((byte)'<', File.ReadAllBytes(flatPath)[0]);

            OdfDocument loaded = OdfDocument.Load(flatPath);
            Assert.Equal(kind, loaded.Kind);
            Assert.Equal("Flat file", loaded.Properties.Title);

            string packagePath = Path.Combine(directory, "document.od" + extension.Substring(4));
            loaded.SaveCopy(packagePath);
            Assert.Equal(new[] { (byte)'P', (byte)'K' }, File.ReadAllBytes(packagePath).Take(2).ToArray());
            loaded.Save();
            Assert.Equal((byte)'<', File.ReadAllBytes(flatPath)[0]);
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public void StreamsAndBytesFollowTheFormatOptionAndLoadsTellTheFormsApart() {
        OdtDocument document = OdtDocument.Create();
        document.AddParagraph("Either form");
        byte[] flat = document.ToBytes(new OdfSaveOptions { Format = OdfFileFormat.FlatXml });
        byte[] package = document.ToBytes();

        Assert.Equal((byte)'<', flat[0]);
        Assert.Equal((byte)'P', package[0]);
        Assert.Equal("Either form", OdtDocument.Load(new MemoryStream(flat)).Paragraphs.Single().Text);
        Assert.Equal("Either form", OdtDocument.Load(new MemoryStream(package)).Paragraphs.Single().Text);
        string flatText = Regex.Replace(new StreamReader(new MemoryStream(flat)).ReadToEnd(), "encoding=\"utf-8\"", "encoding=\"utf-16\"", RegexOptions.IgnoreCase);
        byte[] utf16 = Encoding.Unicode.GetPreamble().Concat(Encoding.Unicode.GetBytes(flatText)).ToArray();
        Assert.Equal("Either form", OdtDocument.Load(new MemoryStream(utf16)).Paragraphs.Single().Text);
        Assert.Throws<OperationCanceledException>(() => OdfDocument.Load(new MemoryStream(flat), cancellationToken: new CancellationToken(true)));
        Assert.Throws<NotSupportedException>(() => document.ToBytes(new OdfSaveOptions {
            Format = OdfFileFormat.FlatXml, Encryption = new OdfEncryptionOptions { Password = "secret" }
        }));
    }
}
