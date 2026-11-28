using System.IO.Compression;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void DocumentSettingsIgnoreExtensionAndAlternateContentChildren() {
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        XNamespace mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        XNamespace extension = "urn:officeimo:settings-extension-test";
        using var source = CreatePackageWithSettingsMarkup(settings => {
            settings.Element(w + "decimalSymbol")?.Remove();
            settings.Add(new XAttribute(XNamespace.Xmlns + "ex", extension.NamespaceName));
            settings.Add(
                new XElement(mc + "AlternateContent",
                    new XElement(mc + "Choice", new XAttribute("Requires", "ex"),
                        new XElement(w + "decimalSymbol", new XAttribute(w + "val", "!"))),
                    new XElement(mc + "Fallback")),
                new XElement(extension + "extLst",
                    new XElement(w + "decimalSymbol", new XAttribute(w + "val", "x"))));
            XElement compatibility = settings.Element(w + "compat")!;
            compatibility.AddBeforeSelf(new XElement(extension + "extLst"));
            compatibility.Element(w + "noColumnBalance")?.Remove();
            compatibility.Add(new XElement(extension + "extLst", new XElement(w + "noColumnBalance")));
        });
        using WordDocument document = WordDocument.Load(source);
        Assert.Null(document.Settings.DecimalSymbol);
        Assert.False(document.CompatibilitySettings.DoNotBalanceTextColumns);
        document.Settings.DecimalSymbol = ",";
        document.CompatibilitySettings.DoNotBalanceTextColumns = true;
        using var saved = new MemoryStream(document.ToBytes());
        Assert.Empty(document.OpenXmlSdkFallbacks);

        using var reopened = new ZipArchive(saved, ZipArchiveMode.Read);
        using Stream part = reopened.GetEntry("word/settings.xml")!.Open();
        XElement written = XElement.Load(part);
        Assert.Equal(",", (string?)written.Element(w + "decimalSymbol")?.Attribute(w + "val"));
        Assert.Equal("x", (string?)written.Elements(extension + "extLst").Last().Element(w + "decimalSymbol")?.Attribute(w + "val"));
        Assert.Equal("!", (string?)written.Element(mc + "AlternateContent")?.Element(mc + "Choice")?.Element(w + "decimalSymbol")?.Attribute(w + "val"));
        Assert.Equal(extension + "extLst", written.Elements().Last().Name);
        XElement compat = written.Element(w + "compat")!;
        Assert.Single(compat.ElementsAfterSelf(w + "decimalSymbol"));
        Assert.Equal("true", (string?)compat.Element(w + "noColumnBalance")?.Attribute(w + "val"));
        Assert.Equal(extension + "extLst", compat.Elements().Last().Name);
        Assert.NotNull(compat.Element(extension + "extLst")?.Element(w + "noColumnBalance"));
    }

    [Fact]
    public void CompatibilityModeIsInsertedBeforeLaterSettings() {
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        using var source = CreatePackageWithSettingsMarkup(settings => {
            settings.Element(w + "compat")!.Remove();
            settings.Element(w + "themeFontLang")!.AddBeforeSelf(new XElement(w + "uiCompat97To2003"));
        });
        using WordDocument document = WordDocument.Load(source);
        document.CompatibilitySettings.CompatibilityMode = WordCompatibilityMode.Word2010;
        using var saved = new MemoryStream(document.ToBytes());
        using var package = new ZipArchive(saved, ZipArchiveMode.Read);
        using Stream part = package.GetEntry("word/settings.xml")!.Open();
        XElement written = XElement.Load(part);
        Assert.Single(written.Element(w + "compat")!.ElementsAfterSelf(w + "uiCompat97To2003"));
    }

    [Fact]
    public void ReadOnlyDocumentWithoutSettingsReturnsCompatibilityModeAndRejectsPassword() {
        string path = Path.Combine(_directoryDocuments, "BasicDocument.docx");
        using WordDocument document = WordDocument.Load(path, new WordLoadOptions { AccessMode = DocumentAccessMode.ReadOnly });

        Assert.Equal(WordCompatibilityMode.None, document.CompatibilitySettings.CompatibilityMode);
        Assert.Throws<IOException>(() => { document.Settings.ProtectionPassword = "password"; });
        Assert.Empty(document.OpenXmlSdkFallbacks);
    }

    [Theory]
    [InlineData("true", true)]
    [InlineData("on", true)]
    [InlineData("1", true)]
    [InlineData("false", false)]
    [InlineData("off", false)]
    [InlineData("0", false)]
    public void WriteProtectionRecommendationReadsOnOffValues(string token, bool expected) {
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        using var source = CreatePackageWithSettingsMarkup(settings => {
            settings.Element(w + "writeProtection")?.Remove();
            settings.AddFirst(new XElement(w + "writeProtection", new XAttribute(w + "recommended", token)));
        });
        using WordDocument document = WordDocument.Load(source);
        Assert.Equal(expected, document.Settings.ReadOnlyRecommended);
    }

    [Fact]
    public void DocumentVariablesPreserveUnrecognizedSettingsMarkup() {
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        XNamespace extension = "urn:officeimo:variable-extension-test";
        using var source = CreatePackageWithSettingsMarkup(settings => {
            settings.Element(w + "docVars")?.Remove();
            settings.Add(new XElement(extension + "extLst",
                new XElement(w + "docVars",
                    new XElement(w + "docVar", new XAttribute(w + "name", "Owner"), new XAttribute(w + "val", "Extension")))));
        });

        using WordDocument document = WordDocument.Load(source);
        Assert.Null(document.GetDocumentVariable("Owner"));
        document.SetDocumentVariable("Owner", "Document");
        using var saved = new MemoryStream(document.ToBytes());
        Assert.Empty(document.OpenXmlSdkFallbacks);

        using var archive = new ZipArchive(saved, ZipArchiveMode.Read);
        using Stream part = archive.GetEntry("word/settings.xml")!.Open();
        XElement settings = XElement.Load(part);
        Assert.Equal("Document", (string?)settings.Element(w + "docVars")?.Element(w + "docVar")?.Attribute(w + "val"));
        Assert.Equal(extension + "extLst", settings.Elements().Last().Name);
        Assert.Equal("Extension", (string?)settings.Element(extension + "extLst")?.Descendants(w + "docVar").Single().Attribute(w + "val"));
    }

    [Fact]
    public void RemovingTheLastDocumentVariablePreservesItsExtensionChildren() {
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        XNamespace extension = "urn:officeimo:variables";
        using var source = CreatePackageWithSettingsMarkup(settings => {
            settings.Element(w + "docVars")?.Remove();
            settings.Add(new XElement(w + "docVars",
                new XElement(w + "docVar", new XAttribute(w + "name", "Remove"), new XAttribute(w + "val", "Visible")),
                new XElement(extension + "extLst", new XElement(w + "docVar",
                    new XAttribute(w + "name", "Remove"), new XAttribute(w + "val", "Opaque")))));
        });

        using WordDocument document = WordDocument.Load(source);
        Assert.True(document.DocumentVariables.Remove("Remove"));
        using var archive = new ZipArchive(new MemoryStream(document.ToBytes()), ZipArchiveMode.Read);
        using Stream part = archive.GetEntry("word/settings.xml")!.Open();
        XElement variables = XElement.Load(part).Element(w + "docVars")!;
        Assert.Null(variables.Element(w + "docVar"));
        Assert.Equal("Opaque", (string?)variables.Element(extension + "extLst")?.Element(w + "docVar")?.Attribute(w + "val"));
    }

    [Fact]
    public void TrackingSettingsCanEnableExplicitlyDisabledFlags() {
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        using var source = CreatePackageWithSettingsMarkup(settings => {
            foreach (string name in new[] { "trackRevisions", "doNotTrackFormatting", "doNotTrackMoves" }) {
                settings.Element(w + name)?.Remove();
                settings.Add(new XElement(w + name, new XAttribute(w + "val", "false")));
            }
        });

        using WordDocument document = WordDocument.Load(source);
        Assert.False(document.Settings.TrackRevisions);
        Assert.True(document.Settings.TrackFormatting);
        Assert.True(document.Settings.TrackMoves);
        document.Settings.TrackRevisions = true;
        document.Settings.TrackFormatting = false;
        document.Settings.TrackMoves = false;

        using WordDocument reopened = WordDocument.Load(new MemoryStream(document.ToBytes()));
        Assert.True(reopened.Settings.TrackRevisions);
        Assert.False(reopened.Settings.TrackFormatting);
        Assert.False(reopened.Settings.TrackMoves);
    }

    private static MemoryStream CreatePackageWithSettingsMarkup(Action<XElement> edit) {
        using WordDocument document = WordDocument.Create();
        var source = new MemoryStream();
        document.Save(source);
        using (var archive = new ZipArchive(source, ZipArchiveMode.Update, leaveOpen: true)) {
            ZipArchiveEntry entry = archive.GetEntry("word/settings.xml")!;
            XElement settings;
            using (Stream input = entry.Open()) settings = XElement.Load(input);
            entry.Delete();
            edit(settings);
            using Stream output = archive.CreateEntry("word/settings.xml").Open();
            settings.Save(output);
        }
        source.Position = 0;
        return source;
    }

    [Theory]
    [InlineData(".")]
    [InlineData(",")]
    public void Decimal_symbol_survives_save_load_and_can_be_cleared_without_invalid_values(string value) {
        using var document = WordDocument.Create();
        document.AddParagraph("One\t123.45").AddTabStop(OfficeLength.Points(36), WordTabAlignment.Decimal);
        document.Settings.DecimalSymbol = value;
        foreach (string invalid in new[] { "", "..", "\t", "\uD800" })
            Assert.Throws<ArgumentException>(() => document.Settings.DecimalSymbol = invalid);
        Assert.Equal(value, document.Settings.DecimalSymbol);
        using var output = new MemoryStream(); document.Save(output); output.Position = 0;
        using (var xml = WordprocessingDocument.Open(output, false)) Assert.Empty(new OpenXmlValidator().Validate(xml));
        output.Position = 0;
        using var reopened = WordDocument.Load(output);
        Assert.Equal(value, reopened.Settings.DecimalSymbol);
        reopened.Settings.DecimalSymbol = null;
        using var cleared = new MemoryStream(); reopened.Save(cleared); cleared.Position = 0;
        using var without = WordDocument.Load(cleared);
        Assert.Null(without.Settings.DecimalSymbol);
    }
}
