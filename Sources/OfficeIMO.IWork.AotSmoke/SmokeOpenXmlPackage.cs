using System.IO.Compression;
using System.Xml.Linq;

/// <summary>Inspects XML parts in documents emitted by the iWork conversion smoke checks.</summary>
internal sealed class SmokeOpenXmlPackage : IDisposable {
    internal static readonly XNamespace Word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private readonly ZipArchive _package;
    private XElement? _numbering;

    internal SmokeOpenXmlPackage(MemoryStream bytes) {
        _package = new ZipArchive(new MemoryStream(bytes.ToArray()), ZipArchiveMode.Read);
    }

    internal XElement Body => ReadRoot("word/document.xml").Element(Word + "body")!;

    internal XElement NumberingLevel(int numberId, int level) {
        var numbering = _numbering ??= ReadNumbering();
        var instance = numbering.Elements(Word + "num").Single(item => (int?)item.Attribute(Word + "numId") == numberId);
        int abstractId = (int)instance.Element(Word + "abstractNumId")!.Attribute(Word + "val")!;
        return numbering.Elements(Word + "abstractNum")
            .Single(item => (int?)item.Attribute(Word + "abstractNumId") == abstractId)
            .Elements(Word + "lvl").Single(item => (int?)item.Attribute(Word + "ilvl") == level);
    }

    internal static string Text(XElement element) =>
        string.Concat(element.Descendants(Word + "t").Select(text => text.Value));

    private XElement ReadNumbering() {
        XNamespace relationships = "http://schemas.openxmlformats.org/package/2006/relationships";
        const string numberingType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering";
        XElement relationship = ReadRoot("word/_rels/document.xml.rels").Elements(relationships + "Relationship")
            .Single(item => (string?)item.Attribute("Type") == numberingType);
        var source = new Uri("https://package.invalid/word/document.xml");
        var target = new Uri(source, (string)relationship.Attribute("Target")!);
        if ((string?)relationship.Attribute("TargetMode") == "External" || target.Host != source.Host)
            throw new InvalidDataException("DOCX numbering relationship must target an internal part.");
        return ReadRoot(Uri.UnescapeDataString(target.AbsolutePath.TrimStart('/')));
    }

    private XElement ReadRoot(string partName) {
        using var part = (_package.GetEntry(partName) ?? throw new InvalidDataException($"Missing DOCX part: {partName}.")).Open();
        return XDocument.Load(part).Root!;
    }

    public void Dispose() => _package.Dispose();
}
