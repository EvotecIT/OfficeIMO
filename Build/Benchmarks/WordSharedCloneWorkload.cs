using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Xml.Linq;
using OfficeIMO.Word.Legacy;
using OfficeIMO.Word;

/// <summary>One public assessment over a package whose inert payload has several incoming relationships.</summary>
public sealed class WordSharedCloneWorkload {
    private const string SharedType = "urn:officeimo:benchmark:shared";
    private const string ParentType = "urn:officeimo:benchmark:parent";
    private static readonly XNamespace Relationships = "http://schemas.openxmlformats.org/package/2006/relationships";
    private readonly byte[] _input;
    private readonly byte[] _payload = new byte[65536];
    private readonly int _parents;
    private DocWriteAssessment _result;

    public WordSharedCloneWorkload(int parents) {
        _parents = parents;
        new Random(323).NextBytes(_payload);
        using (var input = new MemoryStream()) {
            using (var package = new ZipArchive(input, ZipArchiveMode.Create, leaveOpen: true)) {
                Write(package, "[Content_Types].xml", "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
                    + "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
                    + "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
                    + "<Default Extension=\"xml\" ContentType=\"application/xml\"/>"
                    + "<Default Extension=\"bin\" ContentType=\"application/octet-stream\"/>"
                    + "<Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>"
                    + "</Types>");
                Write(package, "_rels/.rels", Rels(
                    ("rId1", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument", "word/document.xml"),
                    ("shared", SharedType, "shared.bin")));
                Write(package, "word/document.xml", "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
                    + "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body><w:p><w:r>"
                    + "<w:t>Shared-graph assessment</w:t></w:r></w:p></w:body></w:document>");
                Write(package, "word/_rels/document.xml.rels", Rels(new[] { ("shared", SharedType, "../shared.bin") }
                    .Concat(Enumerable.Range(1, parents).Select(index => ("rIdParent" + index, ParentType, "parent" + index + ".xml"))).ToArray()));
                for (int index = 1; index <= parents; index++) {
                    Write(package, "word/parent" + index + ".xml", "<p/>");
                    Write(package, "word/_rels/parent" + index + ".xml.rels", Rels(("shared", SharedType, "../shared.bin")));
                }
                using (Stream shared = package.CreateEntry("shared.bin").Open()) shared.Write(_payload, 0, _payload.Length);
            }
            _input = input.ToArray();
        }
        ValidateInput();
    }

    public long AllocatedBytes { get; private set; }

    public void Assess() {
        long before = GC.GetAllocatedBytesForCurrentThread();
        try {
            using (var input = new MemoryStream(_input)) {
                using (WordDocument document = WordDocument.Load(input)) _result = document.AssessLegacyDocWrite();
            }
        } finally {
            AllocatedBytes = GC.GetAllocatedBytesForCurrentThread() - before;
        }
    }

    public void Validate() {
        if (_result == null || !_result.IsSupported || !(_result.EncodedByteCount > 0)) {
            throw new InvalidDataException("Shared-graph assessment did not encode the document: " + _result?.Message);
        }
    }

    private void ValidateInput() {
        using var package = new ZipArchive(new MemoryStream(_input), ZipArchiveMode.Read);
        if (Target(package, "_rels/.rels", "shared") != "shared.bin" || Target(package, "word/_rels/document.xml.rels", "shared") != "../shared.bin") {
            throw new InvalidDataException("The shared root/main relationship changed.");
        }
        string[] parents = ReadRels(package, "word/_rels/document.xml.rels")
            .Where(relationship => (string)relationship.Attribute("Type") == ParentType)
            .Select(relationship => (string)relationship.Attribute("Target")).ToArray();
        if (parents.Length != _parents || parents.Any(parent => Target(package, "word/_rels/" + parent + ".rels", "shared") != "../shared.bin")) {
            throw new InvalidDataException("The shared parent relationships changed.");
        }
        using (Stream content = package.GetEntry("shared.bin").Open()) {
            using (var copy = new MemoryStream()) {
                content.CopyTo(copy);
                if (!_payload.SequenceEqual(copy.ToArray())) throw new InvalidDataException("Shared bytes changed.");
            }
        }
    }

    private static string Rels(params (string Id, string Type, string Target)[] relationships) =>
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
        + new XElement(Relationships + "Relationships",
            relationships.Select(relationship => new XElement(Relationships + "Relationship",
                new XAttribute("Id", relationship.Id), new XAttribute("Type", relationship.Type),
                new XAttribute("Target", relationship.Target)))).ToString(SaveOptions.DisableFormatting);

    private static void Write(ZipArchive package, string name, string text) {
        using var writer = new StreamWriter(package.CreateEntry(name).Open(), new UTF8Encoding(false));
        writer.Write(text);
    }

    private static XElement[] ReadRels(ZipArchive package, string name) {
        using Stream stream = package.GetEntry(name)?.Open() ?? throw new InvalidDataException(name + " is missing.");
        return XDocument.Load(stream).Root.Elements(Relationships + "Relationship").ToArray();
    }

    private static string Target(ZipArchive package, string name, string id) =>
        (string)ReadRels(package, name).SingleOrDefault(relationship => (string)relationship.Attribute("Id") == id)?.Attribute("Target");
}
