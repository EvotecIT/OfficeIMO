using System.IO.Compression;
using System.Xml;

namespace OfficeIMO.Word.Benchmarks;

/// <summary>Matched, file-backed creation paths with independently streamed paragraph validation.</summary>
internal sealed class WordLargeDocxEvidenceWorkload : IDisposable {
    private const string WordNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly string[] Paragraphs = Enumerable.Range(0, 2048).Select(WordBenchmarkCorpus.ParagraphText).ToArray();
    private readonly string _directory;
    private readonly int _paragraphs;
    private readonly bool _streaming;

    internal WordLargeDocxEvidenceWorkload(int paragraphs, bool streaming) {
        _paragraphs = paragraphs;
        _streaming = streaming;
        _directory = Directory.CreateTempSubdirectory("OfficeIMO-Word-Write-").FullName;
    }

    internal WordOpenXmlEvidenceOperation Operation => new(
        () => Write(_paragraphs, "measured.docx"),
        path => Validate((string)path, _paragraphs),
        path => checked((int)new FileInfo((string)path).Length),
        0);

    internal void Warmup() => Validate(Write(256, "warmup.docx"), 256);

    private string Write(int paragraphs, string file) {
        string path = Path.Combine(_directory, file);
        if (_streaming) {
            using var writer = WordDocument.CreateWriter(path);
            for (int index = 0; index < paragraphs; index++) writer.WriteParagraph(ParagraphAt(index));
            writer.Complete();
        } else {
            using var document = WordDocument.Create();
            for (int index = 0; index < paragraphs; index++) document.AddParagraph(ParagraphAt(index));
            document.Save(path);
        }
        return path;
    }

    private static void Validate(string path, int expectedCount) {
        using ZipArchive package = ZipFile.OpenRead(path);
        using Stream source = package.GetEntry("word/document.xml")!.Open();
        using XmlReader xml = XmlReader.Create(source, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit });
        int count = 0;
        while (xml.Read()) {
            if (xml.NodeType != XmlNodeType.Element || xml.LocalName != "p" || xml.NamespaceURI != WordNamespace) continue;
            using XmlReader paragraph = xml.ReadSubtree();
            if (!paragraph.ReadToDescendant("t", WordNamespace) ||
                paragraph.ReadElementContentAsString() != ParagraphAt(count++))
                throw new InvalidDataException("A benchmark paragraph did not match its original text.");
        }
        if (count != expectedCount) throw new InvalidDataException($"Read {count} paragraphs, expected {expectedCount}.");
    }

    private static string ParagraphAt(int index) => Paragraphs[index % Paragraphs.Length];

    public void Dispose() => Directory.Delete(_directory, recursive: true);
}
