using System.IO.Compression;
using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Word;

public sealed partial class WordDocumentWriter {
    private const string WordContentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.";
    private const string OfficeRelationship = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix;
    private readonly Dictionary<string, DeclaredStyle> _styles = new(StringComparer.Ordinal);
    private readonly List<DeclaredList> _lists = new();
    private readonly List<RunningStory> _stories = new();

    private sealed record DeclaredStyle(string Id, string Name, bool Paragraph, string? BasedOn, WordWriterRunOptions? Format);
    private sealed record DeclaredList(bool Ordered, int Start);
    private sealed record RunningStory(string Part, string Id, bool Header, string Text);

    /// <summary>Declares a paragraph style for subsequent streamed paragraphs.</summary>
    public void DefineParagraphStyle(string id, string name, WordWriterRunOptions? formatting = null,
        string? basedOn = "Normal", CancellationToken cancellationToken = default) =>
        DefineStyle(id, name, true, formatting, basedOn, cancellationToken);

    /// <summary>Declares a character style for subsequent streamed runs.</summary>
    public void DefineCharacterStyle(string id, string name, WordWriterRunOptions? formatting = null,
        string? basedOn = null, CancellationToken cancellationToken = default) =>
        DefineStyle(id, name, false, formatting, basedOn, cancellationToken);

    /// <summary>Declares an independent single-level list and returns its numbering identifier.</summary>
    public int DefineList(bool numbered, int start = 1, CancellationToken cancellationToken = default) {
        if (start <= 0) throw new ArgumentOutOfRangeException(nameof(start));
        EnterWrite(cancellationToken);
        try {
            ReserveResource();
            _lists.Add(new DeclaredList(numbered, start));
            return _lists.Count;
        } finally {
            ExitWrite();
        }
    }

    private void DefineStyle(string id, string name, bool paragraph, WordWriterRunOptions? formatting,
        string? basedOn, CancellationToken token) {
        ArgumentException.ThrowIfNullOrWhiteSpace(id);
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        if (id.Length > 253 || id == "Normal" || id.Any(char.IsWhiteSpace))
            throw new ArgumentException("Supply an unused Word style identifier without whitespace.", nameof(id));
        if (formatting?.StyleId != null)
            throw new ArgumentException("Use basedOn to inherit style formatting.", nameof(formatting));
        EnterWrite(token);
        try {
            ReserveResource();
            if (basedOn != null) RequireStyle(basedOn, paragraph);
            if (_styles.ContainsKey(id)) throw new ArgumentException("This style identifier is already declared.", nameof(id));
            WordWriterRunOptions? format = formatting == null ? null : new WordWriterRunOptions {
                Bold = formatting.Bold,
                Italic = formatting.Italic,
                Underline = formatting.Underline,
                FontFamily = formatting.FontFamily,
                FontSize = formatting.FontSize,
                Color = formatting.Color
            };
            _styles.Add(id, new DeclaredStyle(id, name, paragraph, basedOn, format));
        } finally {
            ExitWrite();
        }
    }

    private void RequireStyle(string id, bool paragraph) {
        if (paragraph && id == "Normal") return;
        if (!_styles.TryGetValue(id, out var style) || style.Paragraph != paragraph)
            throw new ArgumentException("Declare a style of the expected kind before using it.", nameof(id));
    }

    private void WriteResourceParts(CancellationToken token) {
        var archive = _archive!;
        var overrides = new List<(string, string)> { (MainPart, WordContentType + "document.main+xml") };
        var relationships = new List<OfficeOpcRelationship>();
        archive.WriteRelationships("_rels/.rels",
            new[] { new OfficeOpcRelationship(null, "rId1", OfficeOpcRelationshipTypes.OfficeDocument, MainPart, false) }, _compression);
        WriteStyles(archive, token);
        AddResource("styles.xml", "rIdStyles", "styles", WordContentType + "styles+xml");
        if (_lists.Count != 0) {
            WriteNumbering(archive, token);
            AddResource("numbering.xml", "rIdNumbering", "numbering", WordContentType + "numbering+xml");
        }

        foreach (RunningStory story in _stories) {
            token.ThrowIfCancellationRequested();
            using (XmlWriter xml = archive.OpenXml("word/" + story.Part, _compression)) {
                Start(xml, story.Header ? "hdr" : "ftr");
                WriteParagraphCore(xml, story.Text, null);
                xml.WriteEndElement();
            }
            string kind = story.Header ? "header" : "footer";
            AddResource(story.Part, story.Id, kind, WordContentType + kind + "+xml");
        }

        byte[]? imageBuffer = null;
        foreach (var image in _images.Values) {
            token.ThrowIfCancellationRequested();
            if (!image.Used) continue;
            WriteImageResource(archive, image, imageBuffer ??= new byte[65536], token);
            AddResource(image.Part, image.RelationshipId, "image", image.ContentType);
        }

        archive.WriteRelationships("word/_rels/document.xml.rels", relationships, _compression);
        archive.WriteContentTypes(overrides, _compression);

        void AddResource(string part, string id, string kind, string contentType) {
            overrides.Add(("word/" + part, contentType));
            relationships.Add(new OfficeOpcRelationship(null, id, OfficeRelationship + kind, part, false));
        }
    }

    private void WriteStyles(OfficeOpcStreamingArchive archive, CancellationToken token) {
        using XmlWriter xml = archive.OpenXml("word/styles.xml", _compression);
        Start(xml, "styles");
        Start(xml, "style");
        Attribute(xml, "type", "paragraph");
        Attribute(xml, "default", "1");
        Attribute(xml, "styleId", "Normal");
        Val(xml, "name", "Normal");
        xml.WriteEndElement();

        foreach (DeclaredStyle style in _styles.Values) {
            token.ThrowIfCancellationRequested();
            Start(xml, "style");
            Attribute(xml, "type", style.Paragraph ? "paragraph" : "character");
            Attribute(xml, "styleId", style.Id);
            Val(xml, "name", style.Name);
            if (style.BasedOn != null) Val(xml, "basedOn", style.BasedOn);
            if (style.Format != null) WriteRunProperties(xml, style.Format);
            xml.WriteEndElement();
        }
        xml.WriteEndElement();
    }

    private void WriteNumbering(OfficeOpcStreamingArchive archive, CancellationToken token) {
        using XmlWriter xml = archive.OpenXml("word/numbering.xml", _compression);
        Start(xml, "numbering");
        for (int id = 1; id <= _lists.Count; id++) {
            token.ThrowIfCancellationRequested();
            DeclaredList list = _lists[id - 1];
            Start(xml, "abstractNum");
            Attribute(xml, "abstractNumId", Number(id));
            Val(xml, "multiLevelType", "singleLevel");
            Start(xml, "lvl");
            Attribute(xml, "ilvl", "0");
            Val(xml, "start", Number(list.Start));
            Val(xml, "numFmt", list.Ordered ? "decimal" : "bullet");
            Val(xml, "lvlText", list.Ordered ? "%1." : "\u2022");
            Val(xml, "lvlJc", "left");
            Start(xml, "pPr");
            Start(xml, "ind");
            Attribute(xml, "left", "720");
            Attribute(xml, "hanging", "360");
            xml.WriteEndElement();
            xml.WriteEndElement();
            xml.WriteEndElement();
            xml.WriteEndElement();
        }
        for (int id = 1; id <= _lists.Count; id++) {
            token.ThrowIfCancellationRequested();
            Start(xml, "num");
            Attribute(xml, "numId", Number(id));
            Val(xml, "abstractNumId", Number(id));
            xml.WriteEndElement();
        }
        xml.WriteEndElement();
    }

    private void WriteStoryReference(XmlWriter xml, string? text, bool header) {
        if (text == null) return;
        ReserveResource();
        string ordinal = Number(_stories.Count + 1);
        string kind = header ? "header" : "footer";
        var story = new RunningStory(kind + ordinal + ".xml", "rIdStory" + ordinal, header, text);
        _stories.Add(story);

        Start(xml, kind + "Reference");
        Attribute(xml, "type", "default");
        xml.WriteAttributeString("r", "id", R, story.Id);
        xml.WriteEndElement();
    }
}
