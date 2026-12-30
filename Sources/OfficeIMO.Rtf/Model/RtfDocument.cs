using OfficeIMO.Core.Internal;
using OfficeIMO.Rtf.Syntax;
using OfficeIMO.Rtf.Diagnostics;
using OfficeIMO.Rtf.Writing;

namespace OfficeIMO.Rtf;

/// <summary>
/// Semantic Rich Text Format document model.
/// </summary>
public sealed partial class RtfDocument {
    private List<RtfParagraph> _paragraphs = new List<RtfParagraph>();
    private List<IRtfBlock> _blocks = new List<IRtfBlock>();
    private List<RtfFont> _fonts = new List<RtfFont>();
    private List<RtfColor> _colors = new List<RtfColor>();
    private List<RtfStyle> _styles = new List<RtfStyle>();
    private List<RtfListDefinition> _listDefinitions = new List<RtfListDefinition>();
    private List<RtfListOverride> _listOverrides = new List<RtfListOverride>();
    private List<RtfHeaderFooter> _headerFooters = new List<RtfHeaderFooter>();
    private List<RtfNote> _notes = new List<RtfNote>();
    private List<RtfSection> _sections = new List<RtfSection>();
    private List<RtfUserProperty> _userProperties = new List<RtfUserProperty>();
    private List<RtfDocumentVariable> _documentVariables = new List<RtfDocumentVariable>();
    private List<RtfRevisionAuthor> _revisionAuthors = new List<RtfRevisionAuthor>();
    private List<int> _revisionSaveIds = new List<int>();
    private List<RtfFileReference> _fileReferences = new List<RtfFileReference>();
    private List<RtfXmlNamespace> _xmlNamespaces = new List<RtfXmlNamespace>();

    private RtfDocument() {
    }

    /// <summary>Paragraphs contained by the document.</summary>
    public IReadOnlyList<RtfParagraph> Paragraphs => _paragraphs.AsReadOnly();

    /// <summary>Top-level document blocks in order.</summary>
    public IReadOnlyList<IRtfBlock> Blocks => _blocks.AsReadOnly();

    /// <summary>Font table entries.</summary>
    public IReadOnlyList<RtfFont> Fonts => _fonts.AsReadOnly();

    /// <summary>Color table entries, including interior automatic-color slots.</summary>
    public IReadOnlyList<RtfColor> Colors => _colors.AsReadOnly();

    // Resolves an authored RTF color index. Automatic and missing colors return null.
    internal RtfColor? GetColor(int colorIndex) {
        int index = colorIndex - 1;
        return index < 0 || index >= _colors.Count || _colors[index].IsAutomatic ? null : _colors[index];
    }

    /// <summary>Stylesheet entries.</summary>
    public IReadOnlyList<RtfStyle> Styles => _styles.AsReadOnly();

    /// <summary>List table definitions.</summary>
    public IReadOnlyList<RtfListDefinition> ListDefinitions => _listDefinitions.AsReadOnly();

    /// <summary>List override table entries.</summary>
    public IReadOnlyList<RtfListOverride> ListOverrides => _listOverrides.AsReadOnly();

    /// <summary>Document headers and footers in write order.</summary>
    public IReadOnlyList<RtfHeaderFooter> HeaderFooters => _headerFooters.AsReadOnly();

    /// <summary>Footnotes, endnotes, and annotations in read or creation order.</summary>
    public IReadOnlyList<RtfNote> Notes => _notes.AsReadOnly();

    /// <summary>Semantic sections in document order when section structure is present.</summary>
    public IReadOnlyList<RtfSection> Sections => _sections.AsReadOnly();

    /// <summary>Custom document properties from the RTF user properties table.</summary>
    public IReadOnlyList<RtfUserProperty> UserProperties => _userProperties.AsReadOnly();

    /// <summary>Document variables from RTF document variable destinations.</summary>
    public IReadOnlyList<RtfDocumentVariable> DocumentVariables => _documentVariables.AsReadOnly();

    /// <summary>Revision author table entries used by run-level revision metadata.</summary>
    public IReadOnlyList<RtfRevisionAuthor> RevisionAuthors => _revisionAuthors.AsReadOnly();

    /// <summary>Revision save identifiers from the RTF <c>rsidtbl</c> destination.</summary>
    public IReadOnlyList<int> RevisionSaveIds => _revisionSaveIds.AsReadOnly();

    /// <summary>Root revision save identifier from <c>\rsidroot</c>.</summary>
    public int? RevisionRootSaveId { get; set; }

    /// <summary>File table references from the document header.</summary>
    public IReadOnlyList<RtfFileReference> FileReferences => _fileReferences.AsReadOnly();

    /// <summary>XML namespace declarations from the RTF <c>xmlnstbl</c> destination.</summary>
    public IReadOnlyList<RtfXmlNamespace> XmlNamespaces => _xmlNamespaces.AsReadOnly();

    /// <summary>Standard document properties stored in the RTF information group.</summary>
    public RtfDocumentProperties Properties { get; private set; } = new RtfDocumentProperties();

    /// <summary>Document page size and margins.</summary>
    public RtfPageSetup PageSetup { get; private set; } = new RtfPageSetup();

    /// <summary>Document-level settings such as view, protection, and default tabs.</summary>
    public RtfDocumentSettings Settings { get; private set; } = new RtfDocumentSettings();

    /// <summary>Document-level footnote and endnote numbering settings.</summary>
    public RtfNoteSettings NoteSettings { get; private set; } = new RtfNoteSettings();

    private RtfHtmlEncapsulation? _htmlEncapsulation;
    private string? _htmlSemanticBaseline;

    /// <summary>Original Outlook/Exchange HTML encapsulation, when present.</summary>
    public RtfHtmlEncapsulation? HtmlEncapsulation {
        get => _htmlEncapsulation;
        internal set {
            _htmlEncapsulation = value;
            _htmlSemanticBaseline = value == null ? null : GetSemanticHtmlBaseline();
        }
    }

    /// <summary>Whether the encapsulated HTML still corresponds to the current semantic document.</summary>
    /// <remarks>Semantic edits, including direct changes to runs and formatting, cause conversions to use the current RTF content.</remarks>
    public bool IsHtmlEncapsulationCurrent => _htmlEncapsulation != null &&
        string.Equals(_htmlSemanticBaseline, GetSemanticHtmlBaseline(), StringComparison.Ordinal);

    private string GetSemanticHtmlBaseline() => RtfDocumentWriter.Write(this, new RtfSaveOptions {
        IncludeGenerator = false, IncludeHtmlEncapsulation = false
    }, semanticBaseline: true);

    /// <summary>Creates an empty RTF document.</summary>
    /// <param name="options">What the document starts with, or <see langword="null"/> for a Calibri default font.</param>
    public static RtfDocument Create(RtfCreateOptions? options = null) {
        var document = new RtfDocument();
        document._fonts.Add(new RtfFont(0, options?.FontFamily ?? "Calibri"));
        return document;
    }

    /// <summary>Parses RTF text into the semantic document, keeping its lossless syntax and diagnostics on the document.</summary>
    /// <param name="text">RTF source text.</param>
    /// <param name="options">Reader settings and limits, or null for the defaults. Use <see cref="RtfLoadOptions.UntrustedDefaults"/> for uploaded files.</param>
    /// <param name="cancellationToken">Cancels parsing.</param>
    public static RtfDocument Parse(string text, RtfLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Load(options?.OnReport, () => ParseCore(text, options ?? new RtfLoadOptions(), cancellationToken),
            (document, elapsed) => CreateReadReport(document, "RTF", elapsed), static _ => { });

    private static RtfDocument ParseCore(string rtf, RtfLoadOptions options, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(rtf);
        RtfSyntaxTree tree = RtfSyntaxParser.Parse(rtf, options, cancellationToken);
        RtfDocument document = RtfSemanticReader.Read(tree, options, cancellationToken);
        document._loadOptions = options;
        return document;
    }

    /// <summary>Loads RTF from a file, keeping its lossless syntax, original bytes and diagnostics on the document.</summary>
    /// <param name="path">Source path.</param>
    /// <param name="options">Reader settings, limits and input encoding, or null for the defaults. Use <see cref="RtfLoadOptions.UntrustedDefaults"/> for uploaded files.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    public static RtfDocument Load(string path, RtfLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Load(options?.OnReport, () => {
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            RtfLoadOptions readOptions = options ?? new RtfLoadOptions();
            string fullPath = Path.GetFullPath(path);
            using var stream = new FileStream(fullPath, FileMode.Open, FileAccess.Read, FileShare.Read);
            RtfDocument document = LoadBytes(RtfBytePreservingEncoding.ReadBytesToEnd(stream, readOptions.MaxInputBytes, cancellationToken), readOptions, cancellationToken);
            document.FilePath = fullPath;
            return document;
        }, (document, elapsed) => CreateReadReport(document, document.FilePath!, elapsed), static _ => { });

    /// <summary>Loads RTF from source bytes, keeping the bytes for lossless saves.</summary>
    /// <param name="bytes">Source bytes. The document keeps its own copy.</param>
    /// <param name="options">Reader settings, limits and input encoding, or null for the defaults. Use <see cref="RtfLoadOptions.UntrustedDefaults"/> for uploaded files.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    public static RtfDocument Load(ReadOnlyMemory<byte> bytes, RtfLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Load(options?.OnReport, () => {
            RtfLoadOptions readOptions = options ?? new RtfLoadOptions();
            new RtfReadLimitGuard(readOptions, cancellationToken).CheckInputBytes(bytes.Length);
            return LoadBytes(bytes.ToArray(), readOptions, cancellationToken);
        }, (document, elapsed) => CreateReadReport(document, "RTF", elapsed), static _ => { });

    /// <summary>Loads RTF from a stream, keeping its lossless syntax, original bytes and diagnostics on the document.</summary>
    /// <param name="stream">Readable source stream.</param>
    /// <param name="options">Reader settings, limits and input encoding, or null for the defaults. Use <see cref="RtfLoadOptions.UntrustedDefaults"/> for uploaded files.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    public static RtfDocument Load(Stream stream, RtfLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Load(options?.OnReport, () => {
            ArgumentNullException.ThrowIfNull(stream);
            RtfLoadOptions readOptions = options ?? new RtfLoadOptions();
            return LoadBytes(RtfBytePreservingEncoding.ReadBytesToEnd(stream, readOptions.MaxInputBytes, cancellationToken), readOptions, cancellationToken);
        }, (document, elapsed) => CreateReadReport(document, "RTF", elapsed), static _ => { });

    // Takes ownership of the bytes.
    private static RtfDocument LoadBytes(byte[] bytes, RtfLoadOptions options, CancellationToken cancellationToken) =>
        ParseCore(DecodeInput(bytes, options.Encoding), options, cancellationToken).AttachOwnedOriginalBytes(bytes);

    private static OfficeConversionReport CreateReadReport(RtfDocument document, string source, TimeSpan elapsed) =>
        new OfficeConversionReport(source, "RTF", itemsWritten: document.Blocks.Count, elapsed: elapsed,
            diagnostics: document.Diagnostics.Select(static diagnostic => new OfficeDiagnostic(diagnostic.Code,
                diagnostic.Severity switch {
                    OfficeDiagnosticSeverity.Error => OfficeDiagnosticSeverity.Error,
                    OfficeDiagnosticSeverity.Warning => OfficeDiagnosticSeverity.Warning,
                    _ => OfficeDiagnosticSeverity.Information
                }, diagnostic.Message, format: "RTF")));

    private static string DecodeInput(byte[] bytes, Encoding? encoding) {
        if (encoding == null) return RtfBytePreservingEncoding.GetString(bytes);
        using var memory = new MemoryStream(bytes, writable: false);
        using var reader = new StreamReader(memory, encoding, detectEncodingFromByteOrderMarks: true, bufferSize: 4096, leaveOpen: false);
        return reader.ReadToEnd();
    }

    /// <summary>Adds a paragraph at the end of the document, or at a document block index.</summary>
    /// <param name="text">Initial paragraph text, or null for an empty paragraph.</param>
    /// <param name="index">Zero-based document block index, or null to add at the end.</param>
    public RtfParagraph AddParagraph(string? text = null, int? index = null) {
        var paragraph = new RtfParagraph();
        if (!string.IsNullOrEmpty(text)) {
            paragraph.AddText(text!);
        }

        AddNewBlock(paragraph, index);
        return paragraph;
    }

    /// <summary>Adds a semantic section to the document.</summary>
    public RtfSection AddSection(RtfSectionBreakKind breakKind = RtfSectionBreakKind.NextPage) {
        if (_sections.Count == 0 && _blocks.Count > 0) {
            var initial = new RtfSection(this);
            foreach (IRtfBlock block in _blocks) initial.AddParsedBlock(block);
            _sections.Add(initial);
        }
        var section = new RtfSection(this) {
            BreakKind = breakKind
        };
        _sections.Add(section);
        return section;
    }

    /// <summary>Adds a table block at the end of the document, or at a document block index.</summary>
    /// <param name="rows">Number of rows.</param>
    /// <param name="columns">Number of columns.</param>
    /// <param name="index">Zero-based document block index, or null to add at the end.</param>
    public RtfTable AddTable(int rows, int columns, int? index = null) {
        if (rows < 0) throw new ArgumentOutOfRangeException(nameof(rows), "Row count cannot be negative.");
        if (columns <= 0) throw new ArgumentOutOfRangeException(nameof(columns), "Column count must be greater than zero.");

        var table = new RtfTable();
        const int defaultColumnWidthTwips = 2400;
        for (int rowIndex = 0; rowIndex < rows; rowIndex++) {
            RtfTableRow row = table.AddRow();
            for (int columnIndex = 0; columnIndex < columns; columnIndex++) {
                row.AddCell(RtfNativeUnits.FromTwips((columnIndex + 1) * defaultColumnWidthTwips));
            }
        }

        AddNewBlock(table, index);
        return table;
    }

    /// <summary>Adds a picture from an image file; the format is detected unless <paramref name="options"/> names it.</summary>
    /// <param name="path">The image file.</param>
    /// <param name="width">Display width, or null for the picture's own.</param>
    /// <param name="height">Display height, or null for the picture's own.</param>
    /// <param name="options">Alternative text and format, or null for the defaults.</param>
    /// <param name="index">Zero-based document block index, or null to add at the end.</param>
#pragma warning disable RS0026 // Each overload takes a different image source, so calls stay unambiguous.
    public RtfImage AddImage(string path, OfficeLength? width = null, OfficeLength? height = null, RtfImageOptions? options = null, int? index = null) =>
        AddImage(RtfImage.ReadAll(path), width, height, options, index);

    /// <summary>Adds a picture read from a stream; the format is detected unless <paramref name="options"/> names it.</summary>
    /// <param name="stream">The image stream, read from its current position. It stays open.</param>
    /// <param name="width">Display width, or null for the picture's own.</param>
    /// <param name="height">Display height, or null for the picture's own.</param>
    /// <param name="options">Alternative text and format, or null for the defaults.</param>
    /// <param name="index">Zero-based document block index, or null to add at the end.</param>
    public RtfImage AddImage(Stream stream, OfficeLength? width = null, OfficeLength? height = null, RtfImageOptions? options = null, int? index = null) =>
        AddImage(RtfImage.ReadAll(stream), width, height, options, index);

    /// <summary>Adds a picture from encoded image bytes; the format is detected unless <paramref name="options"/> names it.</summary>
    /// <param name="bytes">The encoded image.</param>
    /// <param name="width">Display width, or null for the picture's own.</param>
    /// <param name="height">Display height, or null for the picture's own.</param>
    /// <param name="options">Alternative text and format, or null for the defaults.</param>
    /// <param name="index">Zero-based document block index, or null to add at the end.</param>
    public RtfImage AddImage(byte[] bytes, OfficeLength? width = null, OfficeLength? height = null, RtfImageOptions? options = null, int? index = null) {
#pragma warning restore RS0026
        var image = RtfImage.Create(bytes, width, height, options);
        AddNewBlock(image, index);
        return image;
    }

    /// <summary>Adds an embedded or linked object block to the document.</summary>
    public RtfObject AddObject(RtfObjectKind kind = RtfObjectKind.Unknown, byte[]? data = null) {
        var rtfObject = new RtfObject(kind, data);
        AppendNewBlock(rtfObject);
        return rtfObject;
    }

    /// <summary>Adds a drawing shape block to the document.</summary>
    public RtfShape AddShape() {
        var shape = new RtfShape();
        AppendNewBlock(shape);
        return shape;
    }

    /// <summary>Adds a header or footer destination.</summary>
    public RtfHeaderFooter AddHeaderFooter(RtfHeaderFooterKind kind) {
        if (_sections.Count > 0) return _sections[_sections.Count - 1].AddHeaderFooter(kind);
        var headerFooter = new RtfHeaderFooter(kind);
        _headerFooters.Add(headerFooter);
        return headerFooter;
    }

    /// <summary>Adds a header destination.</summary>
    public RtfHeaderFooter AddHeader(RtfHeaderFooterKind kind = RtfHeaderFooterKind.Header) {
        if (kind != RtfHeaderFooterKind.Header && kind != RtfHeaderFooterKind.LeftHeader &&
            kind != RtfHeaderFooterKind.RightHeader && kind != RtfHeaderFooterKind.FirstHeader) {
            throw new ArgumentException("Header kind must be a header destination.", nameof(kind));
        }

        return AddHeaderFooter(kind);
    }

    /// <summary>Adds a footer destination.</summary>
    public RtfHeaderFooter AddFooter(RtfHeaderFooterKind kind = RtfHeaderFooterKind.Footer) {
        if (kind != RtfHeaderFooterKind.Footer && kind != RtfHeaderFooterKind.LeftFooter &&
            kind != RtfHeaderFooterKind.RightFooter && kind != RtfHeaderFooterKind.FirstFooter) {
            throw new ArgumentException("Footer kind must be a footer destination.", nameof(kind));
        }

        return AddHeaderFooter(kind);
    }

    /// <summary>Adds a detached footnote or annotation.</summary>
    public RtfNote AddNote(RtfNoteKind kind) {
        var note = new RtfNote(kind);
        _notes.Add(note);
        return note;
    }

    /// <summary>Adds or returns a list definition.</summary>
    public RtfListDefinition AddListDefinition(int id, string? name = null) {
        RtfListDefinition? existing = _listDefinitions.FirstOrDefault(list => list.Id == id);
        if (existing != null) {
            existing.Name = name ?? existing.Name;
            return existing;
        }

        var definition = new RtfListDefinition(id) {
            Name = name
        };
        _listDefinitions.Add(definition);
        return definition;
    }

    /// <summary>Adds or returns a list override.</summary>
    public RtfListOverride AddListOverride(int id, int listId) {
        RtfListOverride? existing = _listOverrides.FirstOrDefault(item => item.Id == id);
        if (existing != null) return existing;

        var listOverride = new RtfListOverride(id, listId);
        _listOverrides.Add(listOverride);
        return listOverride;
    }

    /// <summary>Adds a font to the font table or returns the existing id.</summary>
    public int AddFont(string name) {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        RtfFont? existing = _fonts.FirstOrDefault(font => string.Equals(font.Name, name, StringComparison.OrdinalIgnoreCase));
        if (existing != null) return existing.Id;

        int id = _fonts.Count == 0 ? 0 : _fonts.Max(font => font.Id) + 1;
        _fonts.Add(new RtfFont(id, name) { Charset = IsSymbolFont(name) ? 2 : null });
        return id;
    }

    // Word draws the private-use codes of these fonts only when the font table marks them with the symbol character set.
    private static bool IsSymbolFont(string name) => name.Trim().ToUpperInvariant() is
        "SYMBOL" or "WINGDINGS" or "WINGDINGS 2" or "WINGDINGS 3" or "WEBDINGS" or "MARLETT";

    // Adds a color to the color table and returns its RTF color index.
    internal int AddColor(byte red, byte green, byte blue) {
        _colors.Add(new RtfColor(red, green, blue));
        return _colors.Count;
    }

    /// <summary>Adds or replaces a stylesheet entry.</summary>
    public RtfStyle AddStyle(int id, string name, RtfStyleKind kind = RtfStyleKind.Paragraph) {
        RtfStyle? existing = _styles.FirstOrDefault(style => style.Id == id && style.Kind == kind);
        if (existing != null) {
            existing.Name = name;
            return existing;
        }

        var style = new RtfStyle(id, name, kind);
        _styles.Add(style);
        ResetStyleIndex();
        return style;
    }

    /// <summary>Adds a custom document property.</summary>
    public RtfUserProperty AddUserProperty(string name, int? typeCode = null, string? staticValue = null) {
        var property = new RtfUserProperty(name, typeCode, staticValue);
        _userProperties.Add(property);
        return property;
    }

    /// <summary>Adds an existing custom document property.</summary>
    public RtfUserProperty AddUserProperty(RtfUserProperty property) {
        ArgumentNullException.ThrowIfNull(property);
        _userProperties.Add(property);
        return property;
    }

    /// <summary>Adds a document variable.</summary>
    public RtfDocumentVariable AddDocumentVariable(string name, string value) {
        var variable = new RtfDocumentVariable(name, value);
        _documentVariables.Add(variable);
        return variable;
    }

    /// <summary>Adds a revision author and returns its zero-based table index.</summary>
    public int AddRevisionAuthor(string name) {
        _revisionAuthors.Add(new RtfRevisionAuthor(name));
        return _revisionAuthors.Count - 1;
    }

    /// <summary>Adds a revision save identifier to the document <c>rsidtbl</c>.</summary>
    public RtfDocument AddRevisionSaveId(int id) {
        if (id < 0) throw new ArgumentOutOfRangeException(nameof(id), "Revision save id cannot be negative.");
        _revisionSaveIds.Add(id);
        return this;
    }

    /// <summary>Sets the root revision save identifier represented by <c>\rsidroot</c>.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfDocument SetRevisionRootSaveId(int? id) {
        if (id.HasValue && id.Value < 0) throw new ArgumentOutOfRangeException(nameof(id), "Revision root save id cannot be negative.");
        RevisionRootSaveId = id;
        return this;
    }

    /// <summary>Adds a file table reference and returns it.</summary>
    public RtfFileReference AddFileReference(string path, RtfFileSources sources = RtfFileSources.Ntfs) {
        ArgumentNullException.ThrowIfNull(path);

        int id = _fileReferences.Count == 0 ? 0 : _fileReferences.Max(file => file.Id) + 1;
        var reference = new RtfFileReference(id, path) {
            Sources = sources
        };
        _fileReferences.Add(reference);
        return reference;
    }

    /// <summary>Adds an XML namespace declaration to the document namespace table.</summary>
    public RtfXmlNamespace AddXmlNamespace(int id, string uri) {
        ArgumentException.ThrowIfNullOrWhiteSpace(uri);

        RtfXmlNamespace? existing = _xmlNamespaces.FirstOrDefault(ns => ns.Id == id);
        if (existing != null) {
            existing.Uri = uri;
            return existing;
        }

        var xmlNamespace = new RtfXmlNamespace(id, uri);
        _xmlNamespaces.Add(xmlNamespace);
        return xmlNamespace;
    }

    internal string WriteRtf(RtfSaveOptions? options = null) => RtfDocumentWriter.Write(this, options ?? new RtfSaveOptions());

    private byte[] Encode(RtfSaveOptions effective, OfficeSaveReport saved, CancellationToken cancellationToken) {
        if (effective.PreserveSource) {
            cancellationToken.ThrowIfCancellationRequested();
            return SourceBytes();
        }
        string text = WriteNormalized(effective, cancellationToken, out RtfConversionReport written);
        saved.Add(written.Diagnostics);
        cancellationToken.ThrowIfCancellationRequested();
        return OfficeOutputBytes.Encode(text, effective.EffectiveEncoding, effective, "RTF", saved);
    }

    // A file also gets the encoding's byte-order mark.
    private byte[] EncodeFile(RtfSaveOptions effective, OfficeSaveReport saved, CancellationToken cancellationToken) {
        byte[] content = Encode(effective, saved, cancellationToken);
        if (effective.PreserveSource) return content;
        byte[] preamble = effective.EffectiveEncoding.GetPreamble();
        if (preamble.Length == 0) return content;

        var bytes = new byte[preamble.Length + content.Length];
        Buffer.BlockCopy(preamble, 0, bytes, 0, preamble.Length);
        Buffer.BlockCopy(content, 0, bytes, preamble.Length, content.Length);
        return bytes;
    }

    internal void AddParsedParagraph(RtfParagraph paragraph) {
        paragraph = paragraph ?? throw new ArgumentNullException(nameof(paragraph));
        _paragraphs.Add(paragraph);
        _blocks.Add(paragraph);
    }

    internal void AddParsedBlock(IRtfBlock block) {
        ArgumentNullException.ThrowIfNull(block);
        _blocks.Add(block);
        if (block is RtfParagraph paragraph) {
            _paragraphs.Add(paragraph);
        }
    }

    internal void AddParsedSection(RtfSection section) {
        ArgumentNullException.ThrowIfNull(section);
        section.Attach(this);
        _sections.Add(section);
    }

    internal void ReplaceFonts(IEnumerable<RtfFont> fonts) {
        _fonts.Clear();
        _fonts.AddRange(fonts ?? Array.Empty<RtfFont>());
        if (_fonts.Count == 0) {
            _fonts.Add(new RtfFont(0, "Calibri"));
        }
    }

    internal void ReplaceColors(IEnumerable<RtfColor> colors) {
        _colors.Clear();
        _colors.AddRange(colors ?? Array.Empty<RtfColor>());
    }

    internal void ReplaceStyles(IEnumerable<RtfStyle> styles) {
        _styles.Clear();
        ResetStyleIndex();
        _styles.AddRange(styles ?? Array.Empty<RtfStyle>());
    }

    internal void ReplaceListDefinitions(IEnumerable<RtfListDefinition> listDefinitions) {
        _listDefinitions.Clear();
        _listDefinitions.AddRange(listDefinitions ?? Array.Empty<RtfListDefinition>());
    }

    internal void ReplaceListOverrides(IEnumerable<RtfListOverride> listOverrides) {
        _listOverrides.Clear();
        _listOverrides.AddRange(listOverrides ?? Array.Empty<RtfListOverride>());
    }

    internal void ReplaceUserProperties(IEnumerable<RtfUserProperty> userProperties) {
        _userProperties.Clear();
        _userProperties.AddRange(userProperties ?? Array.Empty<RtfUserProperty>());
    }

    internal void ReplaceDocumentVariables(IEnumerable<RtfDocumentVariable> documentVariables) {
        _documentVariables.Clear();
        _documentVariables.AddRange(documentVariables ?? Array.Empty<RtfDocumentVariable>());
    }

    internal void ReplaceRevisionAuthors(IEnumerable<RtfRevisionAuthor> revisionAuthors) {
        _revisionAuthors.Clear();
        _revisionAuthors.AddRange(revisionAuthors ?? Array.Empty<RtfRevisionAuthor>());
    }

    internal void ReplaceRevisionSaveIds(IEnumerable<int> revisionSaveIds) {
        _revisionSaveIds.Clear();
        _revisionSaveIds.AddRange(revisionSaveIds ?? Array.Empty<int>());
    }

    internal void ReplaceFileReferences(IEnumerable<RtfFileReference> fileReferences) {
        _fileReferences.Clear();
        _fileReferences.AddRange(fileReferences ?? Array.Empty<RtfFileReference>());
    }

    internal void ReplaceXmlNamespaces(IEnumerable<RtfXmlNamespace> xmlNamespaces) {
        _xmlNamespaces.Clear();
        _xmlNamespaces.AddRange(xmlNamespaces ?? Array.Empty<RtfXmlNamespace>());
    }

    internal void AddParsedHeaderFooter(RtfHeaderFooter headerFooter) {
        _headerFooters.Add(headerFooter ?? throw new ArgumentNullException(nameof(headerFooter)));
    }

    internal void AddParsedNote(RtfNote note) {
        _notes.Add(note ?? throw new ArgumentNullException(nameof(note)));
    }
}
