using OfficeIMO.Legacy;
using OfficeIMO.Word;

namespace OfficeIMO.Word.Legacy;

/// <summary>The formats that <see cref="WordProcessorImporter"/> reads: WordPerfect, WordStar, Ami Pro, Lotus Word Pro, Microsoft Works, Windows Write and Word for DOS. Word 97-2003 <c>.doc</c> files open through <c>WordDocument.Load</c> instead.</summary>
public enum WordProcessorFormat {
    /// <summary>Corel/Novell WordPerfect documents.</summary>
    WordPerfect,
    /// <summary>MicroPro WordStar documents.</summary>
    WordStar,
    /// <summary>Lotus Ami Pro documents.</summary>
    AmiPro,
    /// <summary>Lotus Word Pro documents.</summary>
    LotusWordPro,
    /// <summary>Microsoft Works word-processing documents.</summary>
    MicrosoftWorks,
    /// <summary>Microsoft Windows Write documents.</summary>
    MicrosoftWrite,
    /// <summary>Selected Microsoft Word for DOS documents.</summary>
    WordForDos
}

/// <summary>Classifies a recovered note-like source object.</summary>
internal enum WordProcessorNoteKind {
    /// <summary>A footnote.</summary>
    Footnote,
    /// <summary>An endnote.</summary>
    Endnote,
    /// <summary>An annotation.</summary>
    Annotation,
    /// <summary>A source comment.</summary>
    Comment
}

/// <summary>Describes recovered character formatting without exposing parser internals.</summary>
internal sealed class WordProcessorRunContent {
    internal WordProcessorRunContent(LegacyWordRun source) {
        Text = source.Text;
        Bold = source.Bold;
        Italic = source.Italic;
        Strikethrough = source.Strike;
        UnderlineStyle = source.Underline is { } underline ? WordTextFormattingMaps.ToOffice(underline) : null;
        Baseline = source.VerticalPosition is { } position ? WordTextFormattingMaps.ToOffice(position) : null;
        FontSize = source.FontSizePoints.HasValue ? global::OfficeIMO.OfficeLength.Points(source.FontSizePoints.Value) : null;
        FontFamily = source.FontFamily;
        Color = Helpers.ParseNativeColor(source.ColorHex);
        NoteIndex = source.NoteIndex;
        Image = source.Image == null ? null : new WordProcessorImageContent(source.Image);
    }
    /// <summary>Gets recovered text.</summary>
    public string Text { get; }
    /// <summary>Gets whether bold was recovered.</summary>
    public bool Bold { get; }
    /// <summary>Gets whether italic was recovered.</summary>
    public bool Italic { get; }
    /// <summary>Gets whether strike-through was recovered.</summary>
    public bool Strikethrough { get; }
    /// <summary>Gets the recovered underline style.</summary>
    public global::OfficeIMO.OfficeTextDecorationStyle? UnderlineStyle { get; }
    /// <summary>Gets the recovered superscript or subscript position.</summary>
    public global::OfficeIMO.OfficeTextBaseline? Baseline { get; }
    /// <summary>Gets the recovered font size.</summary>
    public global::OfficeIMO.OfficeLength? FontSize { get; }
    /// <summary>Gets the recovered font family.</summary>
    public string? FontFamily { get; }
    /// <summary>Gets the recovered RGB color.</summary>
    public global::OfficeIMO.OfficeColor? Color { get; }
    /// <summary>Gets an anchored note's zero-based index in <see cref="WordProcessorContent.Notes"/>, when this run represents a note reference.</summary>
    public int? NoteIndex { get; }
    /// <summary>Gets a recovered inline image where the profile qualifies graphic recovery.</summary>
    public WordProcessorImageContent? Image { get; }
}

/// <summary>A recovered graphic with its original WPG1 bytes and a bounded PNG projection.</summary>
internal sealed class WordProcessorImageContent {
    private readonly byte[] _source, _png;
    internal WordProcessorImageContent(LegacyWordImage source) {
        _source = source.SourceBytes; _png = source.PngBytes;
        Width = global::OfficeIMO.OfficeLength.Points(source.WidthPoints);
        Height = global::OfficeIMO.OfficeLength.Points(source.HeightPoints);
    }
    /// <summary>Gets the recovered graphic canvas width, before unsupported box overrides.</summary>
    public global::OfficeIMO.OfficeLength Width { get; }
    /// <summary>Gets the recovered graphic canvas height, before unsupported box overrides.</summary>
    public global::OfficeIMO.OfficeLength Height { get; }
    /// <summary>Returns an independent copy of the original WPG1 source data.</summary>
    public byte[] GetSourceBytes() => (byte[])_source.Clone();
    /// <summary>Returns an independent copy of the recovered PNG image.</summary>
    public byte[] GetPngBytes() => (byte[])_png.Clone();
}

/// <summary>Describes one recovered source paragraph-style definition.</summary>
internal sealed class WordProcessorStyleContent {
    internal WordProcessorStyleContent(LegacyWordStyle source) {
        Name = source.Name;
        Bold = source.Bold;
        Italic = source.Italic;
        UnderlineStyle = source.Underline is { } underline ? WordTextFormattingMaps.ToOffice(underline) : null;
        FontSize = source.FontSizePoints.HasValue ? global::OfficeIMO.OfficeLength.Points(source.FontSizePoints.Value) : null;
        FontFamily = source.FontFamily;
        Color = Helpers.ParseNativeColor(source.ColorHex);
        Alignment = source.Alignment is { } alignment ? WordTextFormattingMaps.ToOffice(alignment) : null;
        LineSpacing = source.LineSpacingPoints.HasValue ? global::OfficeIMO.OfficeLength.Points(source.LineSpacingPoints.Value) : null;
        SpacingBefore = source.SpacingBeforePoints.HasValue ? global::OfficeIMO.OfficeLength.Points(source.SpacingBeforePoints.Value) : null;
        SpacingAfter = source.SpacingAfterPoints.HasValue ? global::OfficeIMO.OfficeLength.Points(source.SpacingAfterPoints.Value) : null;
        PageBreakBefore = source.PageBreakBefore;
        KeepWithNext = source.KeepWithNext;
        KeepLinesTogether = source.KeepLinesTogether;
    }
    /// <summary>Gets the recovered source style name.</summary>
    public string Name { get; }
    /// <summary>Gets whether bold is part of the style.</summary>
    public bool Bold { get; }
    /// <summary>Gets whether italic is part of the style.</summary>
    public bool Italic { get; }
    /// <summary>Gets the recovered underline style.</summary>
    public global::OfficeIMO.OfficeTextDecorationStyle? UnderlineStyle { get; }
    /// <summary>Gets the recovered font size.</summary>
    public global::OfficeIMO.OfficeLength? FontSize { get; }
    /// <summary>Gets the recovered font family.</summary>
    public string? FontFamily { get; }
    /// <summary>Gets the recovered RGB color.</summary>
    public global::OfficeIMO.OfficeColor? Color { get; }
    /// <summary>Gets recovered paragraph alignment.</summary>
    public global::OfficeIMO.OfficeAlignment? Alignment { get; }
    /// <summary>Gets recovered physical line spacing.</summary>
    public global::OfficeIMO.OfficeLength? LineSpacing { get; }
    /// <summary>Gets recovered spacing before the paragraph.</summary>
    public global::OfficeIMO.OfficeLength? SpacingBefore { get; }
    /// <summary>Gets recovered spacing after the paragraph.</summary>
    public global::OfficeIMO.OfficeLength? SpacingAfter { get; }
    /// <summary>Gets whether the style requests a page break before the paragraph.</summary>
    public bool PageBreakBefore { get; }
    /// <summary>Gets whether the style keeps a paragraph with the next paragraph.</summary>
    public bool KeepWithNext { get; }
    /// <summary>Gets whether the style keeps paragraph lines together.</summary>
    public bool KeepLinesTogether { get; }
}

/// <summary>Describes one recovered source paragraph.</summary>
internal sealed class WordProcessorParagraphContent : WordProcessorBlockContent {
    internal WordProcessorParagraphContent(LegacyWordParagraph source) {
        Text = source.Text;
        Runs = source.Runs.ConvertAll(static run => new WordProcessorRunContent(run)).AsReadOnly();
        IsList = source.IsList;
        ListLevel = source.ListLevel;
        Alignment = source.Alignment is { } alignment ? WordTextFormattingMaps.ToOffice(alignment) : null;
        PageBreakBefore = source.PageBreakBefore;
        KeepWithNext = source.KeepWithNext;
        KeepLinesTogether = source.KeepLinesTogether;
        LineSpacing = source.LineSpacingPoints.HasValue ? global::OfficeIMO.OfficeLength.Points(source.LineSpacingPoints.Value) : null;
        SpacingBefore = source.SpacingBeforePoints.HasValue ? global::OfficeIMO.OfficeLength.Points(source.SpacingBeforePoints.Value) : null;
        SpacingAfter = source.SpacingAfterPoints.HasValue ? global::OfficeIMO.OfficeLength.Points(source.SpacingAfterPoints.Value) : null;
        StyleName = source.StyleName;
    }
    /// <summary>Gets the combined paragraph text.</summary>
    public string Text { get; }
    /// <summary>Gets recovered formatted runs.</summary>
    public IReadOnlyList<WordProcessorRunContent> Runs { get; }
    /// <summary>Gets whether the paragraph is a list item.</summary>
    public bool IsList { get; }
    /// <summary>Gets the recovered list nesting level.</summary>
    public int ListLevel { get; }
    /// <summary>Gets recovered alignment.</summary>
    public global::OfficeIMO.OfficeAlignment? Alignment { get; }
    /// <summary>Gets whether the source requested a page break before this paragraph.</summary>
    public bool PageBreakBefore { get; }
    /// <summary>Gets whether the source requested keeping this paragraph with the next.</summary>
    public bool KeepWithNext { get; }
    /// <summary>Gets whether the source requested keeping paragraph lines together.</summary>
    public bool KeepLinesTogether { get; }
    /// <summary>Gets recovered physical line spacing.</summary>
    public global::OfficeIMO.OfficeLength? LineSpacing { get; }
    /// <summary>Gets recovered spacing before the paragraph.</summary>
    public global::OfficeIMO.OfficeLength? SpacingBefore { get; }
    /// <summary>Gets recovered spacing after the paragraph.</summary>
    public global::OfficeIMO.OfficeLength? SpacingAfter { get; }
    /// <summary>Gets the recovered source style name, when available.</summary>
    public string? StyleName { get; }
}

/// <summary>Describes a recovered note.</summary>
internal sealed class WordProcessorNoteContent {
    internal WordProcessorNoteContent(LegacyWordNote source) {
        Kind = source.Kind; Text = source.Text; IsAnchored = source.IsAnchored;
        Paragraphs = source.Paragraphs.ConvertAll(paragraph => new WordProcessorParagraphContent(paragraph)).AsReadOnly();
    }
    /// <summary>Gets the note kind.</summary>
    public WordProcessorNoteKind Kind { get; }
    /// <summary>Gets bounded note text.</summary>
    public string Text { get; }
    /// <summary>Gets whether a recovered run retains the note's source anchor.</summary>
    public bool IsAnchored { get; }
    /// <summary>Gets formatted note paragraphs where the profile decodes them.</summary>
    public IReadOnlyList<WordProcessorParagraphContent> Paragraphs { get; }
}

/// <summary>Describes an inert source resource reference. Import never resolves it.</summary>
internal sealed class WordProcessorResourceReference {
    internal WordProcessorResourceReference(LegacyWordResource source) { Kind = source.Kind; Reference = source.Reference; }
    /// <summary>Gets the source resource kind.</summary>
    public string Kind { get; }
    /// <summary>Gets the bounded source reference.</summary>
    public string Reference { get; }
}

/// <summary>Provides a source-oriented snapshot alongside the projected DOCX model.</summary>
internal sealed class WordProcessorContent {
    internal WordProcessorContent(LegacyWordModel source) {
        var sharedStories = new Dictionary<LegacyWordHeaderFooter, WordProcessorHeaderFooterContent>();
        Paragraphs = source.Paragraphs.ConvertAll(static paragraph => new WordProcessorParagraphContent(paragraph)).AsReadOnly();
        Styles = source.Styles.ConvertAll(static style => new WordProcessorStyleContent(style)).AsReadOnly();
        Notes = source.Notes.ConvertAll(static note => new WordProcessorNoteContent(note)).AsReadOnly();
        Resources = source.Resources.ConvertAll(static resource => new WordProcessorResourceReference(resource)).AsReadOnly();
        if (source.Sections.Count == 0) {
            var section = new LegacyWordSection();
            section.Blocks.AddRange(source.Paragraphs);
            Sections = Array.AsReadOnly(new[] { new WordProcessorSectionContent(section, sharedStories) });
        } else {
            Sections = source.Sections.ConvertAll(section => new WordProcessorSectionContent(section, sharedStories)).AsReadOnly();
        }
    }
    /// <summary>Gets body paragraphs outside tables. Table and running-story paragraphs are available through <see cref="Sections"/>.</summary>
    public IReadOnlyList<WordProcessorParagraphContent> Paragraphs { get; }
    /// <summary>Gets recovered paragraph-style definitions.</summary>
    public IReadOnlyList<WordProcessorStyleContent> Styles { get; }
    /// <summary>Gets recovered notes.</summary>
    public IReadOnlyList<WordProcessorNoteContent> Notes { get; }
    /// <summary>Gets inert resource references.</summary>
    public IReadOnlyList<WordProcessorResourceReference> Resources { get; }
    /// <summary>Gets source-ordered body sections, including tables, page geometry, and running stories when recovered.</summary>
    public IReadOnlyList<WordProcessorSectionContent> Sections { get; }
}

/// <summary>The result of checking whether a file is a WordPerfect, WordStar, Ami Pro, Lotus Word Pro, Microsoft Works, Windows Write or Word for DOS document. Word 97-2003 <c>.doc</c> files open through <c>WordDocument.Load</c> instead.</summary>
internal sealed class WordProcessorDetection {
    internal WordProcessorDetection(WordProcessorFormat format, string profileId, int confidence, string reason) {
        Format = format;
        ProfileId = profileId;
        Confidence = confidence;
        Reason = reason;
    }

    /// <summary>Gets the detected product family.</summary>
    public WordProcessorFormat Format { get; }
    /// <summary>Gets a stable adapter/profile identifier.</summary>
    public string ProfileId { get; }
    /// <summary>Gets confidence from 0 through 100.</summary>
    public int Confidence { get; }
    /// <summary>Gets the bounded evidence used for detection.</summary>
    public string Reason { get; }
}

/// <summary>
/// Settings <c>WordDocument.Load</c> uses for WordPerfect, WordStar, Ami Pro, Lotus Word Pro, Microsoft Works, Windows Write
/// and Word for DOS sources, set through <c>WordLoadOptions.LegacyImport</c>. Their import findings, including salvage
/// quality and inert content, come back in the load report.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class WordProcessorImportOptions {
    /// <summary>Gets or sets the maximum source size in bytes. The default is 64 MiB.</summary>
    public long MaxInputBytes { get; set; } = LegacyImportLimits.DefaultMaxInputBytes;
    /// <summary>Gets or sets hard resource limits for recovered text, records, items, streams and images.</summary>
    public LegacyImportLimits Limits { get; set; } = new();
    /// <summary>Gets or sets an explicit family when the source signature is weak or damaged.</summary>
    public WordProcessorFormat? FormatHint { get; set; }
    /// <summary>Gets or sets the source name used for extension-assisted detection.</summary>
    public string? SourceName { get; set; }
    /// <summary>Gets or sets whether salvage-quality output must be rejected.</summary>
    public bool RequireStructured { get; set; }

    internal WordProcessorImportOptions Clone() => new() {
        MaxInputBytes = MaxInputBytes,
        Limits = (Limits ?? new LegacyImportLimits()).Clone(),
        FormatHint = FormatHint,
        SourceName = SourceName,
        RequireStructured = RequireStructured
    };
}

/// <summary>An editable Word document imported from a WordPerfect, WordStar, Ami Pro, Lotus Word Pro, Microsoft Works, Windows Write or Word for DOS file, with its source-loss report. Word 97-2003 <c>.doc</c> files open through <c>WordDocument.Load</c> instead.</summary>
internal sealed class WordProcessorImportResult : IDisposable {
    internal WordProcessorImportResult(WordDocument document, WordProcessorDetection detection, LegacyImportReport report, string plainText, IReadOnlyDictionary<string, string> metadata, WordProcessorContent content) {
        Value = document;
        Detection = detection;
        Report = report;
        PlainText = plainText;
        Metadata = metadata;
        Content = content;
    }

    /// <summary>Gets the normal OfficeIMO Word model used by DOCX and converter packages.</summary>
    public WordDocument Value { get; }
    /// <summary>Gets detected family and profile information.</summary>
    public WordProcessorDetection Detection { get; }
    /// <summary>Gets structured/salvage quality, inert-content flags, and explicit losses.</summary>
    public LegacyImportReport Report { get; }
    /// <summary>Gets the bounded recovered plain text.</summary>
    public string PlainText { get; }
    /// <summary>Gets recovered source metadata.</summary>
    public IReadOnlyDictionary<string, string> Metadata { get; }
    /// <summary>Gets the source-oriented semantic recovery snapshot.</summary>
    public WordProcessorContent Content { get; }
    /// <summary>Gets whether the import used salvage recovery or omitted, blocked, or kept source content inert.</summary>
    public bool HasLoss => Report.HasLoss;
    /// <summary>Returns the imported Word document.</summary>
    public WordDocument RequireValue() => Value;
    /// <summary>Returns the imported Word document or throws when the import was lossy.</summary>
    public void ThrowIfLoss() {
        try {
            Report.ThrowIfLoss();
        } catch {
            Value.Dispose();
            throw;
        }
    }
    /// <inheritdoc />
    public void Dispose() => Value.Dispose();
}
