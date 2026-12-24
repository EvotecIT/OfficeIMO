using OfficeIMO.Drawing;

namespace OfficeIMO.Publisher.Internal;

internal sealed class PublisherQuillTextReader {
    private readonly PublisherBinaryData _data;
    private readonly PublisherParseContext _context;
    private readonly Dictionary<PublisherTabStopsKey, OfficeTextTabStops> _tabStops = new();
    private readonly double? _documentTabInterval;
    private readonly IReadOnlyDictionary<uint, bool?>? _hyphenation;
    internal PublisherQuillTextReader(PublisherBinaryData data, PublisherParseContext context, double? documentTabInterval = null,
        IReadOnlyDictionary<uint, bool?>? hyphenation = null) {
        _data = data; _context = context; _documentTabInterval = documentTabInterval; _hyphenation = hyphenation;
    }
    internal PublisherQuillText Read(IReadOnlyList<OfficeColor?> palette) {
        IReadOnlyList<PublisherQuillChunk> chunks = PublisherQuillDirectory.Read(_data, _context);
        PublisherQuillChunk? text = PublisherQuillDirectory.Single(chunks, "TEXT");
        if (text != null && (text.Length & 1) != 0)
            throw new InvalidDataException("Publisher text has an odd UTF-16 length.");
        if (text != null && text.Length / 2 > _context.Options.Limits.MaxTextCharacters)
            throw new OfficeLimitExceededException(OfficeLimitOwners.Publisher, nameof(OfficeIMO.Legacy.LegacyImportLimits.MaxTextCharacters), _context.Options.Limits.MaxTextCharacters,
                message: "Publisher text exceeds the configured character limit.");
        var styles = new PublisherQuillStyleReader(_data, _context, chunks, palette, text).Read();
        var result = new PublisherQuillText { StyleCatalog = styles.Catalog };
        if (text == null || text.Length == 0) return result;
        double tabInterval = PublisherDefaultTabInterval.ReadText(_data, chunks, _documentTabInterval, _context);
        var idsChunk = PublisherQuillDirectory.Single(chunks, "SYID") ?? throw new InvalidDataException("Publisher text story identifiers are missing.");
        var lengthsChunk = PublisherQuillDirectory.Single(chunks, "STRS") ?? throw new InvalidDataException("Publisher text story lengths are missing.");
        _data.Range(idsChunk.Offset, 8, idsChunk.End);
        _data.Range(lengthsChunk.Offset, 8, lengthsChunk.End);
        int count = _data.Offset(_data.U32(idsChunk.Offset + 4));
        if (count != _data.U32(lengthsChunk.Offset))
            throw new InvalidDataException("Publisher story lengths and identifiers disagree or exceed the object limit.");
        if (count > _context.Options.Limits.MaxItems)
            throw new OfficeLimitExceededException(OfficeLimitOwners.Publisher, nameof(OfficeIMO.Legacy.LegacyImportLimits.MaxItems), _context.Options.Limits.MaxItems,
                message: "Publisher story lengths and identifiers disagree or exceed the object limit.");
        int lengths = checked(lengthsChunk.Offset + 4 + _data.Offset(_data.U32(lengthsChunk.Offset + 4)));
        _data.Range(idsChunk.Offset + 8, checked(count * 4), idsChunk.End);
        _data.Range(lengths, checked(count * 4), lengthsChunk.End);
        int position = 0;
        var rawStories = new List<(uint Id, string Text, int Offset)>();
        var sourceStyles = new List<PublisherQuillStoryStyles>();
        for (int i = 0; i < count; i++) {
            _context.Record();
            uint id = _data.U32(idsChunk.Offset + 8 + i * 4);
            int characters = _data.Offset(_data.U32(lengths + i * 4));
            if (characters > 100000) throw new InvalidDataException("Publisher story exceeds the shared drawing text limit of 100,000 characters.");
            if (characters > text.Length / 2 - position) throw new InvalidDataException("Publisher story extends past its text section.");
            string value = _data.Utf16(text.Offset + position * 2, characters * 2);
            IReadOnlyList<OfficeRichTextParagraph> paragraphs = ReadParagraphs(value, position, styles, tabInterval);
            if (result.Stories.ContainsKey(id)) throw new InvalidDataException("Duplicate Publisher text story identifier.");
            result.Stories.Add(id, new PublisherTextStory(id, Normalize(value), paragraphs, automaticHyphenation: Hyphenation(id)));
            sourceStyles.Add(styles.BindStory(id, i, position, value, text.Offset));
            rawStories.Add((id, value, position));
            position += characters;
        }
        if (position != text.Length / 2) {
            _context.Add("PUB_UNASSIGNED_TEXT", "Text outside the declared native stories was not assigned to a publication object.",
                OfficeConversionLossKind.Omission, "Quill/TEXT");
        }
        foreach (PublisherQuillChunk chunk in chunks.Where(item => item.Tag == "TCD ")) {
            _data.Range(chunk.Offset, 12, chunk.End);
            int cells = checked(_data.Offset(_data.U32(chunk.Offset)) + 1);
            _data.Range(chunk.Offset + 12, checked(cells * 4), chunk.End);
            if (chunk.Id >= rawStories.Count)
                throw new InvalidDataException("Publisher table text refers to an invalid story.");
            if (cells > _context.Options.Limits.MaxItems)
                throw PublisherParseContext.Limit("MaxItems", _context.Options.Limits.MaxItems, "Publisher table text exceeds its cell limit.");
            var story = rawStories[chunk.Id];
            var segments = new List<PublisherTextStory>();
            int start = 0;
            for (int i = 0; i < cells; i++) {
                _context.Record();
                // Non-final entries point to the terminating UTF-16 character;
                // the final entry is the exclusive story endpoint.
                int end = checked(_data.Offset(_data.U32(chunk.Offset + 12 + i * 4)) + (i < cells - 1 ? 1 : 0));
                if (end < start || end > story.Text.Length) throw new InvalidDataException("Publisher cell text endpoints are outside their story.");
                string segment = story.Text.Substring(start, end - start);
                IReadOnlyList<OfficeRichTextParagraph> paragraphs = ReadParagraphs(segment, story.Offset + start, styles, tabInterval);
                segments.Add(new PublisherTextStory(story.Id, Normalize(segment), paragraphs, automaticHyphenation: Hyphenation(story.Id)));
                start = end;
            }
            if (start != story.Text.Length) throw new InvalidDataException("Publisher cell text does not cover its complete story.");
            if (!result.TableStories.ContainsKey(story.Id)) result.TableStories.Add(story.Id, new PublisherTableStory(segments));
            else throw new InvalidDataException("Duplicate Publisher table text definition.");
        }
        result.StyleCatalog = styles.Catalog.WithStories(sourceStyles);
        return result;
    }
    private bool? Hyphenation(uint id) => _hyphenation != null && _hyphenation.TryGetValue(id, out bool? value) ? value : null;
    private IReadOnlyList<OfficeRichTextParagraph> ReadParagraphs(string text, int storyOffset, PublisherQuillStyles styles, double tabInterval) {
        var paragraphs = new List<OfficeRichTextParagraph>();
        int start = 0, runCount = 0, projectedCharacters = 0;
        // A trailing native paragraph terminator belongs to its paragraph, not an additional empty paragraph.
        while (start < text.Length) {
            _context.Record();
            int newline = text.IndexOf('\r', start);
            int end = newline < 0 ? text.Length : newline;
            PublisherParagraphStyle paragraph = styles.ParagraphAt(storyOffset + start);
            if ((paragraph.Left ?? 0) + Math.Min(0, paragraph.FirstLine ?? 0) < 0 || paragraph.Right < 0)
                _context.Add("PUB_NEGATIVE_PARAGRAPH_MARGIN_APPROXIMATED", "A paragraph extending outside its text frame was clamped to that frame.",
                    OfficeConversionLossKind.Approximation, "Quill/FDPP");
            int cursor = start;
            var runs = new List<OfficeRichTextRun>();
            while (cursor < end) {
                PublisherCharacterRange? range = styles.CharacterAt(storyOffset + cursor);
                int next = range == null ? end : Math.Min(end, range.End - storyOffset);
                if (next <= cursor) throw new InvalidDataException("Publisher character formatting does not advance.");
                runs.Add(styles.Run(Normalize(text.Substring(cursor, next - cursor)), range?.Style, paragraph));
                if (++runCount > 4096) throw new InvalidDataException("Publisher story exceeds the shared rich text run limit.");
                cursor = next;
            }
            if (runs.Count == 0) {
                // An empty paragraph still has a native CR carrying character
                // formatting; global defaults can change its line height.
                runs.Add(styles.Run(string.Empty, styles.CharacterAt(storyOffset + start)?.Style, paragraph));
                runCount++;
            }
            if (paragraph.Tabs == null && runs.Any(run => run.Text.IndexOf('\t') >= 0))
                _context.Add("PUB_TAB_LAYOUT_APPROXIMATED", "Undeclared native stops use the effective default interval and shared measured text advances.",
                    OfficeConversionLossKind.Approximation, "Quill/FDPP");
            OfficeTextParagraphLabel? label = ListLabel(paragraph, runs[0], styles);
            projectedCharacters = checked(projectedCharacters + runs.Sum(run => run.Text.Length)
                + (label?.Run.Text.Length ?? 0) + (paragraphs.Count == 0 ? 0 : 1));
            if (projectedCharacters > 100000) throw new InvalidDataException("Publisher story exceeds the shared drawing text limit, including list labels.");
            OfficeRichTextParagraph projected = label == null
                ? new OfficeRichTextParagraph(runs, paragraph.Alignment ?? OfficeAlignment.Left, paragraph.LineSpacing,
                    paragraph.Margins, paragraph.Indent)
                : new OfficeRichTextParagraph(runs, label, paragraph.Alignment ?? OfficeAlignment.Left, paragraph.LineSpacing,
                    paragraph.Margins, paragraph.Indent);
            if (label != null && ++runCount > 4096) throw new InvalidDataException("Publisher story exceeds the shared rich text run limit, including list labels.");
            projected.SuppressAutomaticHyphenation = paragraph.HyphenationSuppressionUnassessed ? null : paragraph.SuppressAutomaticHyphenation ?? false;
            paragraphs.Add(projected.WithTabStops(paragraph.CreateTabStops(tabInterval, _tabStops)));
            if (runCount + paragraphs.Count - 1 > 4096) throw new InvalidDataException("Publisher story exceeds the shared rich text run limit, including paragraph separators.");
            if (paragraphs.Count > 4096) throw new InvalidDataException("Publisher paragraph limit exceeded.");
            start = newline < 0 ? text.Length : end + 1;
        }
        return paragraphs;
    }

    private OfficeTextParagraphLabel? ListLabel(PublisherParagraphStyle paragraph, OfficeRichTextRun text, PublisherQuillStyles styles) {
        uint bullet = paragraph.List?.Bullet ?? 0;
        if (bullet == 0) return null;
        if (bullet > 0x10FFFF || bullet is >= 0xD800 and <= 0xDFFF || char.IsControl(char.ConvertFromUtf32((int)bullet), 0))
            throw new InvalidDataException("Invalid Publisher list-label Unicode scalar.");
        string native = char.ConvertFromUtf32((int)bullet);
        OfficeRichTextRun label = styles.Run(native, new PublisherCharacterStyle {
            Font = paragraph.LabelFont, Size = paragraph.LabelSize > 0 ? paragraph.LabelSize : text.FontSize.ToPoints(), Color = null
        }, paragraph);
        (string marker, bool useTextFont) = OfficeTextListMarkerNormalizer.Normalize(native, label.FontFamily);
        label = new OfficeRichTextRun(marker, label.FontSize, text.Color, fontFamily: useTextFont ? text.FontFamily : label.FontFamily) { AutomaticPairKerningThreshold = useTextFont ? text.AutomaticPairKerningThreshold : label.AutomaticPairKerningThreshold, LanguageId = useTextFont ? text.LanguageId : label.LanguageId };
        double first = paragraph.Margins.Left + paragraph.Indent.FirstLineOffset;
        return OfficeTextParagraphLabel.AtPosition(label, first, textPosition: paragraph.LabelTextPosition
            ?? paragraph.Margins.Left + paragraph.Indent.ContinuationLineOffset);
    }
    internal static string Normalize(string text) => text.Replace('\r', '\n').Replace("\0", string.Empty);
}

internal sealed class PublisherQuillText {
    internal PublisherQuillStyleCatalog StyleCatalog { get; set; } = PublisherQuillStyleCatalog.Empty;
    internal Dictionary<uint, PublisherTextStory> Stories { get; } = new();
    internal Dictionary<uint, PublisherTableStory> TableStories { get; } = new();
}
