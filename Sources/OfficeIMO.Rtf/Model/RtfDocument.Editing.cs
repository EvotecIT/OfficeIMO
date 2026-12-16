namespace OfficeIMO.Rtf;

/// <content>Provides semantic block, text, bookmark, and clone operations.</content>
public sealed partial class RtfDocument {
    /// <summary>Creates an independent semantic clone, retaining resources, ownership, and shared references.</summary>
    public RtfDocument Clone() => new RtfCloneContext().Clone(this)!;

    /// <summary>Adds an existing semantic block at the end of the document.</summary>
    public void AddBlock(IRtfBlock block) => InsertBlock(_blocks.Count, block);

    /// <summary>Inserts an existing semantic block at the specified document block index.</summary>
    public void InsertBlock(int index, IRtfBlock block) {
        ArgumentNullException.ThrowIfNull(block);
        ArgumentOutOfRangeException.ThrowIfNegative(index);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(index, _blocks.Count);
        ValidateEditableBlock(block);
        if (_blocks.Contains(block)) throw new InvalidOperationException("The block already belongs to this document.");

        InsertIntoSection(index, block);
        if (index == _blocks.Count) {
            AddParsedBlock(block);
            return;
        }
        _blocks.Insert(index, block);
        RebuildParagraphIndex();
    }

    /// <summary>Creates and inserts a paragraph at the specified document block index.</summary>
    public RtfParagraph InsertParagraph(int index, string? text = null) {
        var paragraph = new RtfParagraph();
        if (!string.IsNullOrEmpty(text)) paragraph.AddText(text!);
        InsertBlock(index, paragraph);
        return paragraph;
    }

    /// <summary>Creates and inserts a table at the specified document block index.</summary>
    public RtfTable InsertTable(int index, int rows, int columns) {
        ArgumentOutOfRangeException.ThrowIfNegative(rows);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(columns);
        var table = new RtfTable();
        for (int rowIndex = 0; rowIndex < rows; rowIndex++) {
            RtfTableRow row = table.AddRow();
            for (int columnIndex = 0; columnIndex < columns; columnIndex++) row.AddCell(RtfNativeUnits.FromTwips((columnIndex + 1) * 2400));
        }

        InsertBlock(index, table);
        return table;
    }

    /// <summary>Creates and inserts a picture at the specified document block index; the format is detected unless <paramref name="options"/> names it.</summary>
    /// <param name="index">Block index.</param>
    /// <param name="bytes">The encoded image.</param>
    /// <param name="width">Display width, or null for the picture's own.</param>
    /// <param name="height">Display height, or null for the picture's own.</param>
    /// <param name="options">Alternative text and format, or null for the defaults.</param>
    public RtfImage InsertImage(int index, byte[] bytes, OfficeLength? width = null, OfficeLength? height = null, RtfImageOptions? options = null) {
        var image = RtfImage.Create(bytes, width, height, options);
        InsertBlock(index, image);
        return image;
    }

    /// <summary>Removes and returns the block at the specified index.</summary>
    public IRtfBlock RemoveBlockAt(int index) {
        ArgumentOutOfRangeException.ThrowIfNegative(index);
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(index, _blocks.Count);
        IRtfBlock block = _blocks[index];
        _blocks.RemoveAt(index);
        foreach (RtfSection section in _sections) section.RemoveBlock(block);
        RebuildParagraphIndex();
        return block;
    }

    /// <summary>Removes a block when it belongs to this document.</summary>
    public bool RemoveBlock(IRtfBlock block) {
        ArgumentNullException.ThrowIfNull(block);
        int index = _blocks.IndexOf(block);
        if (index < 0) return false;
        RemoveBlockAt(index);
        return true;
    }

    /// <summary>Moves a document block to its final zero-based index.</summary>
    public void MoveBlock(int fromIndex, int toIndex) {
        ArgumentOutOfRangeException.ThrowIfNegative(fromIndex);
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(fromIndex, _blocks.Count);
        ArgumentOutOfRangeException.ThrowIfNegative(toIndex);
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(toIndex, _blocks.Count);
        if (fromIndex == toIndex) return;

        IRtfBlock block = _blocks[fromIndex];
        _blocks.RemoveAt(fromIndex);
        foreach (RtfSection section in _sections) section.RemoveBlock(block);
        InsertIntoSection(toIndex, block);
        _blocks.Insert(toIndex, block);
        RebuildParagraphIndex();
    }

    /// <summary>Replaces text across adjacent runs throughout the document body, headers, footers, and notes, and returns how many matches were replaced.</summary>
    /// <param name="text">The text to find, or a regular expression when <paramref name="options"/> selects one. A match does not span paragraphs.</param>
    /// <param name="replacement">The text that replaces each match. A regular-expression replacement may refer to captured groups, such as <c>$1</c>.</param>
    /// <param name="options">Case, whole-word and match-mode settings, or null for literal ordinal case-insensitive matching.</param>
    public int ReplaceAll(string text, string replacement, OfficeTextSearchOptions? options = null) {
        var paragraphs = new HashSet<RtfParagraph>();
        CollectParagraphs(_blocks, paragraphs);
        foreach (RtfHeaderFooter headerFooter in _headerFooters) foreach (RtfParagraph paragraph in headerFooter.Paragraphs) paragraphs.Add(paragraph);
        foreach (RtfNote note in _notes) foreach (RtfParagraph paragraph in note.Paragraphs) paragraphs.Add(paragraph);
        return paragraphs.Sum(paragraph => paragraph.ReplaceAll(text, replacement, options));
    }

    /// <summary>Replaces all inline content inside the first matching named bookmark range.</summary>
    public bool ReplaceBookmarkText(string name, string replacement) {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        ArgumentNullException.ThrowIfNull(replacement);
        var paragraphs = new List<RtfParagraph>();
        CollectParagraphsInOrder(_blocks, paragraphs);

        int startParagraph = -1;
        int startInline = -1;
        for (int paragraphIndex = 0; paragraphIndex < paragraphs.Count; paragraphIndex++) {
            int marker = paragraphs[paragraphIndex].FindBookmark(RtfBookmarkMarkerKind.Start, name);
            if (marker >= 0) {
                startParagraph = paragraphIndex;
                startInline = marker;
                break;
            }
        }

        if (startParagraph < 0) return false;
        for (int paragraphIndex = startParagraph; paragraphIndex < paragraphs.Count; paragraphIndex++) {
            int endInline = paragraphs[paragraphIndex].FindBookmark(RtfBookmarkMarkerKind.End, name);
            if (endInline < 0 || (paragraphIndex == startParagraph && endInline <= startInline)) continue;

            if (paragraphIndex == startParagraph) {
                paragraphs[paragraphIndex].ReplaceInlineRange(startInline + 1, endInline - startInline - 1, replacement);
            } else {
                RtfParagraph start = paragraphs[startParagraph];
                start.ReplaceInlineRange(startInline + 1, start.Inlines.Count - startInline - 1, replacement);
                for (int clearIndex = startParagraph + 1; clearIndex < paragraphIndex; clearIndex++) {
                    paragraphs[clearIndex].ReplaceInlineRange(0, paragraphs[clearIndex].Inlines.Count, null);
                }
                paragraphs[paragraphIndex].ReplaceInlineRange(0, endInline, null);
            }

            return true;
        }

        return false;
    }

    private void InsertIntoSection(int documentIndex, IRtfBlock block) {
        if (_sections.Count == 0) return;
        if (documentIndex < _blocks.Count) {
            IRtfBlock anchor = _blocks[documentIndex];
            foreach (RtfSection section in _sections) {
                int localIndex = section.IndexOfBlock(anchor);
                if (localIndex >= 0) {
                    section.InsertBlock(localIndex, block);
                    return;
                }
            }
        }

        _sections[_sections.Count - 1].InsertBlock(_sections[_sections.Count - 1].Blocks.Count, block);
    }

    private void RebuildParagraphIndex() {
        _paragraphs.Clear();
        foreach (IRtfBlock block in _blocks) if (block is RtfParagraph paragraph) _paragraphs.Add(paragraph);
    }

    private void AppendNewBlock(IRtfBlock block) {
        InsertIntoSection(_blocks.Count, block);
        AddParsedBlock(block);
    }

    internal void RegisterSectionBlock(RtfSection section, IRtfBlock block) {
        int sectionIndex = _sections.IndexOf(section);
        if (sectionIndex < 0) throw new InvalidOperationException("The section does not belong to this document.");
        int index = _blocks.Count;
        for (int next = sectionIndex + 1; next < _sections.Count; next++) {
            if (_sections[next].Blocks.Count == 0) continue;
            index = _blocks.IndexOf(_sections[next].Blocks[0]);
            break;
        }
        if (index == _blocks.Count) AddParsedBlock(block);
        else {
            _blocks.Insert(index, block);
            RebuildParagraphIndex();
        }
    }

    private static void ValidateEditableBlock(IRtfBlock block) {
        if (!(block is RtfParagraph) && !(block is RtfTable) && !(block is RtfImage) && !(block is RtfObject) && !(block is RtfShape)) {
            throw new ArgumentException("Unsupported RTF block type.", nameof(block));
        }
    }

    private static void CollectParagraphs(IEnumerable<IRtfBlock> blocks, ISet<RtfParagraph> paragraphs) {
        foreach (IRtfBlock block in blocks) {
            if (block is RtfParagraph paragraph) {
                CollectParagraph(paragraph, paragraphs);
            } else if (block is RtfTable table) {
                foreach (RtfTableRow row in table.Rows) foreach (RtfTableCell cell in row.Cells) CollectParagraphs(cell.Blocks, paragraphs);
            } else if (block is RtfObject rtfObject) {
                CollectParagraph(rtfObject.Result, paragraphs);
            } else if (block is RtfShape shape) {
                foreach (RtfParagraph shapeParagraph in shape.TextBoxParagraphs) CollectParagraph(shapeParagraph, paragraphs);
            }
        }
    }

    private static void CollectParagraph(RtfParagraph paragraph, ISet<RtfParagraph> paragraphs) {
        if (!paragraphs.Add(paragraph)) return;
        foreach (IRtfInline inline in paragraph.Inlines) {
            if (inline is RtfField field) {
                CollectParagraph(field.Result, paragraphs);
            } else if (inline is RtfObject rtfObject) {
                CollectParagraph(rtfObject.Result, paragraphs);
            } else if (inline is RtfShape shape) {
                foreach (RtfParagraph shapeParagraph in shape.TextBoxParagraphs) CollectParagraph(shapeParagraph, paragraphs);
            }
        }
    }

    private static void CollectParagraphsInOrder(IEnumerable<IRtfBlock> blocks, ICollection<RtfParagraph> paragraphs) {
        foreach (IRtfBlock block in blocks) {
            if (block is RtfParagraph paragraph) {
                CollectParagraphInOrder(paragraph, paragraphs);
            } else if (block is RtfTable table) {
                foreach (RtfTableRow row in table.Rows) foreach (RtfTableCell cell in row.Cells) CollectParagraphsInOrder(cell.Blocks, paragraphs);
            } else if (block is RtfObject rtfObject) {
                CollectParagraphInOrder(rtfObject.Result, paragraphs);
            } else if (block is RtfShape shape) {
                foreach (RtfParagraph shapeParagraph in shape.TextBoxParagraphs) CollectParagraphInOrder(shapeParagraph, paragraphs);
            }
        }
    }

    private static void CollectParagraphInOrder(RtfParagraph paragraph, ICollection<RtfParagraph> paragraphs) {
        paragraphs.Add(paragraph);
        foreach (IRtfInline inline in paragraph.Inlines) {
            if (inline is RtfField field) {
                CollectParagraphInOrder(field.Result, paragraphs);
            } else if (inline is RtfObject rtfObject) {
                CollectParagraphInOrder(rtfObject.Result, paragraphs);
            } else if (inline is RtfShape shape) {
                foreach (RtfParagraph shapeParagraph in shape.TextBoxParagraphs) CollectParagraphInOrder(shapeParagraph, paragraphs);
            }
        }
    }
}
