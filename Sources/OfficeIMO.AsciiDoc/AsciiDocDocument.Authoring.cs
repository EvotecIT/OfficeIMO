namespace OfficeIMO.AsciiDoc;

public sealed partial class AsciiDocDocument {
    /// <summary>Creates an empty editable AsciiDoc document.</summary>
    /// <param name="options">Creation settings, or <see langword="null"/>.</param>
    public static AsciiDocDocument Create(AsciiDocCreateOptions? options = null) => Parse(string.Empty);

    /// <summary>Adds parsed AsciiDoc blocks, including their metadata and source trivia, at the end or at a zero-based source-block index.</summary>
    /// <param name="source">AsciiDoc source to parse.</param>
    /// <param name="options">Parse options.</param>
    /// <param name="index">Zero-based source-block position, or <c>null</c> to append.</param>
    public AsciiDocDocument Add(string source, AsciiDocLoadOptions? options = null, int? index = null) {
        int position = index ?? Blocks.Count;
        if (position < 0 || position > Blocks.Count) throw new ArgumentOutOfRangeException(nameof(index));
        EnsureInsertionBoundary(position);
        AsciiDocDocument parsed = Parse(source, options);
        if (parsed.HasErrors) throw new ArgumentException("Added AsciiDoc must parse without recovery errors. Inspect the parsed document's diagnostics before adding it.", nameof(source));
        InsertParsed(position, parsed);
        return this;
    }

    private IReadOnlyList<AsciiDocBlock> InsertParsed(int index, AsciiDocDocument fragment) {
        AsciiDocBlock[] added = fragment.Blocks.ToArray();
        if (added.Length == 0) return added;
        _editableBlocks.InsertRange(index, added);
        _structureWasModified = true;
        return Array.AsReadOnly(added);
    }

    /// <summary>Appends a paragraph with native inline syntax while protecting block-start syntax.</summary>
    /// <exception cref="ArgumentException">The source is empty or contains more than one paragraph.</exception>
    public AsciiDocDocument AddParagraph(string inlineSource) {
        ArgumentNullException.ThrowIfNull(inlineSource);
        AsciiDocDocument parsed = Parse(AsciiDocLiteralText.EscapeBlockStarts(inlineSource));
        AsciiDocBlock[] semantic = parsed.Blocks.Where(block => !(block is AsciiDocBlankLine)).ToArray();
        if (parsed.HasErrors || semantic.Length != 1 || !(semantic[0] is AsciiDocParagraph))
            throw new ArgumentException("The source must contain one nonempty paragraph. Use Add for multiple blocks.", nameof(inlineSource));
        InsertParsed(Blocks.Count, parsed);
        return this;
    }

    /// <summary>Appends a section heading. Section levels 1 through 5 use two through six equals signs.</summary>
    public AsciiDocDocument AddHeading(int sectionLevel, string inlineSource) {
        if (sectionLevel < 1 || sectionLevel > 5) throw new ArgumentOutOfRangeException(nameof(sectionLevel));
        ArgumentNullException.ThrowIfNull(inlineSource);
        AsciiDocText.EnsureSingleLine(inlineSource, nameof(inlineSource));
        return Add(new string('=', sectionLevel + 1) + " " + inlineSource);
    }

    /// <summary>Removes a semantic block together with its bound metadata and list attachments.</summary>
    public bool Remove(AsciiDocBlock block) {
        ArgumentNullException.ThrowIfNull(block);
        if (!_editableBlocks.Contains(block)) return false;
        EnsureSemanticUnit(block);
        HashSet<AsciiDocBlock> unit = FindUnit(block);
        DetachOutsideAttachments(unit);
        _editableBlocks.RemoveAll(unit.Contains);
        _structureWasModified = true;
        return true;
    }

    /// <summary>Moves a semantic block and its bound metadata and attachments before the original zero-based index.</summary>
    public AsciiDocDocument Move(AsciiDocBlock block, int index) {
        ArgumentNullException.ThrowIfNull(block);
        ArgumentOutOfRangeException.ThrowIfNegative(index);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(index, Blocks.Count);
        if (!_editableBlocks.Contains(block)) throw new ArgumentException("The block does not belong to this document.", nameof(block));
        EnsureSemanticUnit(block);
        HashSet<AsciiDocBlock> unit = FindUnit(block);
        AsciiDocBlock[] moving = _editableBlocks.Where(unit.Contains).ToArray();
        int first = _editableBlocks.FindIndex(unit.Contains);
        int last = _editableBlocks.FindLastIndex(unit.Contains);
        if (index >= first && index <= last + 1) return this;
        EnsureInsertionBoundary(index, unit);
        int destination = index - _editableBlocks.Take(index).Count(unit.Contains);
        DetachOutsideAttachments(unit);
        _editableBlocks.RemoveAll(unit.Contains);
        _editableBlocks.InsertRange(destination, moving);
        _structureWasModified = true;
        return this;
    }

    private static void EnsureSemanticUnit(AsciiDocBlock block) {
        if (block is IAsciiDocBlockMetadata metadata && metadata.Target != null || block is AsciiDocListContinuation)
            throw new ArgumentException("Move or remove the associated semantic block so its bound metadata and attachments remain together.", nameof(block));
    }

    private HashSet<AsciiDocBlock> FindUnit(AsciiDocBlock block) {
        var unit = new HashSet<AsciiDocBlock> { block };
        bool changed;
        do {
            changed = false;
            foreach (AsciiDocBlock candidate in Blocks) {
                if (candidate is IAsciiDocBlockMetadata metadata && metadata.Target != null && unit.Contains(metadata.Target)) changed |= unit.Add(candidate);
                if (candidate is AsciiDocListContinuation continuation && continuation.AttachedBlock != null && unit.Contains(continuation.AttachedBlock)) changed |= unit.Add(candidate);
                if (candidate is AsciiDocListBlock list && unit.Contains(list))
                    foreach (AsciiDocBlock attached in list.Items.SelectMany(static item => item.AttachedBlocks)) changed |= unit.Add(attached);
            }
        } while (changed);
        return unit;
    }

    private void EnsureInsertionBoundary(int index, HashSet<AsciiDocBlock>? ignored = null) {
        foreach (AsciiDocBlock block in Blocks) {
            if (ignored?.Contains(block) == true) continue;
            if (block is IAsciiDocBlockMetadata metadata && metadata.Target != null) {
                int start = _editableBlocks.IndexOf(block);
                int end = _editableBlocks.IndexOf(metadata.Target);
                if (start < index && index <= end) throw new ArgumentException("Insertion cannot split a block from its bound metadata.", nameof(index));
            }
            if (block is AsciiDocListBlock list && list.Items.Any(static item => item.AttachedBlocks.Count > 0)) {
                HashSet<AsciiDocBlock> unit = FindUnit(block);
                int first = _editableBlocks.FindIndex(unit.Contains);
                int last = _editableBlocks.FindLastIndex(unit.Contains);
                if (first < index && index <= last) throw new ArgumentException("Insertion cannot split a list from its continuation attachments.", nameof(index));
            }
        }
    }

    private void DetachOutsideAttachments(HashSet<AsciiDocBlock> unit) {
        foreach (AsciiDocListBlock list in BlocksOfType<AsciiDocListBlock>().Where(list => !unit.Contains(list)))
            foreach (AsciiDocListItem item in list.Items)
                foreach (AsciiDocBlock attached in item.AttachedBlocks.Where(unit.Contains).ToArray()) item.RemoveAttachedBlock(attached);
    }
}
