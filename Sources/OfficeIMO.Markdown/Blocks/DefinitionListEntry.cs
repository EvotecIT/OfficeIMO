namespace OfficeIMO.Markdown;

/// <summary>
/// Typed definition list entry containing a term and one or more definition blocks.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class DefinitionListEntry : MarkdownObject {
    private readonly DefinitionListDefinition _definition;
    private InlineSequence _term;
    private DefinitionListBlock? _owner;
    private DefinitionListGroup? _ownerGroup;
    private int _ownerTermIndex = -1;

    /// <summary>Inline content for the definition term.</summary>
    public InlineSequence Term {
        get => _term;
        set {
            var safeTerm = value ?? new InlineSequence();
            if (_owner != null) {
                _owner.ReplaceEntryTerm(this, safeTerm);
            } else {
                _term = safeTerm;
            }
        }
    }

    /// <summary>Structured definition content for this term. Use <see cref="AddDefinitionBlock"/> and <see cref="RemoveDefinitionBlock"/> to change it.</summary>
    public IReadOnlyList<IMarkdownBlock> DefinitionBlocks => _definition.ChildBlocks;

    /// <summary>Adds a block to the definition, or inserts it at <paramref name="index"/>.</summary>
    /// <returns>The added block.</returns>
    public IMarkdownBlock AddDefinitionBlock(IMarkdownBlock block, int? index = null) =>
        _definition.AddChildBlock(block, index);

    /// <summary>Removes a block from the definition.</summary>
    /// <returns><c>true</c> when the block was part of the definition.</returns>
    public bool RemoveDefinitionBlock(IMarkdownBlock block) => _definition.RemoveChildBlock(block);

    internal DefinitionListDefinition Definition => _definition;

    /// <summary>Creates a typed definition list entry.</summary>
    public DefinitionListEntry(InlineSequence? term = null, IEnumerable<IMarkdownBlock>? definitionBlocks = null)
        : this(term, new DefinitionListDefinition(definitionBlocks)) {
    }

    internal DefinitionListEntry(InlineSequence? term, DefinitionListDefinition? definition) {
        _term = term ?? new InlineSequence();
        _definition = definition ?? new DefinitionListDefinition();
    }

    internal void BindToDefinitionList(DefinitionListBlock owner, DefinitionListGroup group, int termIndex) {
        _owner = owner;
        _ownerGroup = group;
        _ownerTermIndex = termIndex;
    }

    internal bool IsBoundTo(DefinitionListGroup group, int termIndex) =>
        ReferenceEquals(_ownerGroup, group) && _ownerTermIndex == termIndex;

    internal void SetTermFromOwner(InlineSequence? term) {
        _term = term ?? new InlineSequence();
    }

    /// <summary>Markdown representation of the term.</summary>
    public string TermMarkdown => Term.RenderMarkdown();

    /// <summary>Markdown representation of the full definition body.</summary>
    public string DefinitionMarkdown => RenderDefinitionMarkdown();

    internal string RenderDefinitionMarkdown() {
        return _definition.RenderMarkdown();
    }

    internal string RenderDefinitionHtml() {
        return _definition.RenderHtml();
    }
}
