namespace OfficeIMO.Yaml;

/// <summary>
/// One parser event. Offsets are absolute; lines and columns are zero-based. Node events start at their first
/// property (anchor or tag) when present, so the span from <see cref="Start"/> to <see cref="End"/> covers the node's
/// full source text for scalars, aliases and flow collections, and the properties for block collection starts.
/// </summary>
internal struct YamlEvent {
    public YamlTokenType Type;
    public YamlStyle Style;
    public YamlTokenFlags Flags;
    public YamlChomping Chomping;
    public bool Implicit;
    public bool IsKey;
    public int Start;
    public int StartLine;
    public int StartColumn;
    public int End;
    public int EndLine;
    public int EndColumn;
    public int ValueStart;
    public int ValueEnd;
    public int Indent;
    public int AnchorStart;
    public int AnchorEnd;
    public bool HasTag;
    /// <summary>Unity dialect: the node's anchor is followed by <c>stripped</c>.</summary>
    public bool Stripped;
    public YamlTokenFlags TagFlags;
    public string? TagPrefix;
    public int TagSuffixStart;
    public int TagSuffixEnd;
}

/// <summary>Parser states, following the productions of the YAML 1.2.2 serialization grammar.</summary>
internal enum YamlParserState : byte {
    // The states YamlReader.TryReadDirect reads stand first.
    BlockMappingKey,
    /// <summary>A block mapping's value whose ':' is consumed.</summary>
    BlockMappingValueContent,
    BlockSequenceEntry,
    IndentlessSequenceEntry,
    FlowSequenceFirstEntry,
    FlowSequenceEntry,
    FlowMappingFirstKey,
    FlowMappingKey,
    /// <summary>A flow mapping's value whose ':' is consumed.</summary>
    FlowMappingValueContent,
    LastDirect = FlowMappingValueContent,
    StreamStart,
    ImplicitDocumentStart,
    DocumentStart,
    DocumentContent,
    DocumentEnd,
    BlockNode,
    BlockMappingValue,
    FlowSequenceEntryMappingKey,
    FlowSequenceEntryMappingEmptyKey,
    FlowSequenceEntryMappingValue,
    FlowSequenceEntryMappingEnd,
    FlowMappingValue,
    End
}
