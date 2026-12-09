namespace OfficeIMO.Excel;

/// <summary>The kind of source an external link refers to.</summary>
public enum ExcelExternalLinkKind {
    /// <summary>Another workbook, referred to by formulas such as <c>[1]Sheet1!A1</c>.</summary>
    Workbook,
    /// <summary>A DDE conversation with another application.</summary>
    Dde,
    /// <summary>An OLE object in another document.</summary>
    Ole
}

/// <summary>
/// An external link of the workbook: the linked workbook and the values Excel cached from it. Formulas refer to the
/// link by its <see cref="Index"/>, as in <c>[1]Sheet1!A1</c>.
/// </summary>
/// <remarks>
/// The object is a snapshot read from <see cref="ExcelDocument.ExternalLinks"/>. <see cref="UpdateCachedValues"/> and
/// <see cref="Break"/> find the link again by its <see cref="PartUri"/>, so read <see cref="ExcelDocument.ExternalLinks"/>
/// again after either to see the new state.
/// </remarks>
public sealed class ExcelExternalLink {
    private readonly ExcelDocument _document;

    internal ExcelExternalLink(ExcelDocument document, int index, string partUri, ExcelExternalLinkKind kind, string? target,
        IReadOnlyList<string> sheetNames, IReadOnlyList<ExcelExternalLinkCell> cachedValues) {
        _document = document;
        Index = index;
        PartUri = partUri;
        Kind = kind;
        Target = target;
        SheetNames = sheetNames;
        CachedValues = cachedValues;
    }

    /// <summary>Gets the one-based number formulas use for this link, as in <c>[1]Sheet1!A1</c>.</summary>
    public int Index { get; }

    /// <summary>Gets the URI of the package part that stores the link.</summary>
    public string PartUri { get; }

    /// <summary>Gets what the link refers to.</summary>
    public ExcelExternalLinkKind Kind { get; }

    /// <summary>Gets the linked file as stored: a relative path, an absolute path or a URI. Null when the link has none.</summary>
    public string? Target { get; }

    /// <summary>Gets the names of the linked workbook's sheets, in the order the link stores them.</summary>
    public IReadOnlyList<string> SheetNames { get; }

    /// <summary>Gets the cell values Excel cached from the linked workbook.</summary>
    public IReadOnlyList<ExcelExternalLinkCell> CachedValues { get; }

    /// <summary>
    /// Replaces the cached values with the current values of the same cells in <paramref name="source"/>, matching
    /// sheets by name. Formulas that only read one linked cell take the new value as their result; when other formulas
    /// use the link, the workbook asks Excel to recalculate on open. A sheet the source does not have is marked as
    /// failing to refresh and keeps its old values.
    /// </summary>
    /// <param name="source">The workbook the link refers to, loaded by the caller.</param>
    /// <exception cref="InvalidOperationException">The link is not a workbook link or no longer exists.</exception>
    public void UpdateCachedValues(ExcelDocument source) => _document.UpdateExternalLink(this, source);

    /// <summary>
    /// Breaks the link: formulas that use it are replaced by their cached results, defined names that refer to it are
    /// removed, and the link part and its relationship are deleted. Formulas that use later links are renumbered.
    /// </summary>
    /// <exception cref="InvalidOperationException">
    /// The link no longer exists, or a conditional format, data validation, table or chart formula uses it.
    /// </exception>
    public void Break() => _document.BreakExternalLink(this);
}

/// <summary>A cell value cached from a linked workbook.</summary>
public sealed class ExcelExternalLinkCell {
    internal ExcelExternalLinkCell(string sheetName, string reference, object? value, bool isError) {
        SheetName = sheetName;
        Reference = reference;
        Value = value;
        IsError = isError;
    }

    /// <summary>Gets the name of the linked sheet.</summary>
    public string SheetName { get; }

    /// <summary>Gets the A1 reference of the cell in the linked sheet.</summary>
    public string Reference { get; }

    /// <summary>
    /// Gets the cached value: a <see cref="double"/>, <see cref="bool"/> or <see cref="string"/>; the error text, such as
    /// <c>#REF!</c>, when <see cref="IsError"/> is true; or null when the cell has no cached value.
    /// </summary>
    public object? Value { get; }

    /// <summary>Gets whether the cached value is an error.</summary>
    public bool IsError { get; }
}
