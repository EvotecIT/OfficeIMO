namespace OfficeIMO.IWork;

/// <summary>Identifies selected cell fields with uncertain fidelity, omissions or reduced numeric precision.
/// The containing table's destination outcome is reported separately in <see cref="IWorkConversionReport.SourceUnits"/>.</summary>
public sealed class IWorkCellFidelityIssue {
    internal IWorkCellFidelityIssue(IWorkTable table, IWorkTableCell cell, bool commentOmitted) {
        CommentOmitted = commentOmitted;
        TableIdentity = table.SourceIdentity;
        Row = cell.Row;
        Column = cell.Column;
        UnsupportedFeatures = cell.UnsupportedFeatures;
        NumericValueIsApproximate = cell.NumericValueIsApproximate;
        HasUnresolvedTextStyle = cell.HasSelectedTextStyle && cell.ParagraphStyle == null;
        HasIncompleteRichTextFormatting = cell.RichText?.IsFormattingComplete == false;
        HasUnresolvedBorders = cell.BorderStyle?.FullyReconstructed == false;
        HasUnresolvedFill = cell.HasUnresolvedFill;
        HasUnresolvedPadding = cell.HasUnresolvedPadding;
        HasUnresolvedVerticalAlignment = cell.HasUnresolvedVerticalAlignment;
    }

    /// <summary>Gets the source table identity when available.</summary>
    public IWorkObjectIdentity? TableIdentity { get; }
    /// <summary>Gets the one-based source row.</summary>
    public int Row { get; }
    /// <summary>Gets the one-based source column.</summary>
    public int Column { get; }
    /// <summary>Gets whether the editable destination omitted a recovered source comment.</summary>
    public bool CommentOmitted { get; }
    /// <summary>Gets selected feature declarations whose contents remain unassessed.</summary>
    public IWorkCellUnsupportedFeatures UnsupportedFeatures { get; }
    /// <summary>Gets whether the projected numeric value or formula cache lost precision.</summary>
    public bool NumericValueIsApproximate { get; }
    /// <summary>Gets whether an explicit text style could not be resolved.</summary>
    public bool HasUnresolvedTextStyle { get; }
    /// <summary>Gets whether rich text contains unresolved formatting dependencies.</summary>
    public bool HasIncompleteRichTextFormatting { get; }
    /// <summary>Gets whether a selected cell border could not be reconstructed.</summary>
    public bool HasUnresolvedBorders { get; }
    /// <summary>Gets whether the selected fill remains unresolved.</summary>
    public bool HasUnresolvedFill { get; }
    /// <summary>Gets whether the selected padding remains unresolved.</summary>
    public bool HasUnresolvedPadding { get; }
    /// <summary>Gets whether the selected vertical alignment remains unresolved.</summary>
    public bool HasUnresolvedVerticalAlignment { get; }
}
