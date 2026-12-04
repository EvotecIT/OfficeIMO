using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Excel.Utilities;

namespace OfficeIMO.Excel;

/// <summary>A manual page break attached to a worksheet.</summary>
public sealed class ExcelPageBreak {
    private readonly Attachment _attachment;

    internal ExcelPageBreak(ExcelSheet sheet, Attachment attachment, bool isRowBreak) {
        Sheet = sheet;
        _attachment = attachment;
        IsRowBreak = isRowBreak;
    }

    internal sealed class Attachment {
        internal Attachment(uint index, OfficeXmlNode materializedNode = default) {
            Index = index;
            MaterializedNode = materializedNode;
        }

        internal uint Index { get; }
        internal OfficeXmlNode MaterializedNode { get; set; }
    }

    /// <summary>Gets the owning worksheet.</summary>
    public ExcelSheet Sheet { get; }

    /// <summary>Gets whether this break follows a row rather than a column.</summary>
    public bool IsRowBreak { get; }

    /// <summary>Gets the one-based row or column after which the page breaks.</summary>
    public int Index => Locking.ExecuteRead(Sheet.Document.EnsureLock(), () =>
        Sheet.ReadPageBreakIndex(_attachment, IsRowBreak));

    /// <summary>Removes this page break. A removed handle cannot affect a replacement at the same index.</summary>
    public void Remove(bool save = true) => Sheet.RemovePageBreak(_attachment, IsRowBreak, save);
}
