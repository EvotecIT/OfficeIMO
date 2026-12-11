namespace OfficeIMO.Excel.Pdf {
    /// <summary>Worksheet settings and content an Excel PDF export carries over. Combine members to choose several.</summary>
    [Flags]
    public enum ExcelPdfWorksheetFeatures {
        /// <summary>No worksheet settings or optional content: plain cell values only.</summary>
        None = 0,

        /// <summary>Leaves hidden worksheets out of an all-sheets export. Sheets selected by name still export.</summary>
        SheetVisibility = 1 << 0,

        /// <summary>Exports the worksheet print area instead of the used range when one is set.</summary>
        PrintAreas = 1 << 1,

        /// <summary>Applies worksheet orientation and margins when the PDF settings do not replace them.</summary>
        PageSetup = 1 << 2,

        /// <summary>Repeats the worksheet print-title rows as table header rows.</summary>
        PrintTitleRows = 1 << 3,

        /// <summary>Repeats the worksheet print-title columns on horizontal pages, including title columns outside the print area.</summary>
        PrintTitleColumns = 1 << 4,

        /// <summary>Splits pages at manual worksheet row page breaks.</summary>
        PageBreaks = 1 << 5,

        /// <summary>Exports worksheet header and footer text zones as PDF page headers and footers.</summary>
        HeadersAndFooters = 1 << 6,

        /// <summary>Exports supported header and footer images.</summary>
        HeaderFooterImages = 1 << 7,

        /// <summary>Exports cell number formats, font emphasis, colours, alignment and borders.</summary>
        CellStyles = 1 << 8,

        /// <summary>Exports external cell hyperlinks and internal links to exported sheets as PDF link annotations.</summary>
        Hyperlinks = 1 << 9,

        /// <summary>Exports supported pictures, shapes and text boxes; flow layout exports pictures and reports omitted shapes.</summary>
        Images = 1 << 10,

        /// <summary>Exports supported charts as PDF drawings.</summary>
        Charts = 1 << 11,

        /// <summary>Exports merged cells as table column and row spans.</summary>
        MergedCells = 1 << 12,

        /// <summary>Lets explicit column widths set the table column proportions.</summary>
        ColumnWidths = 1 << 13,

        /// <summary>Lets explicit row heights set the table row heights.</summary>
        RowHeights = 1 << 14,

        /// <summary>Leaves hidden rows and columns out of the exported table.</summary>
        HiddenRowsAndColumns = 1 << 15,

        /// <summary>Every worksheet setting and every kind of content. This is the default.</summary>
        All = (1 << 16) - 1
    }

    /// <summary>How much of each worksheet an Excel PDF export reads.</summary>
    public enum ExcelPdfWorksheetRead {
        /// <summary>Reads the whole worksheet, including print settings, merges, hyperlinks and drawing anchors.</summary>
        Full = 0,

        /// <summary>
        /// Reads values and direct cell styles only through the rows <see cref="ExcelPdfExportOptions.MaxRowsPerSheet"/>
        /// allows. Metadata stored after the cell data, such as print settings, merges, hyperlinks and drawing anchors, is
        /// not read. Requires <see cref="ExcelPdfExportOptions.MaxRowsPerSheet"/>.
        /// </summary>
        Bounded = 1
    }
}
