namespace OfficeIMO.Reporting;

/// <summary>Output profiles requested before binding report data.</summary>
[Flags]
public enum ReportOutputs {
    /// <summary>PDF using the paginated report.</summary>
    Pdf = 1,

    /// <summary>An Excel workbook with one sheet per evaluated dataset.</summary>
    TabularXlsx = 2,

    /// <summary>CSV export of an evaluated dataset selected by name.</summary>
    Csv = 4,

    /// <summary>JSON containing typed dataset rows, evaluated groups, and summaries.</summary>
    DataJson = 8,

    /// <summary>XML containing typed dataset rows, evaluated groups, and summaries.</summary>
    DataXml = 16,

    /// <summary>An Excel workbook using the positioned items on each prepared report page.</summary>
    LayoutXlsx = 32,

    /// <summary>PNG images of prepared pages.</summary>
    Png = 64,

    /// <summary>Self-contained HTML with the original prepared page geometry.</summary>
    FixedHtml = 128,

    /// <summary>Responsive HTML of evaluated report content and tables.</summary>
    FlowHtml = 256,

    /// <summary>An editable rich-text document with evaluated paragraphs and tables.</summary>
    Rtf = 512,

    /// <summary>An editable Word document with evaluated paragraphs and tables.</summary>
    Docx = 1024,
}
