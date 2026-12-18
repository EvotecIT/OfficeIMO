namespace OfficeIMO.Reporting;

/// <summary>The outputs a report can be saved as.</summary>
[Flags]
public enum ReportOutputs {
    /// <summary>No output is selected.</summary>
    None = 0,

    /// <summary>PDF pages.</summary>
    Pdf = 1,

    /// <summary>An Excel workbook with one sheet of rows per dataset.</summary>
    ExcelData = 2,

    /// <summary>CSV rows of one dataset.</summary>
    Csv = 4,

    /// <summary>JSON with the rows, groups and summaries of every dataset.</summary>
    Json = 8,

    /// <summary>XML with the rows, groups and summaries of every dataset.</summary>
    Xml = 16,

    /// <summary>An Excel workbook with one sheet per report page, placed like the page.</summary>
    ExcelPages = 32,

    /// <summary>One image per page.</summary>
    Images = 64,

    /// <summary>HTML that keeps the size and positions of the printed pages.</summary>
    HtmlPages = 128,

    /// <summary>HTML that reflows for reading on any screen.</summary>
    HtmlResponsive = 256,

    /// <summary>An editable RTF document.</summary>
    Rtf = 512,

    /// <summary>An editable Word document.</summary>
    Word = 1024,
}
