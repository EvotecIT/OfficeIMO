using System.Net.Http;

namespace OfficeIMO.Excel;

public sealed partial class ExcelCreateOptions {
    /// <summary>Optional visual theme for a new workbook. Null retains the workbook or template defaults.</summary>
    public OfficeTheme? Theme { get; set; }
    /// <summary>Optional workbook template copied into the new document.</summary>
    public string? Template { get; set; }
    /// <summary>Optional caller-owned template stream. It cannot be combined with Template.</summary>
    public Stream? TemplateStream { get; set; }
    /// <summary>
    /// What a path-associated create does when the destination already exists. <see cref="OfficeFileConflictPolicy.Replace"/>
    /// (the default) replaces it on save; <see cref="OfficeFileConflictPolicy.Fail"/> refuses to create the document.
    /// <see cref="OfficeFileConflictPolicy.Rename"/> is rejected because the document keeps the path it was created with.
    /// </summary>
    public OfficeFileConflictPolicy FileConflict { get; set; } = OfficeFileConflictPolicy.Replace;
    /// <summary>Optional package settings applied when reading the template.</summary>
    public OfficeOpenXmlPackageOptions? PackageOptions { get; set; }
    /// <summary>Optional worksheet created when a new workbook has no sheets.</summary>
    public string? FirstSheetName { get; set; }
}

public sealed partial class ExcelLoadOptions {
    /// <summary>Password for an encrypted workbook source.</summary>
    public string? Password { get; set; }
    /// <summary>Stages an Open XML workbook in a bounded temporary file instead of memory.</summary>
    /// <remarks>
    /// Use it to load large .xlsx files from a path with less memory. It needs temporary disk space for copies of the workbook,
    /// and saving also needs room for new files beside the destination while those copies still exist. It saves nothing for
    /// password-protected files, which are decrypted in memory, or when loading from a stream.
    /// </remarks>
    public bool FileBacked { get; set; }
    /// <summary>Maximum binary XLS and XML Spreadsheet 2003 input bytes admitted by their decoders. Default: 512 MiB.</summary>
    public int MaxLegacyInputBytes { get; set; } = LegacyXls.LegacyXlsImportOptions.DefaultMaxInputBytes;
    /// <summary>For XML Spreadsheet 2003 sources, the maximum style definitions. Default: 4096.</summary>
    public int MaxStyles { get; set; } = 4096;
    /// <summary>For XML Spreadsheet 2003 sources, the maximum defined names across all scopes. Default: 10,000.</summary>
    public int MaxDefinedNames { get; set; } = 10_000;
    /// <summary>For XML Spreadsheet 2003 sources, the maximum XML elements read, including unsupported content. Default: 1,000,000.</summary>
    public int MaxXmlElements { get; set; } = 1_000_000;
    /// <summary>For XML Spreadsheet 2003 sources, the maximum XML nesting depth. Default: 64.</summary>
    public int MaxXmlDepth { get; set; } = 64;
    /// <summary>
    /// For XML Spreadsheet 2003 sources, the measured maximum digit width of the workbook's default font at 96 DPI, which
    /// turns column widths into character units. When null (the default), installed font metrics are used, with a reported
    /// seven-pixel approximation when they are unavailable.
    /// </summary>
    public OfficeLength? DefaultFontMaximumDigitWidth { get; set; }
    /// <summary>Maximum aggregate decoded legacy picture bytes. Default: 512 MiB.</summary>
    public int MaxDecodedImageBytes { get; set; } = LegacyXls.LegacyXlsImportOptions.DefaultMaxInputBytes;
    /// <summary>Reports recognized unsupported legacy workbook features.</summary>
    public bool ReportUnsupportedContent { get; set; } = true;
    /// <summary>Retains active external-workbook links in legacy projections. The default keeps them inert.</summary>
    public bool PreserveExternalWorkbookLinks { get; set; }

    internal ExcelSpreadsheetXmlOptions CreateSpreadsheetXmlOptions() => new ExcelSpreadsheetXmlOptions {
        MaxInputBytes = (int)Math.Min(MaxInputBytes, MaxLegacyInputBytes),
        MaxCells = MaxCells,
        MaxWorksheets = MaxWorksheets,
        MaxStyles = MaxStyles,
        MaxDefinedNames = MaxDefinedNames,
        MaxXmlElements = MaxXmlElements,
        MaxXmlDepth = MaxXmlDepth,
        DefaultFontMaximumDigitWidth = DefaultFontMaximumDigitWidth,
        CancellationToken = LoadCancellationToken
    };

    internal LegacyXls.LegacyXlsImportOptions CreateLegacyXlsOptions() => new LegacyXls.LegacyXlsImportOptions {
        MaxInputBytes = (int)Math.Min(MaxInputBytes, MaxLegacyInputBytes),
        InputLimitName = MaxLegacyInputBytes < MaxInputBytes ? nameof(MaxLegacyInputBytes) : nameof(MaxInputBytes),
        MaxDecodedImageBytes = MaxDecodedImageBytes,
        ReportUnsupportedContent = ReportUnsupportedContent,
        PreserveExternalWorkbookLinks = PreserveExternalWorkbookLinks,
        Password = Password,
        CancellationToken = LoadCancellationToken
    };
}
