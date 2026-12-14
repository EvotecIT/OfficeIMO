using System.Net.Http;

namespace OfficeIMO.Excel;

public sealed partial class ExcelCreateOptions {
    /// <summary>Optional visual theme for a new workbook. Null retains the workbook or template defaults.</summary>
    public OfficeTheme? Theme { get; set; }
    /// <summary>Optional workbook template copied into the new document.</summary>
    public string? Template { get; set; }
    /// <summary>Optional caller-owned template stream. It cannot be combined with Template.</summary>
    public Stream? TemplateStream { get; set; }
    /// <summary>Allows a template destination to replace an existing file. The default is true.</summary>
    public bool Overwrite { get; set; } = true;
    /// <summary>Optional package settings applied when reading the template.</summary>
    public OfficeOpenXmlPackageOptions? PackageOptions { get; set; }
    /// <summary>Optional worksheet created when a new workbook has no sheets.</summary>
    public string? FirstSheetName { get; set; }
}

public sealed partial class ExcelLoadOptions {
    /// <summary>
    /// Receives what the load could not carry over from the source. It runs once for each load, also when nothing was lost, and
    /// before a refused load throws. If it throws, the load fails with that exception and nothing is saved.
    /// </summary>
    /// <remarks>
    /// Worksheet cells load on first use, and the report adds each worksheet's findings as it is loaded, so read
    /// <see cref="OfficeConversionReport.Diagnostics"/> after reading the cells. For a complete check up front, call
    /// <see cref="ExcelDocument.ValidateDocument"/>, which parses every worksheet and reports structural errors.
    /// </remarks>
    public Action<OfficeConversionReport>? OnReport { get; set; }

    /// <summary>Password for an encrypted workbook source.</summary>
    public string? Password { get; set; }
    /// <summary>Stages an Open XML workbook in a bounded temporary file instead of memory.</summary>
    public bool FileBacked { get; set; }
    /// <summary>Maximum binary XLS input bytes admitted by the native decoder.</summary>
    public int MaxLegacyInputBytes { get; set; } = 64 * 1024 * 1024;
    /// <summary>Maximum aggregate decoded legacy picture bytes.</summary>
    public int MaxDecodedImageBytes { get; set; } = 64 * 1024 * 1024;
    /// <summary>Reports recognized unsupported legacy workbook features.</summary>
    public bool ReportUnsupportedContent { get; set; } = true;
    /// <summary>Retains active external-workbook links in legacy projections. The default keeps them inert.</summary>
    public bool PreserveExternalWorkbookLinks { get; set; }

    internal LegacyXls.LegacyXlsImportOptions CreateLegacyXlsOptions() => new LegacyXls.LegacyXlsImportOptions {
        MaxInputBytes = (int)Math.Min(MaxInputBytes ?? int.MaxValue, MaxLegacyInputBytes),
        MaxDecodedImageBytes = MaxDecodedImageBytes,
        ReportUnsupportedContent = ReportUnsupportedContent,
        PreserveExternalWorkbookLinks = PreserveExternalWorkbookLinks,
        Password = Password,
        CancellationToken = LoadCancellationToken
    };
}
