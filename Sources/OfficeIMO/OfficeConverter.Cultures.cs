using System.Globalization;
using OfficeIMO.Data.Conversions;
using OfficeIMO.Excel.Pdf;
using OfficeIMO.PowerPoint.Pdf;

namespace OfficeIMO;

public static partial class OfficeConverter {
    /// <summary>Whether the route writes numbers, dates or chart labels as text, or reads them from CSV.</summary>
    internal static bool UsesCulture(string routeId, OfficeConversionProfile profile) => routeId.ToLowerInvariant() switch {
        "xls-pdf" or "xlsb-pdf" or "xlsx-pdf" or "ppt-pdf" or "pptx-pdf" or "pptx-html" or "docx-html" or "docx-markdown" or "markdown-pdf" or
            "notebook-pdf" or "notebook-source-pdf" or "notebook-markdown" or "notebook-html" or "notebook-docx" => true,
        "email-pdf" => profile != OfficeConversionProfile.TextOnly,
        // Routes of the OfficeIMO.Workflows and OfficeIMO.Workflows.IWork adapters, which read the shared culture themselves.
        "xlsx-html" or "xlsx-csv" or "csv-xlsx" or "ods-pdf" or "odp-pdf" or
            "project-pdf" or "project-html" or "project-docx" or "project-pptx" or
            "pages-docx" or "pages-pdf" or "numbers-pdf" or "keynote-pptx" or "keynote-pdf" or
            "report-pdf" or "report-xlsx" or "report-docx" or "report-html" or "report-rtf" or "report-csv" or "report-json" or "report-xml" => true,
        string id => IsDataRoute(id) && id.Split('-').Any(IsDelimitedText)
    };

    /// <summary>Rejects a shared culture on a route that formats no values with it.</summary>
    internal static void ValidateCultureRoute(CultureInfo? culture, string routeId, OfficeConversionProfile profile) {
        if (culture != null && !UsesCulture(routeId, profile))
            throw new ArgumentException("The conversion route '" + routeId + "' formats no numbers, dates or chart labels, so it takes no culture.", nameof(OfficeOutputOptions.Culture));
    }

    // The settings are the conversion's own copy. A culture on the format's options takes precedence over the shared one.
    private static void ApplyCulture(OfficeConversionOptions settings, string routeId) {
        if (settings.Culture is not { } culture) return;
        OfficeOutputOptions? target = routeId switch {
            "xls-pdf" or "xlsb-pdf" or "xlsx-pdf" => settings.ExcelPdf ??= new ExcelPdfExportOptions().Profile(settings.OutputProfile),
            "ppt-pdf" or "pptx-pdf" => settings.PowerPointPdf ??= new PowerPointPdfExportOptions().Profile(settings.OutputProfile),
            "pptx-html" => settings.PowerPointHtml ??= new(),
            "docx-html" => settings.WordHtml ??= new(),
            "docx-markdown" => settings.WordMarkdown ??= new(),
            "markdown-pdf" => settings.MarkdownPdf ??= new(),
            "notebook-pdf" or "notebook-source-pdf" => settings.JupyterPdf ??= new(),
            "notebook-markdown" => settings.JupyterMarkdown ??= new(),
            "notebook-html" => settings.JupyterHtml ??= new(),
            "notebook-docx" => settings.JupyterWord ??= new(),
            "email-pdf" => settings.EmailPdf ??= new(),
            _ => null
        };
        if (target != null) target.Culture ??= culture;
    }

    // The conversion replaces the culture of its nested CSV options, so the one they name moves to the data options.
    // A data route has CSV or TSV on one side at most. CsvReader.Culture is invariant unless set; an invariant source
    // under another shared culture is selected with DataConversionOptions.Culture.
    private static void ApplyDataCulture(DataConversionOptions options, string source, string target, CultureInfo? culture) {
        if (options.Culture != null) return;
        CultureInfo? named = IsDelimitedText(target) ? options.CsvWriter?.Culture : null;
        if (named == null && IsDelimitedText(source) && options.CsvReader is { } reader && !reader.Culture.Equals(CultureInfo.InvariantCulture))
            named = reader.Culture;
        options.Culture = named ?? culture;
    }

    private static bool IsDelimitedText(string format) => format is "csv" or "tsv";
}
