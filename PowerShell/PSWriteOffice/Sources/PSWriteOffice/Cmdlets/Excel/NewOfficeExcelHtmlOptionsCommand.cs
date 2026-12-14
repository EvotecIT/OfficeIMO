using System.Collections;
using System.Globalization;
using System.Management.Automation;
using OfficeIMO.Drawing;
using OfficeIMO.Html;
using System.Security;
using OfficeIMO;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Html;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services;
using PSWriteOffice.Services.Excel;

namespace PSWriteOffice.Cmdlets.Excel;

/// <summary>Creates Excel-to-HTML settings for Convert-OfficeDocument -To Html.</summary>
/// <example>
/// <summary>Convert a workbook to HTML</summary>
/// <code>Convert-OfficeDocument -Path .\Reports\Q3-Sales.xlsx -To Html -OutputPath .\Site\Q3-Sales.html -Options (New-OfficeExcelHtmlOptions -Title 'Q3 sales')</code>
/// <para>Converts a workbook to a web page with a title.</para>
/// </example>
/// <example>
/// <summary>Publish a visual review page</summary>
/// <code>$html = New-OfficeExcelHtmlOptions -Profile VisualReview -Theme Boardroom -Title 'Operations dashboard' -MaxRowsPerSheet 500
/// Convert-OfficeDocument -Path .\Reports\Operations.xlsx -To Html -OutputPath .\Site\Operations.html -Options $html</code>
/// <para>Renders the workbook as a visual review page in the Boardroom theme, capped at 500 rows per sheet for a fast page.</para>
/// </example>
[Cmdlet(VerbsCommon.New, "OfficeExcelHtmlOptions", DefaultParameterSetName = "Default")]
[OutputType(typeof(ExcelHtmlExportOptions))]
public sealed class NewOfficeExcelHtmlOptionsCommand : PSCmdlet {
    /// <summary>HTML conversion profile.</summary>
    [Parameter(ParameterSetName = "Default")]
    public ExcelHtmlExportProfile Profile { get; set; } = ExcelHtmlExportProfile.SemanticTables;

    /// <summary>Built-in Office theme, native theme object or a document whose visual theme is read.</summary>
    [Parameter(ParameterSetName = "Default")]
    [OfficeThemeTransformation]
    public OfficeThemeInput? Theme { get; set; }

    /// <summary>Title of the HTML document.</summary>
    [Parameter(ParameterSetName = "Default")]
    public string? Title { get; set; }

    /// <summary>Whether the page starts with a visible heading. Include is the default; Omit keeps the HTML title.</summary>
    [Parameter]
    public OfficeHeadingMode Heading { get; set; }

    /// <summary>Whether each worksheet starts with a heading that shows its name. Include is the default.</summary>
    [Parameter]
    public OfficeHeadingMode SheetHeadings { get; set; }

    /// <summary>Maximum number of used rows to emit per worksheet.</summary>
    [Parameter(ParameterSetName = "Default")]
    public int? MaxRowsPerSheet { get; set; }

    /// <summary>Text used for empty cells in semantic table output.</summary>
    [Parameter(ParameterSetName = "Default")]
    public string? EmptyCellText { get; set; }

    /// <summary>Layout style of the built-in stylesheet; WordLike is the default.</summary>
    [Parameter]
    public OfficeVisualThemeKind Style { get; set; }

    /// <summary>A complete HTML document, the default, or a fragment to place in another page.</summary>
    [Parameter]
    public OfficeHtmlShell Shell { get; set; }

    /// <summary>How the built-in styles reach the page: Inline, the default; Link with -StylesheetHref; or None. ExternalFile writes them to a .css file named after the HTML file and needs a save straight to a path, so Convert-OfficeDocument rejects it.</summary>
    [Parameter]
    public OfficeHtmlStyleDelivery DefaultStyles { get; set; }

    /// <summary>Address of your own stylesheet, used with -DefaultStyles Link.</summary>
    [Parameter, ValidateNotNullOrEmpty]
    public string? StylesheetHref { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var options = new ExcelHtmlExportOptions { ExportProfile = Profile, Heading = Heading, SheetHeadings = SheetHeadings };
        options.DocumentOutput.Title = Title;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(Style))) options.Style = Style;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(Shell))) options.DocumentOutput.Shell = Shell;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(DefaultStyles))) options.DocumentOutput.DefaultStyles = DefaultStyles;
        if (StylesheetHref != null) options.DocumentOutput.StylesheetHref = StylesheetHref;
        if (Theme != null) options.Theme = Theme.Resolve(OfficeTheme.FromDocument);
        if (MaxRowsPerSheet.HasValue) options.MaxRowsPerSheet = MaxRowsPerSheet.Value;
        if (EmptyCellText != null) options.EmptyCellText = EmptyCellText;
        WriteObject(options);
    }

}
