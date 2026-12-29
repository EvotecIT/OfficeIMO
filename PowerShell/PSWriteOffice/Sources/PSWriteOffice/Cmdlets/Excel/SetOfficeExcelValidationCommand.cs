using System.Collections;
using System.Globalization;
using System.Management.Automation;
using System.Security;
using OfficeIMO;
using OfficeIMO.Excel;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services;
using PSWriteOffice.Services.Excel;

namespace PSWriteOffice.Cmdlets.Excel;

/// <summary>Changes existing validation rules: their criteria, prompt and error messages.</summary>
/// <para>Rules keep their range. Parameters that are not supplied leave the matching setting unchanged.</para>
/// <example>
/// <summary>Add an input prompt</summary>
/// <code>Open-OfficeExcel -Path .\Reports\Helpdesk.xlsx {
///     ExcelSheet 'Tickets' {
///         Set-OfficeExcelValidation -Header Priority -Table Tickets -PromptTitle 'Priority' -Prompt 'P1 is a production outage; P4 is a question.' -ShowInputMessage
///     }
/// }</code>
/// <para>Shows a hint when someone selects a cell in the Priority column.</para>
/// </example>
/// <example>
/// <summary>Reword error messages across a form</summary>
/// <code>Open-OfficeExcel -Path .\Forms\Equipment-Requests.xlsx {
///     ExcelSheet 'Requests' {
///         Set-OfficeExcelValidation -Range E2:E500 -ErrorTitle 'Cost centre' -ErrorMessage 'Pick a cost centre from the list. Ask Finance if yours is missing.' -ShowErrorMessage
///     }
/// }</code>
/// <para>Replaces the generic error text of the cost-centre rule in an existing form with guidance for the requester.</para>
/// </example>
/// <example>
/// <summary>Point a dropdown at a list on another sheet</summary>
/// <code>Open-OfficeExcel -Path .\Forms\Equipment-Requests.xlsx {
///     ExcelSheet 'Requests' {
///         Set-OfficeExcelValidation -Range E2:E500 -Formula1 'Lists!$A$2:$A$40'
///     }
/// }</code>
/// <para>Keeps the rule and its messages but reads the dropdown items from the Lists sheet.</para>
/// </example>
/// <example>
/// <summary>Change the allowed range of numbers</summary>
/// <code>Open-OfficeExcel -Path .\Forms\Budget.xlsx {
///     ExcelSheet 'Budget' {
///         Set-OfficeExcelValidation -Range C2:C100 -Type Decimal -Operator Between -Formula1 0 -Formula2 25000 -AllowBlank:$false
///     }
/// }</code>
/// <para>Accepts amounts from 0 to 25,000 and no longer allows empty cells.</para>
/// </example>
/// <example>
/// <summary>Let people type values that are not in the list</summary>
/// <code>Open-OfficeExcel -Path .\Reports\Helpdesk.xlsx {
///     ExcelSheet 'Tickets' {
///         Set-OfficeExcelValidation -Range C2:C500 -ShowErrorMessage:$false
///     }
/// }</code>
/// <para>Keeps the drop-down as a suggestion. Excel no longer rejects other values.</para>
/// </example>
[Cmdlet(VerbsCommon.Set, "OfficeExcelValidation", DefaultParameterSetName = "Range")]
[OutputType(typeof(ExcelDataValidation))]
public sealed class SetOfficeExcelValidationCommand : PSCmdlet {
    /// <summary>Caller-owned workbook; omission uses the enclosing Excel content block.</summary>
    [Parameter(ValueFromPipeline = true)]
    public ExcelDocument? Document { get; set; }

    /// <summary>Worksheet name, one-based position or native worksheet object. Multi-sheet commands also accept wildcard names.</summary>
    [Parameter()]
    [OfficeSheetTransformation]
    public OfficeSheetSelector? Sheet { get; set; }

    /// <summary>A1 cell range on the selected worksheet.</summary>
    [Parameter(ParameterSetName = "Range", Position = 0)]
    public string? Range { get; set; }

    /// <summary>Input prompt title. Omit or pass null to clear the title.</summary>
    [Parameter()]
    public string? PromptTitle { get; set; }

    /// <summary>Input prompt text. Omit or pass null to clear the prompt.</summary>
    [Parameter()]
    public string? Prompt { get; set; }

    /// <summary>Error title. Omit or pass null to clear the title.</summary>
    [Parameter()]
    public string? ErrorTitle { get; set; }

    /// <summary>Error message text. Omit or pass null to clear the message.</summary>
    [Parameter()]
    public string? ErrorMessage { get; set; }

    /// <summary>Forces Excel to show the input prompt.</summary>
    [Parameter()]
    public SwitchParameter ShowInputMessage { get; set; }

    /// <summary>Turns on the error alert for values outside the rule. Excel rejects them with the Stop style and lets the user keep them with the others; <c>-ShowErrorMessage:$false</c> lets it accept any value. Omit it to keep the rule's setting, unless a first error text switches it on.</summary>
    [Parameter()]
    public SwitchParameter ShowErrorMessage { get; set; }

    /// <summary>Validation type. AnyValue lifts the restriction and keeps the messages.</summary>
    [Parameter()]
    public ExcelValidationType? Type { get; set; }

    /// <summary>Comparison operator for whole, decimal, date, time and text-length rules. Pass null to use Excel's default (between).</summary>
    [Parameter()]
    public ExcelDataValidationOperator? Operator { get; set; }

    /// <summary>First criterion: a value, a formula, a list source such as <c>Lists!$A$1:$A$10</c>, or a quoted item list.</summary>
    [Parameter()]
    public string? Formula1 { get; set; }

    /// <summary>Second criterion, for the between and notBetween operators.</summary>
    [Parameter()]
    public string? Formula2 { get; set; }

    /// <summary>Lets empty cells pass validation; <c>-AllowBlank:$false</c> rejects them. Omit it to keep the rule's setting.</summary>
    [Parameter()]
    public SwitchParameter AllowBlank { get; set; }

    /// <summary>Hides the in-cell dropdown of a list rule; <c>-SuppressDropDown:$false</c> shows it again. Omit it to keep the rule's setting.</summary>
    [Parameter()]
    public SwitchParameter SuppressDropDown { get; set; }

    /// <summary>Emits the native result after the operation.</summary>
    [Parameter()]
    public SwitchParameter PassThru { get; set; }

    /// <summary>Header text identifying the target column.</summary>
    [Parameter(ParameterSetName = "Header", Mandatory = true)]
    public string Header { get; set; } = null!;

    /// <summary>Native Excel table used to resolve the source range or header.</summary>
    [Parameter(ParameterSetName = "Header")]
    public string? Table { get; set; }

    /// <summary>One-based row containing the column headers.</summary>
    [Parameter(ParameterSetName = "Header")]
    public int? HeaderRow { get; set; }

    /// <summary>Includes the header cell in the resolved column range.</summary>
    [Parameter(ParameterSetName = "Header")]
    public SwitchParameter IncludeHeader { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        if (!HasMessageOption() && !HasCriteriaOption()) throw new PSArgumentException("Supply a criterion, prompt, error or display option.");
        var sheet = ExcelSheetResolver.ResolveTarget(this, Document, Sheet);
        string targetRange = ExcelTargetRangeResolver.ResolveOptional(sheet, Range, Header, Table, HeaderRow ?? 0, IncludeHeader) ?? sheet.UsedRange.Address;
        sheet.UpdateDataValidations(targetRange, options => {
            if (IsBound(nameof(Type))) options.Type = NativeType(Type!.Value);
            if (IsBound(nameof(Operator))) options.Operator = Operator;
            if (IsBound(nameof(Formula1))) options.Formula1 = Formula1;
            if (IsBound(nameof(Formula2))) options.Formula2 = Formula2;
            if (IsBound(nameof(AllowBlank))) options.AllowBlank = AllowBlank.IsPresent;
            if (IsBound(nameof(SuppressDropDown))) options.SuppressDropDown = SuppressDropDown.IsPresent;
            if (!HasMessageOption()) return;
            bool hadPrompt = HasMessageText(options.PromptTitle, options.Prompt);
            bool hadError = HasMessageText(options.ErrorTitle, options.Error);
            if (MyInvocation.BoundParameters.ContainsKey(nameof(PromptTitle))) options.PromptTitle = PromptTitle;
            if (MyInvocation.BoundParameters.ContainsKey(nameof(Prompt))) options.Prompt = Prompt;
            if (MyInvocation.BoundParameters.ContainsKey(nameof(ErrorTitle))) options.ErrorTitle = ErrorTitle;
            if (MyInvocation.BoundParameters.ContainsKey(nameof(ErrorMessage))) options.Error = ErrorMessage;
            if (MyInvocation.BoundParameters.ContainsKey(nameof(ShowInputMessage))) options.ShowInputMessage = ShowInputMessage.IsPresent;
            else if (!hadPrompt) options.ShowInputMessage = HasMessageText(options.PromptTitle, options.Prompt);
            if (MyInvocation.BoundParameters.ContainsKey(nameof(ShowErrorMessage))) options.ShowErrorMessage = ShowErrorMessage.IsPresent;
            else if (!hadError && HasMessageText(options.ErrorTitle, options.Error)) options.ShowErrorMessage = true;
        });

        if (PassThru) foreach (var rule in sheet.GetDataValidations(targetRange)) WriteObject(rule);
    }
    private bool HasMessageOption() {
        return MyInvocation.BoundParameters.ContainsKey(nameof(PromptTitle))
            || MyInvocation.BoundParameters.ContainsKey(nameof(Prompt))
            || MyInvocation.BoundParameters.ContainsKey(nameof(ErrorTitle))
            || MyInvocation.BoundParameters.ContainsKey(nameof(ErrorMessage))
            || MyInvocation.BoundParameters.ContainsKey(nameof(ShowInputMessage))
            || MyInvocation.BoundParameters.ContainsKey(nameof(ShowErrorMessage));
    }

    private bool HasCriteriaOption() {
        return IsBound(nameof(Type)) || IsBound(nameof(Operator)) || IsBound(nameof(Formula1)) || IsBound(nameof(Formula2))
            || IsBound(nameof(AllowBlank)) || IsBound(nameof(SuppressDropDown));
    }

    private bool IsBound(string name) => MyInvocation.BoundParameters.ContainsKey(name);

    private static bool HasMessageText(string? title, string? message)
        => !string.IsNullOrEmpty(title) || !string.IsNullOrEmpty(message);

    private static IReadOnlyList<ExcelDataValidation> GetDataValidations(ExcelSheet sheet, string targetRange)
        => sheet.GetDataValidations(targetRange);

    private static ExcelDataValidationType NativeType(ExcelValidationType type) => type switch {
        ExcelValidationType.List => ExcelDataValidationType.List,
        ExcelValidationType.WholeNumber => ExcelDataValidationType.Whole,
        ExcelValidationType.Decimal => ExcelDataValidationType.Decimal,
        ExcelValidationType.Date => ExcelDataValidationType.Date,
        ExcelValidationType.Time => ExcelDataValidationType.Time,
        ExcelValidationType.TextLength => ExcelDataValidationType.TextLength,
        ExcelValidationType.Formula => ExcelDataValidationType.Custom,
        _ => ExcelDataValidationType.None
    };
}
