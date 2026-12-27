using System.Management.Automation;
using System.Security;
using OfficeIMO;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services;

namespace PSWriteOffice.Cmdlets.Conversion;

/// <summary>Validates native document structure, schema, security, accessibility or compliance without changing the input.</summary>
/// <para>Unsupported checks are reported as not applicable. For Word, use Security to check a package or Accessibility to inspect document content. NativeReports retains native security, capability, accessibility, rewrite and PDF proof evidence. Options accepts typed check settings or hashtables; later values replace the matching settings group.</para>
/// <para>Accessibility runs the Office Accessibility Checker rules on Word, Excel and PowerPoint files (alternative text, table headers, document title and language, headings, link text, contrast, slide titles, merged cells, hidden sheets and blank spacing) and the PDF/UA-1 Matterhorn Protocol conditions on PDF files. PDF conditions that need a person's judgement are reported as warnings, never as passed.</para>
/// <para>Compliance assesses a PDF against its formal profile (PDF/A, PDF/UA, PDF/X); set Profile, Proof, VeraPdfPath and ExternalValidationResults through Options. VeraPdfPath names an installed veraPDF to run on the PDF; veraPDF does not check PDF/X, so supply those results in ExternalValidationResults. A Structure check with a DifferencePath (and optional Rewrite policy) in Options proves which signals a PDF rewrite preserved.</para>
/// <example>
/// <summary>Validate workbook structure</summary>
/// <code>Test-OfficeDocument -Path .\Reports\Sales.xlsx</code>
/// <para>Returns the common report and the native workbook doctor findings.</para>
/// </example>
/// <example>
/// <summary>Fail a build when any document in a folder has accessibility errors</summary>
/// <code>$failed = Get-ChildItem .\Docs -Include *.docx, *.xlsx, *.pptx, *.pdf -Recurse |
///     Test-OfficeDocument -Check Accessibility -AccessibilityProfile Strict | Where-Object { -not $_.IsValid }
/// if ($failed) { throw "Accessibility errors in $($failed.Count) document(s)." }</code>
/// <para>Strict turns structural warnings into errors and requires a document title.</para>
/// </example>
/// <example>
/// <summary>Write a SARIF log for code-scanning tools</summary>
/// <code>Test-OfficeDocument -Path .\Deck.pptx -Check Accessibility -Sarif | Set-Content .\Deck.sarif</code>
/// </example>
/// <example>
/// <summary>Check a PDF/A file with an installed veraPDF</summary>
/// <code>$report = Test-OfficeDocument -Path .\Archive.pdf -Check Compliance -Options @{ Profile = 'PdfA3B'; VeraPdfPath = 'C:\Tools\veraPDF\verapdf.bat' }
/// $report.NativeReports.ExternalValidations | Format-List ValidatorVersion, Status, Diagnostic</code>
/// <para>Diagnostic lists the failed rules. A missing veraPDF or an unreadable report gives the status Error, never Passed.</para>
/// </example>
/// <example>
/// <summary>Prove a PDF rewrite kept its signals</summary>
/// <code>Test-OfficeDocument -Path .\Original.pdf -Options @{ DifferencePath = '.\Optimized.pdf' } -Quiet</code>
/// <para>The PdfRewritePreservationReport is in NativeReports; pass New-OfficePdfRewriteOptions to choose the preserved signals.</para>
/// </example>
/// <example>
/// <summary>Check untrusted packages</summary>
/// <code>Test-OfficeDocument -LiteralPath .\Uploads\Proposal.docx -Check Security -Untrusted -Quiet</code>
/// <para>Returns a Boolean after applying the untrusted package policy.</para>
/// </example>
[Cmdlet(VerbsDiagnostic.Test, "OfficeDocument", DefaultParameterSetName = "Path")]
[OutputType(typeof(OfficeValidationReport), ParameterSetName = new[] { "Path", "LiteralPath", "Document" })]
[OutputType(typeof(bool), ParameterSetName = new[] { "PathQuiet", "LiteralPathQuiet", "DocumentQuiet" })]
[OutputType(typeof(string), ParameterSetName = new[] { "PathSarif", "LiteralPathSarif", "DocumentSarif" })]
public sealed class TestOfficeDocumentCommand : PSCmdlet {
    private readonly CancellationTokenSource _cancellation = new();

    /// <summary>Filesystem paths with wildcard expansion.</summary>
    [Parameter(Mandatory = true, Position = 0, ValueFromPipeline = true, ParameterSetName = "Path")]
    [Parameter(Mandatory = true, Position = 0, ValueFromPipeline = true, ParameterSetName = "PathQuiet")]
    [Parameter(Mandatory = true, Position = 0, ValueFromPipeline = true, ParameterSetName = "PathSarif")]
    [SupportsWildcards]
    [ValidateNotNullOrEmpty]
    public string[] Path { get; set; } = Array.Empty<string>();
    /// <summary>Literal filesystem paths; binds FileInfo.FullName and provider PSPath.</summary>
    [Parameter(Mandatory = true, ValueFromPipelineByPropertyName = true, ParameterSetName = "LiteralPath")]
    [Parameter(Mandatory = true, ValueFromPipelineByPropertyName = true, ParameterSetName = "LiteralPathQuiet")]
    [Parameter(Mandatory = true, ValueFromPipelineByPropertyName = true, ParameterSetName = "LiteralPathSarif")]
    [Alias("PSPath", "FullName")]
    [ValidateNotNullOrEmpty]
    public string[] LiteralPath { get; set; } = Array.Empty<string>();
    /// <summary>Caller-owned live native model, including unsaved edits.</summary>
    [Parameter(Mandatory = true, Position = 0, ValueFromPipeline = true, ParameterSetName = "Document")]
    [Parameter(Mandatory = true, Position = 0, ValueFromPipeline = true, ParameterSetName = "DocumentQuiet")]
    [Parameter(Mandatory = true, Position = 0, ValueFromPipeline = true, ParameterSetName = "DocumentSarif")]
    [ValidateNotNull]
    public object? Document { get; set; }
    /// <summary>Checks to perform. Defaults to Structure.</summary>
    [Parameter]
    [ValidateNotNullOrEmpty]
    public OfficeDocumentCheck[] Check { get; set; } = new[] { OfficeDocumentCheck.Structure };
    /// <summary>Also applies the existing untrusted package-security policy.</summary>
    [Parameter]
    public SwitchParameter Untrusted { get; set; }
    /// <summary>Native check-specific options or flat hashtables, routed to the selected format through the shared binder. For PDF compliance checks, a flat Profile means the compliance profile; use typed PdfLoadOptions for a separate read profile.</summary>
    [Parameter]
    public object[]? Options { get; set; }
    /// <summary>Password of an encrypted document, as a SecureString, credential, or warned plaintext value.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "PathQuiet")]
    [Parameter(ParameterSetName = "PathSarif")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "LiteralPathQuiet")]
    [Parameter(ParameterSetName = "LiteralPathSarif")]
    [OfficePasswordTransformation]
    public SecureString? Password { get; set; }
    /// <summary>Accessibility profile for formats whose accessibility options are not supplied. Strict turns structural warnings into errors and requires a document title.</summary>
    [Parameter]
    public OfficeAccessibilityPolicyProfile AccessibilityProfile { get; set; } = OfficeAccessibilityPolicyProfile.Default;
    /// <summary>Returns IsValid as a Boolean instead of the report.</summary>
    [Parameter(Mandatory = true, ParameterSetName = "PathQuiet")]
    [Parameter(Mandatory = true, ParameterSetName = "LiteralPathQuiet")]
    [Parameter(Mandatory = true, ParameterSetName = "DocumentQuiet")]
    public SwitchParameter Quiet { get; set; }
    /// <summary>With Quiet, warnings also make the result false.</summary>
    [Parameter(ParameterSetName = "PathQuiet")]
    [Parameter(ParameterSetName = "LiteralPathQuiet")]
    [Parameter(ParameterSetName = "DocumentQuiet")]
    public SwitchParameter IncludeWarnings { get; set; }
    /// <summary>Returns the Word, Excel and PowerPoint accessibility findings as a SARIF 2.1.0 log string instead of the report. Requires the Accessibility check.</summary>
    [Parameter(Mandatory = true, ParameterSetName = "PathSarif")]
    [Parameter(Mandatory = true, ParameterSetName = "LiteralPathSarif")]
    [Parameter(Mandatory = true, ParameterSetName = "DocumentSarif")]
    public SwitchParameter Sarif { get; set; }

    /// <inheritdoc />
    protected override void BeginProcessing() {
        if (Sarif.IsPresent && !Check.Contains(OfficeDocumentCheck.Accessibility))
            throw new PSArgumentException("Sarif returns accessibility findings; add Accessibility to -Check.", nameof(Sarif));
    }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        if (ParameterSetName.StartsWith("Document", StringComparison.Ordinal)) {
            object input = OfficeArgumentValue.Unwrap(Document)!;
            var literal = OfficePath.GetPipelineLiteralPaths(Document!);
            if (literal != null) ValidatePaths(literal, true);
            else if (input is string path) ValidatePaths(new[] { path }, false);
            else WriteValidation(input);
        } else {
            bool literal = ParameterSetName.StartsWith("LiteralPath", StringComparison.Ordinal);
            ValidatePaths(literal ? LiteralPath : Path, literal);
        }
    }

    private void ValidatePaths(System.Collections.Generic.IEnumerable<string> inputs, bool literal) {
        foreach (string path in OfficePath.ResolveInputs(this, inputs, literal)) {
            // One unreadable file in a batch is reported and the remaining files are still checked.
            try { WriteValidation(path); }
            catch (Exception error) when (error is not (ActionPreferenceStopException or PipelineStoppedException or OperationCanceledException or PSArgumentException)) {
                WriteError(new ErrorRecord(error, "validation-read-failed", ErrorCategory.ReadError, path));
            }
        }
    }

    private void WriteValidation(object input) {
        var engine = (EngineIntrinsics)SessionState.PSVariable.GetValue("ExecutionContext");
        var options = OfficeDocumentValidationOptionBinding.Capture(engine, input, Options, Check);
        options.Untrusted = Untrusted.IsPresent;
        options.AccessibilityProfile = AccessibilityProfile;
        options.Password = Password.ToPlainText();
        if (options.Pdf?.DifferencePath != null) {
            var paths = OfficePath.ResolveInput(SessionState, options.Pdf.DifferencePath, literal: true);
            if (paths.Count != 1) throw new PSArgumentException("DifferencePath must identify one PDF.");
            options.Pdf.DifferencePath = paths[0];
        }
        // A program that doesn't exist is reported by the check itself.
        if (options.Pdf?.VeraPdfPath != null)
            options.Pdf.VeraPdfPath = OfficePath.ResolveOutput(SessionState, options.Pdf.VeraPdfPath, directory: false);
        var report = input is string path
            ? OfficeDocument.Validate(path, Check, options, _cancellation.Token)
            : OfficeDocument.Validate(input, Check, options, _cancellation.Token);
        if (Sarif.IsPresent) {
            var accessibility = report.NativeReports.OfType<OfficeAccessibilityReport>().ToArray();
            if (accessibility.Length == 0) {
                WriteError(new ErrorRecord(new PSNotSupportedException("SARIF output covers Word, Excel and PowerPoint accessibility findings; no accessibility report was produced for this input."),
                    "validation-sarif-not-applicable", ErrorCategory.InvalidArgument, input));
                return;
            }
            foreach (var item in accessibility) WriteObject(item.ToSarif(input as string));
        } else if (Quiet.IsPresent) {
            WriteObject(report.IsValid && (!IncludeWarnings.IsPresent || !report.Diagnostics.Any(item => item.Severity == OfficeDiagnosticSeverity.Warning)));
        } else WriteObject(report);
    }

    /// <inheritdoc />
    protected override void StopProcessing() => _cancellation.Cancel();
    /// <inheritdoc />
    protected override void EndProcessing() => _cancellation.Dispose();
}
