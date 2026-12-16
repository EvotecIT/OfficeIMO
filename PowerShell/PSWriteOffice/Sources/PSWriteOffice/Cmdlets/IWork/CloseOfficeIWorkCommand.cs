using System.Management.Automation;
using OfficeIMO.IWork;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.IWork;

/// <summary>Closes an iWork document that Open-OfficeIWork returned.</summary>
/// <example><summary>Close a Numbers file after reading its sheets.</summary>
/// <code>$source = Open-OfficeIWork -Path .\Quarterly.numbers
/// $source.ReadNumbers().Sheets | Select-Object Name
/// $source | Close-OfficeIWork</code></example>
[Cmdlet(VerbsCommon.Close, "OfficeIWork", DefaultParameterSetName = "Document", SupportsShouldProcess = true)]
[OutputType(typeof(void))]
public sealed class CloseOfficeIWorkCommand : OfficeCmdlet {
    /// <summary>Document to close.</summary>
    [Parameter(ParameterSetName = "Document", Mandatory = true, ValueFromPipeline = true), ValidateNotNull]
    public IWorkDocument Document { get; set; } = null!;

    /// <inheritdoc />
    protected override void ProcessRecord() {
        if (!ShouldProcess(Document.FilePath ?? "iWork document", "Close iWork document")) return;
        Document.Dispose();
    }
}
