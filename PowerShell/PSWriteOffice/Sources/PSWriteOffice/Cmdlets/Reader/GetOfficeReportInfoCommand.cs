using System.Management.Automation;
using OfficeIMO.Workflows;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Reader;

/// <summary>Checks report definitions and returns compilation codes without running queries or reading saved rows.</summary>
/// <example><summary>Inspect an RDLC definition.</summary>
/// <code>(Get-OfficeReportInfo -LiteralPath ./RegionalSales.rdlc).OutputCodes</code></example>
/// <example><summary>Check Crystal definitions without providing a key.</summary>
/// <code>Get-ChildItem ./Reports -Filter *.rpt | Get-OfficeReportInfo</code>
/// <para>Protected definitions return a blocked finding. Compilation does not qualify rendering.</para></example>
[Cmdlet(VerbsCommon.Get, "OfficeReportInfo", DefaultParameterSetName = "Path")]
[OutputType(typeof(OfficeReportInspection))]
public sealed class GetOfficeReportInfoCommand : OfficeInputCmdlet {
    /// <inheritdoc />
    protected override Task ProcessRecordAsync() =>
        RunBatchAsync(ResolveInputs(), (path, token) => {
            var result = PSObject.AsPSObject(OfficeReportInspection.Inspect(path, token));
            result.Properties.Add(new PSNoteProperty("Path", path));
            return Task.FromResult<object?>(result);
        }, "Inspecting report definitions");
}
