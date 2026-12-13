using System.Management.Automation;
using OfficeIMO.Workflows;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Reader;

/// <summary>Shows what Crystal Reports, RDL and RDLC files contain and which outputs they support.</summary>
/// <remarks>No queries are run and no rows are read.</remarks>
/// <example><summary>List the supported outputs of one report.</summary>
/// <code>(Get-OfficeReportInfo -Path ./RegionalSales.rdlc).OutputCodes</code></example>
/// <example><summary>Check a folder of Crystal reports.</summary>
/// <code>Get-ChildItem ./Reports -Filter *.rpt | Get-OfficeReportInfo | Select-Object Path, Profile, Finding</code>
/// <para>Encrypted reports show a blocked finding unless you supply FormatKey.</para></example>
[Cmdlet(VerbsCommon.Get, "OfficeReportInfo", DefaultParameterSetName = "Path")]
[OutputType(typeof(OfficeReportInspection))]
public sealed class GetOfficeReportInfoCommand : OfficeInputCmdlet {
    /// <summary>The 16-byte key that decrypts encrypted Crystal reports. The module does not include it.</summary>
    [Parameter]
    [ValidateCount(16, 16)]
    public byte[]? FormatKey { get; set; }

    /// <inheritdoc />
    protected override Task ProcessRecordAsync() =>
        RunBatchAsync(ResolveInputs(), (path, token) => {
            var result = PSObject.AsPSObject(OfficeReportInspection.Inspect(path, FormatKey, cancellationToken: token));
            result.Properties.Add(new PSNoteProperty("Path", path));
            return Task.FromResult<object?>(result);
        }, "Inspecting reports");
}
