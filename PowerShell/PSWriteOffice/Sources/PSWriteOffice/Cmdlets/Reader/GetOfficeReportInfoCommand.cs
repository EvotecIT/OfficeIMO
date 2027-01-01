using System.Management.Automation;
using OfficeIMO.Reporting;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Workflows;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Reader;

/// <summary>Shows what Crystal Reports, RDL and RDLC files contain and which outputs they support.</summary>
/// <remarks>No queries are run and no rows are read. Directory searches include untrusted names and relative paths.
/// A comparison lists changed properties without values. Unresolved means either definition is incomplete.</remarks>
/// <example><summary>List the supported outputs of one report.</summary>
/// <code>(Get-OfficeReportInfo -Path ./RegionalSales.rdlc).OutputCodes</code></example>
/// <example><summary>Check a folder of Crystal reports.</summary>
/// <code>Get-ChildItem ./Reports -Filter *.rpt | Get-OfficeReportInfo | Select-Object Path, Profile, Finding</code>
/// <para>Encrypted reports show a blocked finding unless you supply FormatKey.</para></example>
/// <example><summary>Find a table alias or field and check for blockers in every report.</summary>
/// <code>Get-OfficeReportInfo -Directory ./Reports -Find Orders -Recurse | Select-Object RelativePath, References, Blockers</code></example>
/// <example><summary>List changes in a revised Crystal report.</summary>
/// <code>(Get-OfficeReportInfo ./Before.rpt -CompareWith ./After.rpt).Changes</code></example>
[Cmdlet(VerbsCommon.Get, "OfficeReportInfo", DefaultParameterSetName = "Path")]
[OutputType(typeof(OfficeReportInspection), typeof(ReportSearchResult), typeof(PSObject))]
public sealed class GetOfficeReportInfoCommand : OfficeInputCmdlet {
    /// <summary>The 16-byte key that decrypts encrypted Crystal reports. The module does not include it.</summary>
    [Parameter]
    [ValidateCount(16, 16)]
    public byte[]? FormatKey { get; set; }

    /// <summary>A literal directory of Crystal reports. Returns a result for each RPT file, including unreadable files.</summary>
    [Parameter(Mandatory = true, ParameterSetName = "Directory")]
    [ValidateNotNullOrEmpty]
    public string? Directory { get; set; }

    /// <summary>A case-insensitive substring of a table alias, field, formula or parameter name. Omit to list all names.</summary>
    [Parameter(ParameterSetName = "Directory")]
    [ValidateLength(1, 256)]
    public string? Find { get; set; }

    /// <summary>Include RPT files in subdirectories.</summary>
    [Parameter(ParameterSetName = "Directory")]
    public SwitchParameter Recurse { get; set; }

    /// <summary>The literal path of a second RPT file. Each result includes Path, CompareWith and Changes.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [ValidateNotNullOrEmpty]
    public string? CompareWith { get; set; }

    /// <inheritdoc />
    protected override Task ProcessRecordAsync() {
        if (Directory is { } folder) {
            var path = OfficePath.ResolveInput(SessionState, folder, literal: true, allowDirectory: true).Single();
            var matches = CrystalReport.Search(path, Find, Recurse, Settings(), CancelToken);
            foreach (var match in matches) {
                CancelToken.ThrowIfCancellationRequested();
                WriteObject(match);
            }
            return Task.CompletedTask;
        }

        var inputs = ResolveInputs();
        if (CompareWith is { } other) {
            string target = OfficePath.ResolveInput(SessionState, other, literal: true).Single();
            return CompareAsync(inputs, target, Settings());
        }

        return RunBatchAsync(inputs, (path, token) => {
            var result = PSObject.AsPSObject(OfficeReportInspection.Inspect(path, FormatKey, cancellationToken: token));
            result.Properties.Add(new PSNoteProperty("Path", path));
            return Task.FromResult<object?>(result);
        }, "Inspecting reports");
    }

    private CrystalReportLoadOptions Settings() {
        var settings = CrystalReportLoadOptions.UntrustedDefaults;
        settings.FormatKey = FormatKey;
        return settings;
    }

    private async Task CompareAsync(IReadOnlyList<string> inputs, string target, CrystalReportLoadOptions settings) {
        if (inputs.Count == 0) return;
        var after = await CrystalReport.ReadDefinitionAsync(target, settings, CancelToken).ConfigureAwait(false);
        await RunBatchAsync(inputs, async (path, token) => {
            var before = await CrystalReport.ReadDefinitionAsync(path, settings, token).ConfigureAwait(false);
            var result = new PSObject();
            result.Properties.Add(new PSNoteProperty("Path", path));
            result.Properties.Add(new PSNoteProperty("CompareWith", target));
            result.Properties.Add(new PSNoteProperty("Changes", before.Compare(after, token)));
            return result;
        }, "Comparing Crystal reports").ConfigureAwait(false);
    }
}
