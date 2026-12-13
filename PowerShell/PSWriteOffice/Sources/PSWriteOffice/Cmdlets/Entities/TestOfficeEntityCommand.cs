using System.Management.Automation;
using OfficeIMO.Entities;

namespace PSWriteOffice.Cmdlets.Entities;

/// <summary>Checks an identifier against a local scheme and reports its validation status.</summary>
/// <example><summary>Check a tax number.</summary><code>Test-OfficeEntity -Scheme PL.NIP -Value '5260001246'</code></example>
[Cmdlet(VerbsDiagnostic.Test, "OfficeEntity")]
[OutputType(typeof(PSObject))]
public sealed class TestOfficeEntityCommand : PSCmdlet {
    /// <summary>Scheme identifier from Get-OfficeEntityScheme.</summary>
    [Parameter(Mandatory = true)] public string Scheme { get; set; } = null!;
    /// <summary>Identifier to validate.</summary>
    [Parameter(Mandatory = true, Position = 0, ValueFromPipeline = true)]
    [AllowEmptyString] public string Value { get; set; } = null!;
    /// <summary>Return the original value and available normalized and formatted spellings.</summary>
    [Parameter] public SwitchParameter IncludeValue { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var result = EntityCatalog.Default.Validate(Scheme, Value);
        WriteObject(EntityCommands.Project(result, IncludeValue ? Value : null));
    }
}
